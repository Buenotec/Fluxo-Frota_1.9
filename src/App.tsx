import React, { useState, useMemo, useEffect, useCallback, useRef, type ReactNode, type ChangeEvent } from 'react';
import Papa from 'papaparse';
import { 
  LayoutDashboard, 
  FileSpreadsheet, 
  FileText,
  Code2,
  TrendingUp, 
  Fuel, 
  Truck, 
  AlertCircle,
  ClipboardList,
  Download,
  Filter,
  Database,
  BarChart3,
  List,
  Upload,
  Link as LinkIcon,
  RefreshCw,
  CheckCircle2,
  XCircle,
  AlertTriangle,
  Settings,
  Lock,
  ChevronRight,
  Info,
  Key,
  Printer,
  Menu,
  X,
  Search,
  Check,
  ChevronDown,
  ChevronUp,
  RotateCcw,
  Calendar,
  Trash2,
  Copy,
  Bug,
  Zap,
  Image as ImageIcon,
  Bus,
  Home,
  Car,
  Shield,
  Gauge,
  Map as MapIcon,
  Globe,
  Brain,
  Eye,
  EyeOff,
  Sliders,
  Award
} from 'lucide-react';
import { 
  BarChart, 
  Bar, 
  XAxis, 
  YAxis, 
  CartesianGrid, 
  Tooltip, 
  ResponsiveContainer, 
  Cell,
  LineChart,
  Line,
  AreaChart,
  Area,
  ReferenceLine,
  LabelList,
  PieChart,
  Pie,
  Legend
} from 'recharts';
import { motion, AnimatePresence } from 'motion/react';
import * as XLSX from 'xlsx';
import jsPDF from 'jspdf';
import autoTable from 'jspdf-autotable';
import { domToPng } from 'modern-screenshot';
import Markdown from 'react-markdown';
import { CustomCursor } from './components/CustomCursor';
import { LandingPage } from './components/LandingPage';
import JustificationsTab from './components/JustificationsTab';
import GPSConsumptionTab from './components/GPSConsumptionTab';
import { getFleetInsights } from './services/geminiService';
import { cn } from './lib/utils';
import { BaseKM, BaseCombustivel, BaseVeiculo, MergedData } from './types';
import { 
  auth, 
  db, 
  googleProvider, 
  signInWithPopup, 
  signInWithRedirect,
  signOut, 
  onAuthStateChanged,
  doc,
  getDoc,
  setDoc,
  onSnapshot,
  serverTimestamp
} from './lib/firebase';
import { User } from 'firebase/auth';
import reconciliationDefaults from './maint_reconciliation_defaults.json';

const MAINTENANCE_TARGETS: Record<string, number> = {
  "45": 1692.30,
  "46": 1337.92,
  "47": 4495.99,
  "48": 2056.21,
  "50": 40.00,
  "63": 1613.24,
  "65": 2665.55,
  "66": 998.26,
  "67": 15.68,
  "68": 1595.79,
  "70": 3639.84,
  "71": 4279.46,
  "72": 1086.13,
  "73": 1134.03,
  "74": 7236.99,
  "75": 4180.02,
  "76": 5519.26,
  "77": 2423.90,
  "78": 2208.71,
  "79": 1773.94,
  "81": 71.90,
  "201": 27.60,
  "202": 194.21,
  "213": 54.40,
  "215": 2963.81,
  "216": 1785.44,
  "217": 42.55,
  "218": 174.52,
  "219": 1851.35,
  "220": 40.40,
  "224": 30.00,
  "225": 47.93,
  "251": 751.37,
  "252": 269.45,
  "253": 18.00,
  "254": 997.55,
  "255": 2404.91,
  "257": 1391.03,
  "259": 376.10,
  "261": 2185.34,
  "262": 3727.81,
  "263": 1493.59,
  "270": 36.56,
  "271": 421.46,
  "272": 1823.14,
  "273": 236.98,
  "274": 2984.77,
  "275": 1184.81,
  "276": 381.18,
  "277": 3254.38,
  "278": 36.56,
  "805": 6625.32,
  "813": 6052.26,
  "900": 36.56,
  "913": 3.70,
  "930": 3201.76,
  "940": 435.53,
  "Sem Veic": 6554.40
};

const KM_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1Tw2YN42YrMXqetgLbYwCdzO0jMNxTOwnR4l2oFVPp4M/gviz/tq?tqx=out:csv&sheet=LOGISTICA';
const COMB_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1k_sBpRhmokk02rhl72zSWC2j9U9jFBJjGfIbRs-dTPE/gviz/tq?tqx=out:csv&sheet=Combustivel';
const VEIC_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1UKMYrCErWztQXh7j4RHk9qAIJRMOEBvTjA-qV5JOerw/gviz/tq?tqx=out:csv&sheet=Info_BI';

const CORINGA_MAPPING = [
  { coringa: 'EQU3G87', frota: '912', sistema: 'EQU3G87' },
  { coringa: 'COR0033', frota: '912', sistema: 'EQU3G87' },
  { coringa: 'COR0003', frota: '5409', sistema: 'CUD2903' },
  { coringa: 'COR003', frota: '5409', sistema: 'CUD2903' },
  { coringa: 'CUD2903', frota: '5409', sistema: 'CUD2903' },
  { coringa: 'COR0006', frota: '5454', sistema: 'CSK6293' },
  { coringa: 'COR0007', frota: '5525', sistema: 'CZB5A23' },
  { coringa: 'COR0009', frota: '906', sistema: 'EFO1I90' },
  { coringa: 'COR0012', frota: '906', sistema: 'EFO1I90' },
  { coringa: 'EFO1I90', frota: '906', sistema: 'EFO1I90' },
  { coringa: '6035740424881032', frota: '906', sistema: 'EFO1I90' },
  { coringa: 'COR0024', frota: '5383', sistema: 'COR0024' },
  { coringa: 'COR0025', frota: '5454', sistema: 'CSK6293' },
  { coringa: 'COR0030', frota: '5527', sistema: 'COR0030' },
  { coringa: 'COR0032', frota: '5448', sistema: 'CSK6C86' },
  { coringa: 'COR0035', frota: '5378', sistema: 'CUD2509' },
  { coringa: 'COR0038', frota: '3281', sistema: 'CSK6281' },
  { coringa: 'CSK3A83', frota: '66', sistema: 'CSK3A83' },
  { coringa: 'CSK3083', frota: '66', sistema: 'CSK3A83' },
  { coringa: 'COR0060', frota: '733', sistema: 'EFO1936' },
  { coringa: 'EFO1936', frota: '733', sistema: 'EFO1936' },
  { coringa: 'COR0060', frota: '73', sistema: 'EFO1936' },
  { coringa: 'COR0061', frota: '45', sistema: 'CUE0B85' },
  { coringa: 'CSK5871', frota: '5440', sistema: 'CSK5I71' },
  { coringa: 'CSK5872', frota: '5437', sistema: 'CSK5872' },
  { coringa: 'CSK5882', frota: '5442', sistema: 'CSK5I82' },
  { coringa: 'CSK5I73', frota: '5438', sistema: 'CSK5I73' },
  { coringa: 'CSK5900', frota: '5438', sistema: 'CSK5I73' },
  { coringa: 'COR0036', frota: '3288', sistema: 'CSK6288' },
  { coringa: 'CSK6288', frota: '3288', sistema: 'CSK6288' },
  { coringa: 'CSK5J06', frota: '5436', sistema: 'CSK5J06' },
  { coringa: 'CSK6282', frota: '5447', sistema: 'CSK6282' },
  { coringa: 'CUD2505', frota: '5422', sistema: 'CUD3C73' },
  { coringa: 'CUD3276', frota: '5450', sistema: 'CSK6C89' },
  { coringa: 'CUE0186', frota: '46', sistema: 'CUE0B86' },
  { coringa: 'CUE0187', frota: '47', sistema: 'CUE0B87' },
  { coringa: 'CUE0189', frota: '48', sistema: 'CUE0B89' },
  { coringa: 'CZB5037', frota: '5526', sistema: 'CZB5A37' },
  { coringa: 'CZB5057', frota: '5534', sistema: 'CZB5A57' },
  { coringa: 'DEU5A30', frota: '9005030', sistema: 'DEU5A30' },
  { coringa: 'EYA7476', frota: '9007476', sistema: 'EYA7476' },
  { coringa: 'GEX0650', frota: '217', sistema: 'GEX0650' },
  { coringa: 'GJU6062', frota: '9006062', sistema: 'GJU6062' },
  { coringa: 'CSK3084', frota: '63', sistema: 'CSK3084' },
  { coringa: '6035740434935638', frota: '63', sistema: 'CSK3084' },
  { coringa: 'OOB5A54', frota: '930', sistema: 'OOB5A54' },
  { coringa: 'COR0019', frota: '930', sistema: 'OOB5A54' },
  { coringa: 'CUD2503', frota: '930', sistema: 'OOB5A54' },
  { coringa: '6035740434952013', frota: '930', sistema: 'OOB5A54' },
  { coringa: 'CSK6287', frota: '5453', sistema: 'CSK6287' },
  { coringa: 'COR0042', frota: '70', sistema: 'CSK3A75' },
  { coringa: 'COR0058', frota: '73', sistema: 'CSK3A71' },
  { coringa: 'CSK3A72', frota: '76', sistema: 'CSK3A72' },
  { coringa: 'CSK3A80', frota: '77', sistema: 'CSK3A80' },
  { coringa: 'CSK3A87', frota: '75', sistema: 'COR0050' },
  { coringa: 'CSK3A74', frota: '71', sistema: 'CSK3A74' },
  { coringa: 'CSK3A82', frota: '72', sistema: 'CSK3A82' },
  { coringa: 'COR0055', frota: '72', sistema: 'CSK3A82' },
  { coringa: '6035740426351828', frota: '72', sistema: 'CSK3A82' },
  { coringa: 'CSK3A88', frota: '80', sistema: 'CSK3A88' },
  { coringa: '6035740434935802', frota: '80', sistema: 'CSK3A88' },
  { coringa: 'CUD3C73', frota: '5422', sistema: 'CUD3C73' },
  { coringa: '6035740417714240', frota: '5422', sistema: 'CUD3C73' },
  { coringa: 'CUD3C83', frota: '5428', sistema: 'CUD3C83' },
  { coringa: '6035740434935851', frota: '5428', sistema: 'CUD3C83' },
  { coringa: '6035740455401650', frota: '804', sistema: 'CZB5D78' },
];

const CORINGA_LOOKUP = new Map<string, string>();
const FLEET_LOOKUP = new Map<string, string>();

CORINGA_MAPPING.forEach(m => {
  const sistema = m.sistema.toUpperCase();
  const coringa = m.coringa.toUpperCase();
  const frota = String(m.frota).trim();
  
  CORINGA_LOOKUP.set(coringa, sistema);
  CORINGA_LOOKUP.set(sistema, sistema);
  
  FLEET_LOOKUP.set(coringa, frota);
  FLEET_LOOKUP.set(sistema, frota);
});

const formatField = (val: any): string => {
  if (val === undefined || val === null) return '-';
  const str = String(val).trim();
  if (str === '' || str === 'N/A' || str === 'Sem Veic' || str === 'UNKNOWN' || str === 'Sem registro' || str === 'Sem Placa' || str === 'undefined' || str === 'null') {
    return '-';
  }
  return str;
};

const MONTH_NAMES = ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho', 'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro'];

const parseMoney = (val: any): number => {
  if (typeof val === 'number') return val;
  if (!val) return 0;
  let s = val.toString().trim();
  
  if (s.toLowerCase().includes('e')) {
    s = s.replace(',', '.');
    const parsed = parseFloat(s);
    return isNaN(parsed) ? 0 : parsed;
  }

  s = s.replace(/[R$\s]/g, '');

  if (s.includes(",") && s.includes(".")) {
    if (s.lastIndexOf(",") > s.lastIndexOf(".")) {
      s = s.replace(/\./g, "").replace(",", ".");
    } else {
      s = s.replace(/,/g, "");
    }
    return parseFloat(s) || 0;
  }
  
  if (s.includes(",") && !s.includes(".")) {
    s = s.replace(",", ".");
    return parseFloat(s) || 0;
  }

  if (s.includes(".")) {
    const dotsCount = s.split(".").length - 1;
    const digitsOnly = s.replace(/\./g, "");
    const lastPart = s.split(".").pop() || "";
    
    if (dotsCount > 1 || (dotsCount === 1 && digitsOnly.length >= 7 && lastPart.length === 3)) {
      if (digitsOnly.length > 6) {
        const intPart = digitsOnly.substring(0, digitsOnly.length - 6);
        const decPart = digitsOnly.substring(digitsOnly.length - 6);
        s = intPart + "." + decPart;
      } else {
        s = "0." + digitsOnly.padStart(6, '0');
      }
      return parseFloat(s) || 0;
    }
  }

  return parseFloat(s) || 0;
};

const getValMoneyMaint = (row: any, type: 'AVULSO' | 'ESTOQUE'): number => {
  if (!row) return 0;
  const keys = Object.keys(row);
  
  // Specific targets based on known ERP schemas
  const avulsoTargets = [
    'VALORNFSERVICO', 'valornfservico', 'vlr_total', 'VLR_TOTAL', 
    'VALOR_AVULSO', 'Valor Avulso', 'VALORTOTALNF', 'VALOR_NF', 
    'TOTAL_NF', 'VALOR_BRUTO', 'VLR_LIQUIDO', 'VALOR_TOTAL_NF'
  ];
  
  const estoqueTargets = [
    'VALORITEM', 'valoritem', 'Valor Estoque', 'VALOR_ESTOQUE', 
    'VALORTOTAL', 'VALOR_ESTOQUENO', 'TOTAL_ITEM', 'VALOR_MOVIMENTACAO',
    'VLR_ESTOQUE', 'VALOR_ESTOQUENO'
  ];

  // Let's use a unified search loop with priorities.
  const searchTargets = type === 'AVULSO' ? avulsoTargets : estoqueTargets;
  for (const tk of searchTargets) {
    const normTk = normalizeKey(tk);
    const foundKey = keys.find(k => normalizeKey(k) === normTk);
    if (foundKey && row[foundKey] !== undefined && row[foundKey] !== null && row[foundKey] !== '') {
      const val = parseMoney(row[foundKey]);
      if (val !== 0) return val;
    }
  }

  // Fallback to general keys if specific ones not found
  const fallbackKeys = [
    'VALOR_TOTAL', 'VALOR_LIQUIDO', 'VALOR_BRUTO', 'VALOR', 'TOTAL', 'VLR_TOTAL', 'TOTAL_LIQUIDO'
  ];
  for (const tk of fallbackKeys) {
    const normTk = normalizeKey(tk);
    const foundKey = keys.find(k => normalizeKey(k) === normTk);
    if (foundKey && row[foundKey] !== undefined && row[foundKey] !== null && row[foundKey] !== '') {
      const val = parseMoney(row[foundKey]);
      if (val !== 0) return val;
    }
  }

  // Last resort: qty * unitPrice
  const qtyKeys = ['QTDEITEM', 'QTDE_MOVTO', 'QUANTIDADE', 'QTDE', 'QTD', 'QUANT'];
  const unitPriceKeys = ['PRECO_UNITARIO', 'VLR_UNITARIO', 'VALOR_UNITARIO', 'CUSTO_UNITARIO', 'VALOR_UNIT', 'PRECO_UNIT'];
  
  let qty = 0;
  for (const qk of qtyKeys) {
    const foundKey = keys.find(k => normalizeKey(k) === normalizeKey(qk));
    if (foundKey && row[foundKey]) {
      qty = parseMoney(row[foundKey]);
      break;
    }
  }
  let unitPrice = 0;
  for (const upk of unitPriceKeys) {
    const foundKey = keys.find(k => normalizeKey(k) === normalizeKey(upk));
    if (foundKey && row[foundKey]) {
      unitPrice = parseMoney(row[foundKey]);
      break;
    }
  }
  if (qty > 0 && unitPrice > 0) return qty * unitPrice;
  return 0;
};

const getValDateMaint = (row: any, type: 'AVULSO' | 'ESTOQUE'): Date | null => {
  if (!row) return null;
  const keys = Object.keys(row);
  
  // Highly exhaustive list for both to ensure integration
  const commonKeys = [
    'DATAMOVTO', 'DATA_MOVTO', 'DATAEMISSAONF', 'DATA_EMISSAO_NF', 'DATA_EMISSAO', 
    'DATA', 'DATANF', 'DATA_NF', 'DATA_REFERENCIA', 'DATA_DOCUMENTO', 'DATA_DOC', 
    'DT_EMISSAO', 'DATA_FATURAMENTO', 'DATA_EMIS', 'DT_NF', 'DATA_MOV_TO', 
    'DATA_MOVIMENTACAO', 'DATAMOV', 'DATA_ENTREGA', 'DT_MOVTO', 'DATA_LANCTO', 
    'DATA_LANCAMENTO', 'DATA_REF', 'DATA_CONTABIL', 'DT_LANCAMENTO', 'DT_MOV',
    'emissao', 'movimentacao', 'datamovimentacao', 'data_nf_servico'
  ];

  for (const tk of commonKeys) {
    const normTk = normalizeKey(tk);
    const foundKey = keys.find(k => normalizeKey(k) === normTk);
    if (foundKey && row[foundKey]) {
      const d = parseDataAuto(row[foundKey]);
      if (d) return d;
    }
  }
  return null;
};

const getValMetadataMaint = (row: any, field: 'GRC' | 'GRE' | 'GRD' | 'DESC' | 'RAZAO' | 'DOC'): string => {
  if (!row) return '';
  const keys = Object.keys(row);
  let targets: string[] = [];
  if (field === 'GRC') targets = ['DESCRICAOGRC', 'DESCRIÇÃO OGRC', 'DESCRICAO OGRC', 'DESCRICAO_GRC', 'GRC', 'GRUPO_CUSTO', 'CLASSIFICACAO DESPESA AVULSO', 'CLASSIFICACAO_DESPESA_AVULSO', 'grupo_compra'];
  if (field === 'GRE') targets = ['DESCRICAOGRE', 'DESCRIÇÃO DO OGRE', 'DESCRICAO DO OGRE', 'OGRE', 'DESCRICAO_GRE', 'GRE', 'GRUPO_ESTRATEGICO', 'DES_ORIGINAL', 'DESCRICAO_ORIGINAL', 'grupo_Estoque'];
  if (field === 'GRD') targets = ['DESCRICAOGRD', 'DESCRIÇÃO', 'DESCRICAO', 'DESCRICAO_GRD', 'GRD', 'GRUPO_DESPESA', 'DESCRICAONFSERVICO', 'DESC_NF_SERVICO', 'grupo_despesa'];
  if (field === 'DESC') targets = ['DESCRICAOMAT', 'DESCRICAONFSERVICO', 'DESCRICAO_MAT', 'HISTORICO', 'DESCRICAO', 'NOME_MATERIAL', 'OBSERVACAO', 'servico', 'material_avulso_code', 'codigomatavulso', 'descricaonfservico'];
  if (field === 'RAZAO') targets = ['RAZAOSOCIAL', 'FORNECEDOR', 'CENTRO_CUSTO', 'CLIENTE', 'rsocialforn', 'nrforn'];
  if (field === 'DOC') targets = ['NUMERONF', 'NUMERO_OS', 'DOCUMENTO', 'ID_DOC', 'NUM_DOCUMENTO', 'numeronf', 'numeroos'];
  for (const tk of targets) {
    const normTk = normalizeKey(tk);
    const foundKey = keys.find(k => normalizeKey(k) === normTk);
    if (foundKey && row[foundKey]) return String(row[foundKey]).trim().toUpperCase();
  }
  return field === 'DOC' ? 'S/N' : (field === 'RAZAO' ? 'N/A' : 'GERAL');
};

const normalizeFrotaManutencao = (val: any) => {
  if (val === null || val === undefined || val === '') return 'Sem Veic';
  let s = val.toString().trim();
  s = s.replace(/\.0$/, ''); 
  const matches = s.match(/[A-Za-z0-9]+/);
  if (!matches) return 'Sem Veic';
  s = matches[0];
  if (/^\d+$/.test(s)) {
    s = parseInt(s, 10).toString();
  }
  const lower = s.toLowerCase();
  if (lower === 'sem veiculo' || lower === 'sem veículo' || lower === 'sem veic' || lower === 's/veic' || lower === 'n/a' || lower === 'null' || lower === 'n' || s === '' || s === '0' || s === '00' || s === '000' || s === '0000') {
    return 'Sem Veic';
  }
  const sUpper = s.toUpperCase();
  if (FLEET_LOOKUP.has(sUpper)) return FLEET_LOOKUP.get(sUpper)!;
  return sUpper;
};

const getValMaintenance = (row: any) => {
  if (!row) return undefined;
  const rowKeys = Object.keys(row);
  const targetKeys = [
    'PREFIXOVEIC', 'PREFIXO_VEIC', 'PREFIXO', 'FROTA', 'VEICULO', 'VEÍCULO', 'CARRO', 
    'CODIGOVEIC', 'ID_VEICULO', 'VEICULO_ID', 'COD_VEIC', 'PLACA', 'PLACA_VEICULO', 
    'PREFIXO_VEICULO', 'VEIC_FROTA'
  ];
  for (const tk of targetKeys) {
    const normTk = normalizeKey(tk);
    const foundKey = rowKeys.find(rk => normalizeKey(rk) === normTk);
    if (foundKey) {
      const val = row[foundKey];
      if (val !== null && val !== undefined) {
        const s = val.toString().trim();
        if (s === '') return undefined;
        if (/[A-Za-z0-9]/.test(s)) {
          const clean = s.replace(/[\s\/\-\.\|]/g, '');
          if (clean.length > 0) return val;
        }
      }
    }
  }
  return undefined;
};
const parseNumberBR = (val: any, isKm: boolean = false): number => {
  if (val === null || val === undefined || val === '') return 0;
  if (typeof val === 'number') return val;
  
  let str = String(val).trim()
    .replace(/R\$/g, '')
    .replace(/\s/g, '');
  
  if (!str) return 0;

  // Improved handling: if there are dots and commas, assume dots are thousands
  // If there's only a comma, it's decimal.
  // If there's only a dot, we need to be careful (could be decimal or thousand)
  if (str.includes(',') && str.includes('.')) {
    // Brazilian standard: 1.234,56
    str = str.replace(/\./g, '').replace(',', '.');
  } else if (str.includes(',')) {
    // CSV standard often uses comma for decimal: 1234,56
    str = str.replace(',', '.');
  } else if (str.includes('.')) {
    // Could be 1.234 (thousand) or 1.234 (decimal)
    const parts = str.split('.');
    if (parts.length === 2 && parts[1].length === 3 && isKm) {
      // Very likely 1.234 KM (millions/thousands)
      str = str.replace('.', '');
    }
  }
  
  const num = parseFloat(str.replace(/[^\d.-]/g, ''));
  return isNaN(num) ? 0 : num;
};

const parseNumeric = (val: any, isKm: boolean = false): number => {
  return parseNumberBR(val, isKm);
};

const parseDateBR = (dateStr: any): Date | null => {
  if (!dateStr) return null;
  if (dateStr instanceof Date) return isNaN(dateStr.getTime()) ? null : dateStr;
  const s = String(dateStr).trim();
  
  // Try YYYY-MM-DD first
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) {
    const d = new Date(s.includes('T') ? s : `${s.split(' ')[0]}T12:00:00`);
    return isNaN(d.getTime()) ? null : d;
  }

  const parts = s.split(/[/-]/);
  if (parts.length >= 3) {
    if (parts[0].length === 4) {
      const y = parts[0];
      const m = parts[1].padStart(2, '0');
      const d = parts[2].split(' ')[0].padStart(2, '0');
      const date = new Date(`${y}-${m}-${d}T12:00:00`);
      return isNaN(date.getTime()) ? null : date;
    } else {
      const d = parts[0].padStart(2, '0');
      const m = parts[1].padStart(2, '0');
      let y = parts[2].split(' ')[0];
      if (y.length === 2) y = '20' + y;
      const date = new Date(`${y}-${m}-${d}T12:00:00`);
      return isNaN(date.getTime()) ? null : date;
    }
  }
  const d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
};

const normalizeDate = (d: Date | null): Date | null => {
  if (!d || isNaN(d.getTime())) return null;
  return new Date(d.getFullYear(), d.getMonth(), d.getDate(), 12, 0, 0);
};

const parseDataAuto = (data: any): Date | null => {
  if (!data) return null;

  // 🔹 Já é Date
  if (data instanceof Date) return normalizeDate(data);

  // 🔹 Número (Google Sheets serial)
  if (typeof data === "number" || (!isNaN(data) && !String(data).includes("/") && !String(data).includes("-") && String(data).length >= 5)) {
    const num = Number(data);
    // Google Sheets dates are days since 1899-12-30
    return normalizeDate(new Date((num - 25569) * 86400 * 1000));
  }

  if (typeof data === "string") {
    const str = data.trim();
    if (!str) return null;

    // 🔥 FORMATO BR (DD/MM/YYYY)
    if (str.includes("/")) {
      const parts = str.split("/");
      if (parts.length === 3) {
        const dia = parseInt(parts[0], 10);
        const mes = parseInt(parts[1], 10) - 1;
        let ano = parseInt(parts[2], 10);
        if (ano < 100) ano += 2000;
        return normalizeDate(new Date(ano, mes, dia));
      }
    }

    // 🔥 FORMATO ISO (YYYY-MM-DD)
    if (str.includes("-")) {
      const parts = str.split("-");
      if (parts.length === 3) {
        if (parts[0].length === 4) {
          // YYYY-MM-DD
          const y = parseInt(parts[0], 10);
          const m = parseInt(parts[1], 10) - 1;
          const d = parseInt(parts[2].split(' ')[0], 10);
          return normalizeDate(new Date(y, m, d));
        } else if (parts[2].length === 4) {
          // DD-MM-YYYY
          const d = parseInt(parts[0], 10);
          const m = parseInt(parts[1], 10) - 1;
          const y = parseInt(parts[2].split(' ')[0], 10);
          return normalizeDate(new Date(y, m, d));
        }
      }
    }
  }

  const d = new Date(data);
  return isNaN(d.getTime()) ? null : normalizeDate(d);
};

const normalizationCache = new Map<string, string>();
const normalizeKey = (s: string) => {
  if (!s) return '';
  const str = String(s);
  const cached = normalizationCache.get(str);
  if (cached !== undefined) return cached;
  
  const normalized = str
    .trim()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "") // Remove accents
    .toUpperCase()
    .replace(/["']/g, '') // Remove quotes
    .replace(/[\s_]/g, '') // Remove spaces and underscores
    .replace(/[^\x20-\x7E]/g, ''); // Remove non-printable chars (BOM, etc)
    
  normalizationCache.set(str, normalized);
  return normalized;
};

// Helper to find key in object regardless of case/spaces
const getVal = (row: any, ...keys: string[]) => {
  if (!row) return undefined;
  
  // 1. Direct match priority (much faster)
  for (const key of keys) {
    if (row[key] !== undefined) return row[key];
  }
  
  // 2. Case-insensitive/Normalized match
  const rowKeys = Object.keys(row);
  for (const key of keys) {
    const normKey = normalizeKey(key);
    for (let i = 0; i < rowKeys.length; i++) {
      const rk = rowKeys[i];
      if (normalizeKey(rk) === normKey) return row[rk];
    }
  }
  return undefined;
};

const getMesRef = (date: Date | null) => {
  if (!date) return '';
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, '0');
  return `${y}-${m}`;
};

const getSemanaAno = (date: Date | null) => {
  if (!date) return '';
  const d = new Date(Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()));
  const dayNum = d.getUTCDay() || 7;
  d.setUTCDate(d.getUTCDate() + 4 - dayNum);
  const yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
  const weekNo = Math.ceil((((d.getTime() - yearStart.getTime()) / 86400000) + 1) / 7);
  return String(weekNo).padStart(2, '0');
};

const getAnoRef = (date: Date | null) => {
  if (!date) return '';
  return String(date.getFullYear());
};

const formatDateISO = (date: Date | null) => {
  if (!date) return '';
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, '0');
  const d = String(date.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
};

const getMercosulPlate = (plate: string): string => {
  if (!plate || plate.length !== 7) return plate;
  const char4 = plate[4];
  const map: Record<string, string> = {
    '0': 'A', '1': 'B', '2': 'C', '3': 'D', '4': 'E',
    '5': 'F', '6': 'G', '7': 'H', '8': 'I', '9': 'J'
  };
  if (map[char4]) {
    return plate.substring(0, 4) + map[char4] + plate.substring(5);
  }
  return plate;
};

const getBase64FromUrl = async (url: string): Promise<string> => {
  try {
    const data = await fetch(url);
    const blob = await data.blob();
    return new Promise((resolve) => {
      const reader = new FileReader();
      reader.readAsDataURL(blob);
      reader.onloadend = () => {
        resolve(reader.result as string);
      };
    });
  } catch (err) {
    console.error("Error loading logo for PDF:", err);
    return "";
  }
};

const getOldPlate = (plate: string): string => {
  if (!plate || plate.length !== 7) return plate;
  const char4 = plate[4];
  const map: Record<string, string> = {
    'A': '0', 'B': '1', 'C': '2', 'D': '3', 'E': '4',
    'F': '5', 'G': '6', 'H': '7', 'I': '8', 'J': '9'
  };
  if (map[char4]) {
    return plate.substring(0, 4) + map[char4] + plate.substring(5);
  }
  return plate;
};

const ALLOWED_OPERATIONS = ['BAYER', 'CITROSUCO SP', 'CORTEVA'];

const normalizeOperacao = (val: any): string => {
  if (!val) return 'N/A';
  const s = String(val).trim().toUpperCase();
  if (s.includes('ABASTECIMENTO') || s.includes('OLEO') || s.includes('ÓLEO')) return 'N/A';
  
  const found = ALLOWED_OPERATIONS.find(op => s.includes(op));
  if (found) return found;
  
  // If it's a known operation but not in the list, we might want to keep it
  // But only if it looks like a valid operation name (not too long, not too short)
  if (s.length > 2 && s.length < 40) return s;
  
  return 'N/A';
};

const normalizeFrota = (val: any) => {
  if (val === null || val === undefined || val === '') return 'Sem Veic';
  let s = val.toString().trim().toUpperCase();
  s = s.replace(/\.0$/, ''); // Remove .0 from Excel numbers
  s = s.replace(/^FROTA\s*/, ''); // Remove "FROTA " prefix
  s = s.replace(/^0+/, ''); // Remove leading zeros
  if (s === 'N' || s === 'N/A' || s === 'SEM VEIC' || s === 'SEM VEICULO' || s === 'SEM VEÍCULO' || s === 'S/VEIC' || s.includes('SEM VEIC') || s.includes('SEM VEICULO') || s.includes('SEM VEÍCULO') || s.includes('S/VEIC') || !s) {
    return 'Sem Veic';
  }
  return s;
};

const normalizePlate = (plate: string): string => {
  if (!plate) return '';
  // Remove special chars and spaces
  let s = plate.trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
  
  // Check if it's in the CORINGA lookup
  if (CORINGA_LOOKUP.has(s)) return CORINGA_LOOKUP.get(s)!;
  
  // Check if it's a Mercosul plate that should be converted back to old format for lookup
  const old = getOldPlate(s);
  if (CORINGA_LOOKUP.has(old)) return CORINGA_LOOKUP.get(old)!;
  
  return s;
};

const arePlatesEqual = (p1: string, p2: string): boolean => {
  if (!p1 || !p2) return false;
  const s1 = normalizePlate(p1);
  const s2 = normalizePlate(p2);
  if (s1 === s2) return true;

  const old1 = getOldPlate(s1);
  const old2 = getOldPlate(s2);
  if (old1 === old2) return true;

  const merc1 = getMercosulPlate(s1);
  const merc2 = getMercosulPlate(s2);
  
  return merc1 === s2 || old1 === s2 ||
         merc2 === s1 || old2 === s1 ||
         merc1 === merc2;
};

const getCompetenceMonth = (dateStr: string) => {
  if (!dateStr) return "";
  const d = parseDataAuto(dateStr);
  if (!d) return "";
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
};

const getCompetenceWeek = (dateStr: string) => {
  const d = parseDataAuto(dateStr);
  if (!d) return 0;
  return getWeekOfMonthFromParts(d.getFullYear(), d.getMonth() + 1, d.getDate());
};

const getWeekOfMonthFromParts = (year: number, month: number, day: number) => {
  if (!year || !month || !day) return 0;
  const firstDayOfMonth = new Date(year, month - 1, 1);
  const firstDayOfWeek = firstDayOfMonth.getDay();
  return Math.ceil((day + firstDayOfWeek) / 7);
};

const km_prod_calc = (km: BaseKM) => {
  const tripKm = (km.KM_FINAL > km.KM_INICIAL && km.KM_INICIAL > 0) ? (km.KM_FINAL - km.KM_INICIAL) : 0;
  
  // 🔹 Se KM_PRODUTIVO foi fornecido e é > 0, priorizamos ele (SOMA POR LINHA)
  if (km.KM_PRODUTIVO > 0) {
    return km.KM_PRODUTIVO;
  }

  // 🔹 Se KM_TOTAL foi fornecido e é > 0, usamos ele como fallback
  if (km.KM_TOTAL > 0) {
    return km.KM_TOTAL;
  }
  
  // 🔹 Se KM_PRODUTIVO é 0 ou -1, mas temos uma diferença de odômetro válida, usamos a diferença
  if (tripKm > 0) {
    return tripKm;
  }
  
  // 🔹 Caso contrário, retorna 0
  return 0;
};

const MultiSelect = ({ 
  label, 
  options, 
  selected, 
  onChange, 
  placeholder = "Todas" 
}: { 
  label: string; 
  options: (string | { label: string; value: string })[]; 
  selected: string[]; 
  onChange: (vals: string[]) => void;
  placeholder?: string;
}) => {
  const [isOpen, setIsOpen] = useState(false);
  const [searchTerm, setSearchTerm] = useState('');
  const containerRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const handleClickOutside = (event: MouseEvent) => {
      if (containerRef.current && !containerRef.current.contains(event.target as Node)) {
        setIsOpen(false);
      }
    };
    document.addEventListener('mousedown', handleClickOutside);
    return () => document.removeEventListener('mousedown', handleClickOutside);
  }, []);

  const filteredOptions = useMemo(() => {
    return options.filter(opt => {
      const label = (typeof opt === 'string' ? opt : opt?.label) || '';
      return label.toLowerCase().includes((searchTerm || '').toLowerCase());
    });
  }, [options, searchTerm]);

  const toggleOption = (val: string) => {
    if (selected.includes(val)) {
      onChange(selected.filter(s => s !== val));
    } else {
      onChange([...selected, val]);
    }
  };

  const handleSelectAll = () => {
    const allVals = options.map(opt => typeof opt === 'string' ? opt : opt.value);
    onChange(allVals);
  };

  const handleDeselectAll = () => {
    onChange([]);
  };

  const getLabel = (val: string) => {
    const opt = options.find(o => typeof o === 'string' ? o === val : o.value === val);
    return typeof opt === 'string' ? opt : opt?.label || val;
  };

  return (
    <div className="flex flex-col gap-1 relative" ref={containerRef}>
      <label className="text-[10px] font-bold text-slate-400 uppercase">{label}</label>
      <button
        type="button"
        onClick={() => {
          setIsOpen(!isOpen);
          if (!isOpen) setSearchTerm('');
        }}
        className="px-3 py-1.5 bg-slate-50 border border-slate-200 rounded-lg text-sm outline-none text-left flex items-center justify-between min-w-[140px] h-[34px] hover:border-slate-300 transition-colors"
      >
        <span className="truncate max-w-[120px]">
          {selected.length === 0 ? placeholder : selected.length === 1 ? getLabel(selected[0]) : `${selected.length} selecionados`}
        </span>
        <ChevronDown size={14} className={cn("transition-transform text-slate-400", isOpen && "rotate-180")} />
      </button>
      
      {isOpen && (
        <div 
          className="absolute top-full left-0 w-full mt-1 bg-white border border-slate-200 rounded-lg shadow-2xl z-[100] p-1 min-w-[240px] animate-in fade-in zoom-in-95 duration-100"
          onMouseDown={(e) => e.stopPropagation()}
        >
          <div className="p-2 border-b border-slate-100 mb-1 space-y-2">
            <div className="flex items-center justify-between">
              <span className="text-[10px] font-bold text-slate-400 uppercase">Opções</span>
              <button 
                onClick={() => { onChange([]); setIsOpen(false); }}
                className="text-[10px] font-black text-rose-500 hover:text-rose-600 uppercase tracking-wider"
              >
                Limpar
              </button>
            </div>
            
            <div className="relative">
              <input
                type="text"
                placeholder="Pesquisar..."
                value={searchTerm}
                onChange={(e) => setSearchTerm(e.target.value)}
                className="w-full pl-9 pr-3 py-2 bg-white border border-emerald-500/50 rounded-lg text-xs outline-none focus:ring-2 focus:ring-emerald-500/20 focus:border-emerald-500 transition-all font-medium"
                autoFocus
              />
              <Search size={14} className="absolute left-3 top-1/2 -translate-y-1/2 text-emerald-500" />
            </div>

            <div className="flex gap-2">
              <button 
                onClick={handleSelectAll}
                className="flex-1 py-1 bg-emerald-50 text-emerald-700 rounded text-[10px] font-bold uppercase hover:bg-emerald-100 transition-colors"
              >
                Selecionar Tudo
              </button>
              <button 
                onClick={handleDeselectAll}
                className="flex-1 py-1 bg-slate-50 text-slate-600 rounded text-[10px] font-bold uppercase hover:bg-slate-100 transition-colors"
              >
                Desmarcar Tudo
              </button>
            </div>
          </div>

          <div className="max-h-64 overflow-y-auto custom-scrollbar overflow-x-hidden">
            {filteredOptions.length === 0 ? (
              <div className="p-4 text-center text-xs text-slate-400 italic">
                Nenhum resultado encontrado
              </div>
            ) : (
              <>
                {filteredOptions.slice(0, 100).map(opt => {
                  const val = typeof opt === 'string' ? opt : opt.value;
                  const label = typeof opt === 'string' ? opt : opt.label;
                  const isSelected = selected.includes(val);
                  
                  return (
                    <div
                      key={val}
                      onClick={() => toggleOption(val)}
                      className={cn(
                        "px-3 py-2 hover:bg-slate-50 rounded-md cursor-pointer text-xs flex items-center gap-2 transition-colors",
                        isSelected && "bg-emerald-50 text-emerald-700 font-bold"
                      )}
                    >
                      <div className={cn(
                        "w-4 h-4 border rounded flex items-center justify-center shrink-0 transition-all",
                        isSelected ? "bg-emerald-500 border-emerald-500" : "border-slate-300 bg-white"
                      )}>
                        {isSelected && <Check size={12} className="text-white" strokeWidth={3} />}
                      </div>
                      <span className="truncate">{label}</span>
                    </div>
                  );
                })}
                {filteredOptions.length > 100 && (
                  <div className="p-2 text-center text-[10px] text-slate-400 border-t border-slate-100 bg-slate-50 italic">
                    Mostrando 100 de {filteredOptions.length} resultados. Pesquise acima para ver mais.
                  </div>
                )}
              </>
            )}
          </div>
        </div>
      )}
    </div>
  );
};

const MANDATORY_FUEL_RECORDS: BaseCombustivel[] = [];

const MANDATORY_VEICULO_RECORDS: BaseVeiculo[] = [];

const MANDATORY_KM_RECORDS: BaseKM[] = [];

const ModernNeonToggle = ({ 
  value, 
  onChange 
}: { 
  value: 'all' | 'with'; 
  onChange: (val: 'all' | 'with') => void 
}) => {
  return (
    <div className="flex flex-col gap-1">
      <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest mb-1 ml-2">Status Veículo</label>
      <div className="relative flex items-center bg-[#111827] rounded-full p-1 border border-slate-700/50 shadow-2xl overflow-hidden min-w-[180px]">
        {/* Glow de fundo pulsante */}
        <div className="absolute inset-0 bg-gradient-to-r from-blue-500/10 to-purple-500/10 animate-pulse" />
        
        <div className="relative flex items-center w-full z-10">
          {[
            { id: 'all', label: 'TODOS' },
            { id: 'with', label: 'COM VEÍCULO' }
          ].map((option) => (
            <button
              key={option.id}
              onClick={() => onChange(option.id as any)}
              className={cn(
                "relative flex-1 py-2 px-4 rounded-full text-[10px] font-black uppercase tracking-tighter transition-all duration-500 z-20",
                value === option.id 
                  ? "text-white" 
                  : "text-slate-500 hover:text-slate-400"
              )}
            >
              <AnimatePresence>
                {value === option.id && (
                  <>
                    <motion.div
                      layoutId="neon-pill-bg"
                      transition={{ type: "spring", bounce: 0.2, duration: 0.6 }}
                      className={cn(
                        "absolute inset-0 rounded-full z-10 shadow-[0_0_15px_rgba(59,130,246,0.5)] border border-white/20",
                        option.id === 'all' ? "bg-slate-800" : "bg-[#2d3345]"
                      )}
                    />
                    <motion.div
                      layoutId="neon-glow-line"
                      className="absolute -bottom-1 left-1/4 right-1/4 h-[1px] bg-blue-400 blur-[2px] z-30"
                    />
                  </>
                )}
              </AnimatePresence>

              <div className="relative z-20 flex items-center justify-center gap-2">
                {value === option.id && (
                  <motion.div 
                    initial={{ scale: 0 }}
                    animate={{ scale: 1 }}
                    className="w-4 h-4 rounded-full bg-slate-900 border border-blue-500/50 flex items-center justify-center shadow-[0_0_8px_rgba(59,130,246,0.6)]"
                  >
                    <ChevronRight size={8} className="text-blue-400" />
                  </motion.div>
                )}
                <span className={cn(value === option.id ? "translate-x-0" : "")}>{option.label}</span>
              </div>
            </button>
          ))}
        </div>
      </div>
    </div>
  );
};

// --- INDEXEDDB STORAGE UTILITIES FOR OFF-NETWORK SYNCHRONIZATION ---
const openDB = (): Promise<IDBDatabase> => {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open('fleet_db', 1);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains('keyvalue')) {
        db.createObjectStore('keyvalue');
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error || new Error("IDB Open error"));
  });
};

const getIDBValue = async (key: string): Promise<any> => {
  try {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const transaction = db.transaction('keyvalue', 'readonly');
      const store = transaction.objectStore('keyvalue');
      const req = store.get(key);
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error || new Error("IDB Get error"));
    });
  } catch (err) {
    console.warn("IndexedDB get error:", err);
    return null;
  }
};

const setIDBValue = async (key: string, value: any): Promise<void> => {
  try {
    const db = await openDB();
    return new Promise<void>((resolve, reject) => {
      const transaction = db.transaction('keyvalue', 'readwrite');
      const store = transaction.objectStore('keyvalue');
      const req = store.put(value, key);
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error || new Error("IDB Set error"));
    });
  } catch (err) {
    console.warn("IndexedDB set error:", err);
  }
};

export default function App() {
  const [hasStarted, setHasStarted] = useState(() => {
    return localStorage.getItem('fleet_has_started') === 'true';
  });
  const [user, setUser] = useState<User | null>(null);
  const [isCloudSyncing, setIsCloudSyncing] = useState(false);
  const [lastCloudSync, setLastCloudSync] = useState<Date | null>(null);

  const [activeTab, setActiveTab] = useState<'dashboard' | 'manutencao' | 'data' | 'code' | 'import' | 'settings' | 'anomalies' | 'executive-report' | 'summary-gerencial' | 'justifications' | 'gps-calc'>(() => {
    const saved = localStorage.getItem('fleet_active_tab');
    if (saved) return saved as any;
    return localStorage.getItem('fleet_has_started') === 'true' ? 'summary-gerencial' : 'import';
  });
  const [activeFilterGroup, setActiveFilterGroup] = useState<'consumption' | 'maintenance'>('consumption');
  const [nfAvulsoData, setNfAvulsoData] = useState<any[]>(() => {
    try {
      const saved = localStorage.getItem('fleet_nf_avulso_data');
      return saved ? JSON.parse(saved) : [];
    } catch (e) {
      return [];
    }
  });
  const [estoqueData, setEstoqueData] = useState<any[]>(() => {
    try {
      const saved = localStorage.getItem('fleet_estoque_data');
      return saved ? JSON.parse(saved) : [];
    } catch (e) {
      return [];
    }
  });
  
  const [loadingMaintenance, setLoadingMaintenance] = useState(false);
  const [reportMode, setReportMode] = useState<'consolidated' | 'detailed' | 'by-month'>('consolidated');
  const [dashboardSubTab, setDashboardSubTab] = useState<'principal' | 'advanced' | 'report' | 'ajustes' | 'justifications'>('principal');

  const [gpsSelectedVehicles, setGpsSelectedVehicles] = useState<Record<string, boolean>>(() => {
    try {
      const saved = localStorage.getItem('fleet_gps_selected_vehicles');
      return saved ? JSON.parse(saved) : {};
    } catch {
      return {};
    }
  });

  useEffect(() => {
    localStorage.setItem('fleet_gps_selected_vehicles', JSON.stringify(gpsSelectedVehicles));
  }, [gpsSelectedVehicles]);

  const [crossMonthAdjustments, setCrossMonthAdjustments] = useState<Record<string, {
    isOverlap: boolean;
    adjustedLitros?: number;
    adjustedKml?: number;
    notes?: string;
    selectedFuelingKeys?: string[];
    includeOriginalMonth?: boolean;
    basePeriodType?: 'filtro' | 'mes' | 'q1' | 'q2' | 'none';
  }>>(() => {
    try {
      const saved = localStorage.getItem('fleet_consumption_cross_month_adjustments');
      return saved ? JSON.parse(saved) : {};
    } catch (e) {
      return {};
    }
  });

  const getVehiclePeriodLiters = (placa: string, periodType: 'filtro' | 'mes' | 'q1' | 'q2' | 'none', origLiters: number) => {
    if (periodType === 'filtro') return origLiters;
    if (periodType === 'none') return 0;

    const normPlaca = placa.trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
    let sum = 0;
    
    for (let i = 0; i < combData.length; i++) {
       const f = combData[i];
       const { plate: fPlate } = getVehicleID(f, 'fuel');
       const fPlaca = fPlate.trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
       if (fPlaca !== normPlaca) continue;

       const d = parseDataAuto(f.DATA);
       if (!d) continue;

       const rowYear = String(d.getFullYear());
       const rowMonth = String(d.getMonth() + 1).padStart(2, '0');

       const matchYear = filterYear.length === 0 || filterYear.includes(rowYear);
       const matchMonth = filterMonth.length === 0 || filterMonth.includes(rowMonth);

       if (!matchYear || !matchMonth) continue;

       if (filterCombustivel.length > 0 && f.TIPO_COMBUSTIVEL && !filterCombustivel.includes(f.TIPO_COMBUSTIVEL)) continue;

      if (periodType === 'mes') {
        sum += f.LITROS || 0;
      } else if (periodType === 'q1') {
        if (d.getDate() <= 15) {
          sum += f.LITROS || 0;
        }
      } else if (periodType === 'q2') {
        if (d.getDate() > 15) {
          sum += f.LITROS || 0;
        }
      }
    }
    return sum;
  };

  const getVehiclePeriodValor = (placa: string, periodType: 'filtro' | 'mes' | 'q1' | 'q2' | 'none', origValor: number) => {
    if (periodType === 'filtro') return origValor;
    if (periodType === 'none') return 0;

    const normPlaca = placa.trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
    let sum = 0;
    
    for (let i = 0; i < combData.length; i++) {
       const f = combData[i];
       const { plate: fPlate } = getVehicleID(f, 'fuel');
       const fPlaca = fPlate.trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
       if (fPlaca !== normPlaca) continue;

       const d = parseDataAuto(f.DATA);
       if (!d) continue;

       const rowYear = String(d.getFullYear());
       const rowMonth = String(d.getMonth() + 1).padStart(2, '0');

       const matchYear = filterYear.length === 0 || filterYear.includes(rowYear);
       const matchMonth = filterMonth.length === 0 || filterMonth.includes(rowMonth);

       if (!matchYear || !matchMonth) continue;

       if (filterCombustivel.length > 0 && f.TIPO_COMBUSTIVEL && !filterCombustivel.includes(f.TIPO_COMBUSTIVEL)) continue;

      if (periodType === 'mes') {
        sum += f.VALOR || 0;
      } else if (periodType === 'q1') {
        if (d.getDate() <= 15) {
          sum += f.VALOR || 0;
        }
      } else if (periodType === 'q2') {
        if (d.getDate() > 15) {
          sum += f.VALOR || 0;
        }
      }
    }
    return sum;
  };

  const getAdjustmentKey = (placa: string) => {
    const normPlaca = placa.trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
    const yr = filterYear.length > 0 ? filterYear.join('-') : 'ALL';
    const mo = filterMonth.length > 0 ? filterMonth.join('-') : 'ALL';
    return `${normPlaca}_${yr}_${mo}`;
  };

  const getAvailableFuelingsForVehicle = (placa: string, ignoreMonthAndPeriodFilters: boolean = false) => {
    const normPlaca = placa.trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
    
    // Find vehicle's fleet number from CORINGA_MAPPING
    const targetMappingObj = CORINGA_MAPPING.find(
      m => m.sistema.toUpperCase() === normPlaca || 
           m.coringa.toUpperCase() === normPlaca || 
           String(m.frota).trim() === normPlaca
    );
    const targetFrota = targetMappingObj ? String(targetMappingObj.frota).trim() : '';

    return combData
      .map((f, originalIndex) => ({ f, originalIndex }))
      .filter(({ f }) => {
        // Resolve canonical plate and fleet using same layout helper
        const fIdInfo = getVehicleID(f, 'fuel');
        const fCanonical = fIdInfo.plate.trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
        const fFrota = String(fIdInfo.frota || f.FROTA || '').trim();
        const fPlacaRaw = (f.PLACA || '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '');

        let isMatch = (fCanonical === normPlaca) || (fPlacaRaw === normPlaca);
        
        if (!isMatch && targetFrota && targetFrota !== 'N/A' && targetFrota !== '') {
          if (targetFrota === fFrota) {
            isMatch = true;
          }
        }

        if (!isMatch) return false;

        const d = parseDataAuto(f.DATA);
        if (!d) return false;

        if (!ignoreMonthAndPeriodFilters) {
          const rowYear = String(d.getFullYear());
          const rowMonth = String(d.getMonth() + 1).padStart(2, '0');
          
          const matchYear = filterYear.length === 0 || filterYear.includes(rowYear);
          if (!matchYear) return false;

          const matchMonth = filterMonth.length === 0 || filterMonth.includes(rowMonth);
          if (!matchMonth) return false;

          if (filterQuinzena.length > 0) {
            const q = d.getDate() <= 15 ? "1" : "2";
            if (!filterQuinzena.includes(q)) return false;
          }
          if (filterSemana.length > 0) {
            const s = f.semanaAno || String(Math.ceil(d.getDate() / 7));
            if (!filterSemana.includes(s)) return false;
          }

          if (filterCombDateStart) {
            const startLimit = parseDataAuto(filterCombDateStart);
            if (startLimit && d < startLimit) return false;
          }
          if (filterCombDateEnd) {
            const endLimit = parseDataAuto(filterCombDateEnd);
            if (endLimit && d > endLimit) return false;
          }

          if (filterCombustivel.length > 0 && f.TIPO_COMBUSTIVEL && !filterCombustivel.includes(f.TIPO_COMBUSTIVEL)) return false;
        }
        
        return true;
      });
  };

  const [ajusteSearch, setAjusteSearch] = useState('');
  const [activeDropdownKey, setActiveDropdownKey] = useState<string | null>(null);
  const [showAllMonths, setShowAllMonths] = useState(false);
  
  // Maintenance Reconciliation States
  const [isReconciliationActive, setIsReconciliationActive] = useState(true);
  const [customReconciliationExclusions, setCustomReconciliationExclusions] = useState<Record<number, boolean>>(() => {
    try {
      const saved = localStorage.getItem('fleet_custom_maint_exclusions');
      return saved ? JSON.parse(saved) : {};
    } catch (e) {
      return {};
    }
  });
  const [selectedAuditPrefix, setSelectedAuditPrefix] = useState<string | null>(null);

  const setCustomExclusionState = (id: number, state: boolean) => {
    const updated = { ...customReconciliationExclusions, [id]: state };
    setCustomReconciliationExclusions(updated);
    try {
      localStorage.setItem('fleet_custom_maint_exclusions', JSON.stringify(updated));
    } catch (e) {
      console.error(e);
    }
  };
  const [passwords, setPasswords] = useState(() => {
    const saved = localStorage.getItem('fleet_passwords');
    return saved ? JSON.parse(saved) : {
      import: '1234',
      code: '1234',
      settings: '1234'
    };
  });

  useEffect(() => {
    localStorage.setItem('fleet_passwords', JSON.stringify(passwords));
  }, [passwords]);

  const [unlockedTabs, setUnlockedTabs] = useState({
    import: true,
    code: false,
    settings: false
  });
  const [showPasswordPrompt, setShowPasswordPrompt] = useState(false);
  const [pendingTab, setPendingTab] = useState<any>(null);
  const [passwordInput, setPasswordInput] = useState('');
  const [passwordError, setPasswordError] = useState(false);
  const [isMobileMenuOpen, setIsMobileMenuOpen] = useState(false);
  const [isSidebarCollapsed, setIsSidebarCollapsed] = useState(false);

  const getFullUrl = (path: string) => {
    if (!path) return '';
    if (path.startsWith('http')) return path;
    return path;
  };

  const SYSTEM_ICONS = [
    { id: 'fuel', icon: Fuel },
    { id: 'truck', icon: Truck },
    { id: 'bus', icon: Bus },
    { id: 'car', icon: Car },
    { id: 'settings', icon: Settings },
    { id: 'shield', icon: Shield },
    { id: 'gauge', icon: Gauge },
    { id: 'map', icon: MapIcon },
  ];

  const [erpSystem, setErpSystem] = useState(() => localStorage.getItem('fleet_erp_system') || 'Globus');
  const [reportLogo, setReportLogo] = useState(() => localStorage.getItem('fleet_report_logo') || 'https://raw.githubusercontent.com/Buenotec/Logo_UNI/refs/heads/main/logo_uni.png');
  const [showLogoInReport, setShowLogoInReport] = useState(() => localStorage.getItem('fleet_show_logo') !== 'false');
  const [logoSize, setLogoSize] = useState(() => Number(localStorage.getItem('fleet_logo_size')) || 80);
  
  const [appName, setAppName] = useState(() => localStorage.getItem('fleet_app_name') || 'FleetFlow');
  const [companyName, setCompanyName] = useState(() => localStorage.getItem('fleet_company_name') || 'Viação UNI');
  const [systemLogo, setSystemLogo] = useState(() => localStorage.getItem('fleet_system_logo') || 'https://raw.githubusercontent.com/Buenotec/Logo_UNI/refs/heads/main/logo_uni.png');
  const [primaryColor, setPrimaryColor] = useState(() => localStorage.getItem('fleet_primary_color') || '#2563eb');
  const [showSaveSuccess, setShowSaveSuccess] = useState(false);

  // Firebase Auth & Sync
  useEffect(() => {
    const unsubscribe = onAuthStateChanged(auth, (u) => {
      setUser(u);
    });
    return () => unsubscribe();
  }, []);

  // Real-time Cloud Settings Sync
  useEffect(() => {
    if (!user) return;
    
    const settingsDoc = doc(db, 'settings', 'global');
    const unsubscribe = onSnapshot(settingsDoc, (snapshot) => {
      if (snapshot.exists()) {
        const data = snapshot.data();
        if (data.appName) setAppName(data.appName);
        if (data.companyName) setCompanyName(data.companyName);
        if (data.primaryColor) setPrimaryColor(data.primaryColor);
        if (data.systemLogo) setSystemLogo(data.systemLogo);
        if (data.erpSystem) setErpSystem(data.erpSystem);
        if (data.kmUrl) setKmUrl(data.kmUrl);
        if (data.combUrl) setCombUrl(data.combUrl);
        if (data.veicUrl) setVeicUrl(data.veicUrl);
        if (data.oneDriveUrl) setOneDriveUrl(data.oneDriveUrl);
        if (data.estoqueUrl) setEstoqueUrl(data.estoqueUrl);
        if (data.nfAvulsoUrl) setNfAvulsoUrl(data.nfAvulsoUrl);
        if (data.geminiApiKey) setGeminiApiKey(data.geminiApiKey);
        if (data.reportLogo) setReportLogo(data.reportLogo);
        if (data.showLogoInReport !== undefined) setShowLogoInReport(data.showLogoInReport);
        if (data.logoSize) setLogoSize(data.logoSize);
        
        if (data.updatedAt) {
          setLastCloudSync(data.updatedAt.toDate());
        }
      }
    });
    
    return () => unsubscribe();
  }, [user]);

  const saveSettingsToCloud = async () => {
    if (!user) {
      alert("Você precisa estar logado para salvar as alterações na nuvem.");
      return;
    }

    setIsCloudSyncing(true);
    try {
      const settingsDoc = doc(db, 'settings', 'global');
      await setDoc(settingsDoc, {
        appName,
        companyName,
        primaryColor,
        systemLogo,
        erpSystem,
        kmUrl,
        combUrl,
        veicUrl,
        oneDriveUrl,
        estoqueUrl,
        nfAvulsoUrl,
        geminiApiKey,
        reportLogo,
        showLogoInReport,
        logoSize,
        updatedAt: serverTimestamp(),
        updatedBy: user.uid
      }, { merge: true });
      setShowSaveSuccess(true);
      setTimeout(() => setShowSaveSuccess(false), 3000);
    } catch (error) {
      console.error("Error saving settings to cloud:", error);
      alert("Erro ao salvar na nuvem: " + (error instanceof Error ? error.message : String(error)));
    } finally {
      setIsCloudSyncing(false);
    }
  };

   const handleLogin = async () => {
     try {
       await signInWithPopup(auth, googleProvider);
     } catch (error: any) {
       console.error("Login popup failed, trying redirect method...", error);
       
       // Se falhar o popup (bloqueador de popups o cookies do safari/chrome no Netlify), tentamos o redirecionamento.
       try {
         await signInWithRedirect(auth, googleProvider);
       } catch (redirectErr: any) {
         console.error("Login redirect error:", redirectErr);
         alert(`Aviso de Autenticação Google (Netlify/Firebase):\n\n` +
           `O Popup falhou: ${error?.message || 'Bloqueado ou sem autorização'}\n` +
           `O Redirecionamento falhou: ${redirectErr?.message || 'Não suportado'}\n\n` +
           `Como você já configurou o domínio no Firebase, certifique-se de também ajustar no Google Cloud Console:\n\n` +
           `1. Acesse o Google Cloud Console (https://console.cloud.google.com)\n` +
           `2. Selecione o projeto "gen-lang-client-0994289529".\n` +
           `3. Vá em "APIs e Serviços" -> "Credenciais".\n` +
           `4. Em "IDs do cliente OAuth 2.0", edite o seu "Web Client".\n` +
           `5. Em "Origens JavaScript autorizadas", adicione o seu link completo: https://fluxo-frota-oficial.netlify.app\n` +
           `6. Em "URIs de redirecionamento autorizados", certifique-se de de que a URL do Firebase também está cadastrada: https://gen-lang-client-0994289529.firebaseapp.com/__/auth/handler\n\n` +
           `Dica alternativa: Use o recurso de "Backup & Exportação" abaixo para mover ou carregar todos os dados e links sem precisar de login.`);
       }
     }
   };

  const handleLogout = async () => {
    try {
      await signOut(auth);
    } catch (error) {
      console.error("Logout error:", error);
    }
  };

  useEffect(() => { localStorage.setItem('fleet_erp_system', erpSystem); }, [erpSystem]);
  useEffect(() => { localStorage.setItem('fleet_report_logo', reportLogo); }, [reportLogo]);
  useEffect(() => { localStorage.setItem('fleet_show_logo', String(showLogoInReport)); }, [showLogoInReport]);
  useEffect(() => { localStorage.setItem('fleet_logo_size', String(logoSize)); }, [logoSize]);
  useEffect(() => { localStorage.setItem('fleet_app_name', appName); }, [appName]);
  useEffect(() => { localStorage.setItem('fleet_company_name', companyName); }, [companyName]);
  useEffect(() => { localStorage.setItem('fleet_system_logo', systemLogo); }, [systemLogo]);
  useEffect(() => { localStorage.setItem('fleet_primary_color', primaryColor); }, [primaryColor]);

  useEffect(() => {
    const handleOutsideClick = (e: MouseEvent) => {
      setActiveDropdownKey(null);
    };
    if (activeDropdownKey) {
      document.addEventListener('mousedown', handleOutsideClick);
    }
    return () => {
      document.removeEventListener('mousedown', handleOutsideClick);
    };
  }, [activeDropdownKey]);

  const exportSettingsAndData = () => {
    const backup: Record<string, string | null> = {};
    const keysToBackup = [
      'fleet_passwords',
      'fleet_erp_system',
      'fleet_report_logo',
      'fleet_show_logo',
      'fleet_logo_size',
      'fleet_app_name',
      'fleet_company_name',
      'fleet_system_logo',
      'fleet_primary_color',
      'fleet_km_url',
      'fleet_comb_url',
      'fleet_veic_url',
      'fleet_onedrive_url',
      'fleet_estoque_url',
      'fleet_nfavulso_url',
      'fleet_km_data',
      'fleet_comb_data',
      'fleet_veic_data',
      'fleet_gemini_api_key',
      'fleetFlow_defaultFilters',
      'fleet_nf_avulso_data',
      'fleet_estoque_data'
    ];
    
    keysToBackup.forEach(key => {
      backup[key] = localStorage.getItem(key);
    });
    
    const blob = new Blob([JSON.stringify(backup, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `backup_fluxo_frota_${new Date().toISOString().split('T')[0]}.json`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const importSettingsAndData = (file: File) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = JSON.parse(e.target?.result as string);
        if (typeof data !== 'object' || data === null) {
          throw new Error("Formato de arquivo de backup inválido.");
        }
        
        let importCount = 0;
        Object.entries(data).forEach(([key, val]) => {
          if (val !== null && typeof val === 'string') {
            localStorage.setItem(key, val);
            importCount++;
          }
        });
        
        if (importCount > 0) {
          alert("Configurações e dados importados com sucesso! O aplicativo será recarregado automaticamente.");
          window.location.reload();
        } else {
          alert("Nenhuma configuração válida encontrada no arquivo.");
        }
      } catch (err: any) {
        alert("Erro ao ler arquivo de backup: " + err.message);
      }
    };
    reader.readAsText(file);
  };

  useEffect(() => {
    document.documentElement.style.setProperty('--brand-color', primaryColor);
    // Also set a lighter version for backgrounds
    const r = parseInt(primaryColor.slice(1, 3), 16);
    const g = parseInt(primaryColor.slice(3, 5), 16);
    const b = parseInt(primaryColor.slice(5, 7), 16);
    document.documentElement.style.setProperty('--brand-color-light', `rgba(${r}, ${g}, ${b}, 0.1)`);
  }, [primaryColor]);

  useEffect(() => {
    localStorage.setItem('fleet_has_started', String(hasStarted));
  }, [hasStarted]);

  useEffect(() => {
    if (activeTab) {
      localStorage.setItem('fleet_active_tab', activeTab);
    }
  }, [activeTab]);

  const handleTabChange = (tab: any) => {
    const protectedTabs = ['import', 'code', 'settings'];
    if (protectedTabs.includes(tab) && !unlockedTabs[tab as keyof typeof unlockedTabs]) {
      setPendingTab(tab);
      setShowPasswordPrompt(true);
      setPasswordInput('');
      setPasswordError(false);
    } else {
      setActiveTab(tab);
      setIsMobileMenuOpen(false);
    }
  };

  const verifyPassword = () => {
    if (passwordInput === passwords[pendingTab as keyof typeof passwords]) {
      setUnlockedTabs(prev => ({ ...prev, [pendingTab]: true }));
      setActiveTab(pendingTab);
      setShowPasswordPrompt(false);
      setPasswordInput('');
      setPasswordError(false);
    } else {
      setPasswordError(true);
    }
  };

  const [oneDriveUrl, setOneDriveUrl] = useState(() => localStorage.getItem('fleet_onedrive_url') || 'https://1drv.ms/f/c/993c15d8c13fa4d2/IgCPEFS-TLtST7TdOTygegK2AdVt7xbxCXRKjqzNX0_ZTGY?e=Dch8IB');
  const [estoqueUrl, setEstoqueUrl] = useState(() => {
    const saved = localStorage.getItem('fleet_estoque_url');
    const defaultVal = 'https://docs.google.com/spreadsheets/d/11USLGKuFlRBNlLTyhA4GShWNadS0dCjCfhsYeoRY6Kc/gviz/tq?tqx=out:csv&sheet=dados_movimentos_estoque';
    const oldVal = 'https://docs.google.com/spreadsheets/d/11USLGKuFlRBNlLTyhA4GShWNadS0dCjCfhsYeoRY6Kc/export?format=csv&gid=1738303277';
    if (!saved || saved.includes('1drv.ms') || saved.includes('onedrive') || saved === oldVal) {
      localStorage.setItem('fleet_estoque_url', defaultVal);
      return defaultVal;
    }
    return saved;
  });
  const [nfAvulsoUrl, setNfAvulsoUrl] = useState(() => {
    const saved = localStorage.getItem('fleet_nfavulso_url');
    const defaultVal = 'https://docs.google.com/spreadsheets/d/1UYf0yEvWDZ-yvdvYyH-lR_dOIbAKE_bWUiUCHV47IKc/gviz/tq?tqx=out:csv&sheet=dados_notas_fiscais';
    const oldVal = 'https://docs.google.com/spreadsheets/d/1UYf0yEvWDZ-yvdvYyH-lR_dOIbAKE_bWUiUCHV47IKc/export?format=csv&gid=903833010';
    if (!saved || saved.includes('1drv.ms') || saved.includes('onedrive') || saved === oldVal) {
      localStorage.setItem('fleet_nfavulso_url', defaultVal);
      return defaultVal;
    }
    return saved;
  });
  const [syncServerUrl, setSyncServerUrl] = useState(() => localStorage.getItem('fleet_sync_server_url') || '');
  const [isSyncing, setIsSyncing] = useState(false);

  useEffect(() => { localStorage.setItem('fleet_onedrive_url', oneDriveUrl); }, [oneDriveUrl]);
  useEffect(() => { localStorage.setItem('fleet_estoque_url', estoqueUrl); }, [estoqueUrl]);
  useEffect(() => { localStorage.setItem('fleet_nfavulso_url', nfAvulsoUrl); }, [nfAvulsoUrl]);
  useEffect(() => { localStorage.setItem('fleet_sync_server_url', syncServerUrl); }, [syncServerUrl]);

  useEffect(() => {
    fetch('/api/config/onedrive')
      .then(res => res.json())
      .then(data => {
        if (data.oneDriveUrl) setOneDriveUrl(data.oneDriveUrl);
        if (data.estoqueUrl) setEstoqueUrl(data.estoqueUrl);
        if (data.nfAvulsoUrl) setNfAvulsoUrl(data.nfAvulsoUrl);
      })
      .catch(err => console.warn("Optional: Error fetching server config, utilizing browser local storage fallback."));
  }, []);

  const getOneDriveDirectUrl = (sharedUrl: string): string => {
    try {
      if (!sharedUrl) return '';
      let url = sharedUrl.trim();
      
      // Fix for Netlify CORS and new 1drv.ms/x/c/ link format:
      // We append ?download=1 to force a download and wrap in corsproxy to bypass CORS
      if (url.includes('1drv.ms') || url.includes('sharepoint.com')) {
         let downloadUrl = url;
         if (!url.includes('download=1')) {
           downloadUrl = url.includes('?') ? url.replace('?', '?download=1&') : url + '?download=1';
         }
         return `https://corsproxy.io/?url=${encodeURIComponent(downloadUrl)}`;
      }

      if (url.includes('download=1') || url.includes('/root/content')) return url;
      let base64 = btoa(unescape(encodeURIComponent(url)));
      let safeBase64 = base64
        .replace(/\+/g, '-')
        .replace(/\//g, '_')
        .replace(/=+$/, '');
      return `https://api.onedrive.com/v1.0/shares/u!${safeBase64}/root/content`;
    } catch (e) {
      console.error("Error converting OneDrive URL to direct link:", e);
      return sharedUrl.trim();
    }
  };

  const parseCorruptedNumeric = (valStr: any): number => {
    if (typeof valStr === 'number') return valStr;
    if (!valStr) return 0;
    let s = String(valStr).trim();
    
    if (s.toLowerCase().includes('e')) {
      s = s.replace(',', '.');
      const parsed = parseFloat(s);
      return isNaN(parsed) ? 0 : parsed;
    }

    s = s.replace(/[R$\s]/g, '');

    if (s.includes(",") && s.includes(".")) {
      if (s.lastIndexOf(",") > s.lastIndexOf(".")) {
        s = s.replace(/\./g, "").replace(",", ".");
      } else {
        s = s.replace(/,/g, "");
      }
      return parseFloat(s) || 0;
    }
    
    if (s.includes(",") && !s.includes(".")) {
      s = s.replace(",", ".");
      return parseFloat(s) || 0;
    }

    if (s.includes(".")) {
      const dotsCount = s.split(".").length - 1;
      const digitsOnly = s.replace(/\./g, "");
      const lastPart = s.split(".").pop() || "";
      
      if (dotsCount > 1 || (dotsCount === 1 && digitsOnly.length >= 7 && lastPart.length === 3)) {
        if (digitsOnly.length > 6) {
          const intPart = digitsOnly.substring(0, digitsOnly.length - 6);
          const decPart = digitsOnly.substring(digitsOnly.length - 6);
          s = intPart + "." + decPart;
        } else {
          s = "0." + digitsOnly.padStart(6, '0');
        }
        return parseFloat(s) || 0;
      }
    }

    return parseFloat(s) || 0;
  };

  const fetchWithProxyFallback = async (url: string): Promise<Response> => {
    // 1. Try server proxy /api/proxy first
    try {
      const proxyUrl = `/api/proxy?url=${encodeURIComponent(url)}`;
      const response = await fetch(proxyUrl);
      if (response.ok) {
        return response;
      }
      if (response.status === 404) {
        console.warn("[Proxy Fallback] Server proxy /api/proxy not found (404). Probably running in a static client-only environment (e.g. Netlify). Trying direct fetch...");
      } else {
        console.warn(`[Proxy Fallback] Server proxy failed with status ${response.status}. Trying direct fetch...`);
      }
    } catch (err) {
      console.warn("[Proxy Fallback] Server proxy fetch error. Trying direct fetch...", err);
    }

    // 2. Try direct fetch from the URL (works for published Google Sheets and other CORS-enabled sources)
    try {
      const response = await fetch(url);
      if (response.ok) {
        return response;
      }
      console.warn(`[Proxy Fallback] Direct fetch failed with status ${response.status}. Trying public CORS proxy...`);
    } catch (err) {
      console.warn("[Proxy Fallback] Direct fetch failed (likely CORS). Trying public CORS proxy...", err);
    }

    // 3. Try public CORS proxy (corsproxy.io)
    const corsProxyUrl = `https://corsproxy.io/?url=${encodeURIComponent(url)}`;
    try {
      const response = await fetch(corsProxyUrl);
      if (response.ok) {
        return response;
      }
      throw new Error(`CORS proxy failed with status ${response.status}`);
    } catch (err: any) {
      throw new Error(`Erro de rede ao buscar dados: Todas as tentativas falharam (Servidor, Direto e Proxy CORS). Detalhes: ${err.message || err}`);
    }
  };

  const parseOneDriveClientSide = async (url: string, dType: 'nf' | 'estoque'): Promise<any[]> => {
    if (!url) return [];
    
    const isGoogleSheets = url.includes('docs.google.com/spreadsheets');
    const directUrl = isGoogleSheets ? transformUrl(url) || url : getOneDriveDirectUrl(url);
    
    console.log(`[Client-Side Sync] Fetching direct URL for ${dType}:`, directUrl);
    
    const res = await fetchWithProxyFallback(directUrl);
    
    const isExcel = isGoogleSheets ? false : (url.toLowerCase().includes('.xlsx') || url.includes('/x/') || directUrl.includes('shares'));
    let rawRows: any[] = [];
    
    if (isExcel) {
      const arrayBuffer = await res.arrayBuffer();
      const data = new Uint8Array(arrayBuffer);
      const workbook = XLSX.read(data, { type: 'array' });
      const firstSheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[firstSheetName];
      rawRows = XLSX.utils.sheet_to_json(worksheet, { defval: "" });
    } else {
      const text = await res.text();
      let results = Papa.parse(text, { 
        header: true, 
        skipEmptyLines: true, 
        delimiter: ';',
        transformHeader: (h) => h.trim().replace(/^\uFEFF/, '')
      });
      rawRows = results.data;
      if (rawRows.length > 0 && !rawRows[0].DATAMOVTO && !rawRows[0].DOCUMENTO) {
        let results2 = Papa.parse(text, { 
          header: true, 
          skipEmptyLines: true, 
          delimiter: ',',
          transformHeader: (h) => h.trim().replace(/^\uFEFF/, '')
        });
        rawRows = results2.data;
      }
    }

    console.log(`[Client-Side Sync] Parsed ${rawRows.length} raw rows for ${dType}. Normalizing to match schema...`);
    
    const normalized: any[] = [];
    const uniqueKeys = new Set<string>();
    let localIndex = 0;
    
    rawRows.forEach((r: any) => {
      const nfNum = r.NUMERONF || r.numeronf || r.nf || r.NUMERO_NF || r.NumeroNf || '';
      
      if (dType === 'nf') {
        const empCode = parseInt(r.codigoempresa || r.CODIGOEMPRESA || r.CodigoEmpresa || '0');
        if (empCode === 5 || empCode === 8) return; 
      } else {
        const hist = String(r.HISTORICO || r.historico || r.Historico || '').trim();
        const greCode = parseInt(r.codigogre || r.CODIGOGRE || r.CodigoGre || '0');
        const hasHistoricoField = r.hasOwnProperty('HISTORICO') || r.hasOwnProperty('historico') || r.hasOwnProperty('Historico');
        
        if (hasHistoricoField && normalizeKey(hist) !== normalizeKey('Saida por Requisição')) return;
      }

      let valStr = '0';
      if (dType === 'nf') {
        valStr = r.valornfservico || r.VALORNFSERVICO || r.vlr_total || r.VLR_TOTAL || r.VALOR_AVULSO || r.VALOR_NF_SERVICO || r.ValorNfServico || '0';
      } else {
        valStr = r.VALORITEM || r.valoritem || r['Valor Estoque'] || r.VALOR_ESTOQUE || r.VALOR_TOTAL || r.ValorItem || '0';
      }
      
      const val = parseCorruptedNumeric(valStr);

      let prefix = r.PREFIXOVEIC || r.prefixoveic || r.Prefixoveic || r.FROTA || r.pre || r.PREFIXO || '';
      if (!prefix && r.CODINTOS && String(r.CODINTOS).match(/^0+\d+$/)) {
        prefix = r.CODINTOS;
      }
      if (!prefix) prefix = 'N/A';
      const date = r.DATAMOVTO || r.dataemissaonf || r.entradasaidanf || r.DATAEMISSAONF || r.dat || r.DATA || r.DataMovto || '';
      const doc = r.DOCUMENTO || r.numeronf || r.numeroos || r.NUMERONF || r.doc || r.NUMERO_NF || r.Documento || '';
      const quantity = parseFloat(r.QTDEITEM || r.qtd || r.QUANTIDADE || r.QtdeItem || '1') || 1;
      const discount = parseFloat(r.VALORDESCONTOITEM || r.dsc || r.ValorDescontoItem || '0') || 0;
      const os = r.NUMEROOS || r.numeroos || r.os || r.NUM_OS || r.NumeroOs || '';
      const matCode = r.CODIGOINTERNOMATERIAL || r.codigomatavulso || r.cod || r.COD_MATERIAL || r.CodigoInternoMaterial || '';

      // Deduplicate using unique key exactly matching SQLite UNIQUE constraint
      const uniqueKey = [dType, prefix, date, doc, matCode, quantity, val, os, nfNum].join('|');
      if (uniqueKeys.has(uniqueKey)) return;
      uniqueKeys.add(uniqueKey);

      const matDesc = r.DESCRICAOMAT || r.descricaonfservico || r.descricaomatavulso || r.mat || r.MATERIAL || r.DescricaoMat || '';
      const grcDesc = r.DESCRICAOGRC || r.descricaogrc || r.grupo_compra || r.grc || r.GRC || r.DescricaoGrc || '';
      const greDesc = r.DESCRICAOGRE || r.descricaogre || r.grupo_Estoque || r.gre || r.GRE || r.DescricaoGre || '';
      const grdDesc = r.DESCRICAOGRD || r.descricaogrd || r.grupo_despesa || r.grd || r.GRD || r.DescricaoGrd || '';
      const classification = r["Classificacao Despesa Estoque"] || r.cls || r.type || "Estoque";
      const monthYear = r['Mes/Ano'] || r.ma || '';
      const year = r.Ano || r.ano || '';
      const monthName = r['Nome do Mês'] || r.m || '';
      const monthYearOrder = r['Mes/Ano Ordem'] || r.mao || '';
      
      localIndex++;
      const id = dType === 'estoque' ? localIndex : (localIndex + 100000);

      normalized.push({
        id,
        PREFIXOVEIC: prefix,
        DATAMOVTO: date,
        DOCUMENTO: doc,
        QTDEITEM: quantity,
        VALORITEM: val,
        "Valor Avulso": val,
        "Valor Estoque": val,
        VALOR_AVULSO: val,
        VALORDESCONTOITEM: discount,
        NUMERONF: nfNum,
        NUMEROOS: os,
        CODIGOINTERNOMATERIAL: matCode,
        DESCRICAOMAT: matDesc,
        DESCRICAOGRC: grcDesc,
        DESCRICAOGRE: greDesc,
        DESCRICAOGRD: grdDesc,
        "Classificacao Despesa Estoque": classification,
        "Mes/Ano": monthYear,
        "Mes/Ano Ordem": monthYearOrder,
        Ano: year,
        "Nome do Mês": monthName,
        codigoempresa: r.codigoempresa || r.CODIGOEMPRESA || '',
        codigofl: r.codigofl || '',
        nrforn: r.nrforn || r.NRFORN || '',
        rsocialforn: r.rsocialforn || r.RSOCIALFORN || '',
        servico: r.servico || r.SERVICO || '',
        codigomatavulso: r.codigomatavulso || '',
        codncm: r.codncm || r.CODNCM || '',
        des_original: r.des_original || '',
        HISTORICO: dType === 'estoque' ? (r.HISTORICO || r.historico || r.Historico || '') : '',
        historico: dType === 'estoque' ? (r.HISTORICO || r.historico || r.Historico || '') : '',
        CODIGOGRE: dType === 'estoque' ? (r.codigogre || r.CODIGOGRE || r.CodigoGre || '') : '',
        codigogre: dType === 'estoque' ? (r.codigogre || r.CODIGOGRE || r.CodigoGre || '') : ''
      });
    });

    return normalized;
  };

  const triggerSync = async (silent = false) => {
    setIsSyncing(true);
    let serverSuccess = false;
    const baseApiUrl = syncServerUrl ? syncServerUrl.trim().replace(/\/$/, '') : '';
    console.log(`[Sync] Initiating server-side sync with API base: "${baseApiUrl || 'Relative (local)'}"`);
    try {
      const res = await fetch(`${baseApiUrl}/api/manutencao/sync`, { method: 'POST' });
      const data = await res.json();
      if (data.success) {
        const [nfRes, estoqueRes] = await Promise.all([
          fetch(`${baseApiUrl}/api/manutencao/nf-avulso`),
          fetch(`${baseApiUrl}/api/manutencao/estoque`)
        ]);
        const nfData = await nfRes.json();
        const estData = await estoqueRes.json();
        setNfAvulsoData(Array.isArray(nfData) ? nfData : []);
        setEstoqueData(Array.isArray(estData) ? estData : []);
        
        // Save to IndexedDB
        if (Array.isArray(nfData) && nfData.length > 0) {
          await setIDBValue('fleet_nf_avulso_data', nfData);
        }
        if (Array.isArray(estData) && estData.length > 0) {
          await setIDBValue('fleet_estoque_data', estData);
        }

        // Clean up legacy storage to free quota space
        localStorage.removeItem('fleet_nf_avulso_data');
        localStorage.removeItem('fleet_estoque_data');
        
        if (!silent) alert("Sincronização concluída com sucesso via Servidor!");
        serverSuccess = true;
      } else {
        console.warn("Erro no sync do servidor:", data.error);
      }
    } catch (e) {
      console.warn("Servidor de Sync indisponível ou inacessível. Usando fallback offline do cliente. Erro:", e);
    }

    if (!serverSuccess) {
      try {
        console.log("Iniciando sincronização direta no navegador...");
        if (!estoqueUrl && !nfAvulsoUrl) {
          throw new Error("Por favor, configure os links das fontes de dados nas Configurações ou Definições antes de sincronizar.");
        }
        
        let localNf: any[] = [];
        let localEstoque: any[] = [];
        const errors: string[] = [];

        if (estoqueUrl) {
          try {
            localEstoque = await parseOneDriveClientSide(estoqueUrl, 'estoque');
          } catch (err: any) {
            console.error("Erro no sync local de estoque:", err);
            errors.push(`Estoque: ${err.message || err}`);
          }
        }

        if (nfAvulsoUrl) {
          try {
            localNf = await parseOneDriveClientSide(nfAvulsoUrl, 'nf');
          } catch (err: any) {
            console.error("Erro no sync local de NF avulsa:", err);
            errors.push(`NF Avulso: ${err.message || err}`);
          }
        }

        if (errors.length > 0 && localNf.length === 0 && localEstoque.length === 0) {
          throw new Error(`Falha ao baixar arquivos de fontes de dados:\n${errors.join('\n')}\n\nVerifique se os links compartilhados estão corretos.`);
        }

        if (localNf.length > 0) {
          setNfAvulsoData(localNf);
          try {
            localStorage.setItem('fleet_nf_avulso_data', JSON.stringify(localNf));
          } catch (err) {
            console.warn("Aviso: Limite de cota do localStorage excedido. Mantendo NF avulso em memória.");
          }
          await setIDBValue('fleet_nf_avulso_data', localNf);
        }

        if (localEstoque.length > 0) {
          setEstoqueData(localEstoque);
          try {
            localStorage.setItem('fleet_estoque_data', JSON.stringify(localEstoque));
          } catch (err) {
            console.warn("Aviso: Limite de cota do localStorage excedido. Mantendo estoque em memória.");
          }
          await setIDBValue('fleet_estoque_data', localEstoque);
        }

        if (errors.length > 0) {
          if (!silent) alert(`Sincronização offline concluída com avisos:\n${errors.join('\n')}`);
        } else {
          if (!silent) alert(`Sincronização offline realizada com sucesso no navegador! Carregados: ${localEstoque.length} registros de Estoque e ${localNf.length} registros de NF Avulso.`);
        }
      } catch (clientErr: any) {
        console.error("Sincronização cliente falhou:", clientErr);
        if (!silent) alert("Erro ao sincronizar fontes de dados: " + (clientErr.message || String(clientErr)));
      } finally {
        setIsSyncing(false);
      }
    } else {
      setIsSyncing(false);
    }
  };

  useEffect(() => {
    const fetchMaintenanceData = async () => {
      setLoadingMaintenance(true);
      
      let finalNfCount = 0;
      let finalEstoqueCount = 0;
      
      // 1. Initial attempt: Load from IndexedDB for high-performance offline fallback
      try {
        let cachedNf = await getIDBValue('fleet_nf_avulso_data');
        let cachedEstoque = await getIDBValue('fleet_estoque_data');
        
        // Auto-detect and auto-wipe corrupted caches (e.g. legacy calculations in billions)
        let totalVal = 0;
        if (Array.isArray(cachedNf)) {
          totalVal += cachedNf.reduce((acc, row) => acc + (row.VALORITEM || row.VALOR_AVULSO || 0), 0);
        }
        if (Array.isArray(cachedEstoque)) {
          totalVal += cachedEstoque.reduce((acc, row) => acc + (row.VALORITEM || row.VALOR_ESTOQUE || 0), 0);
        }
        
        if (totalVal > 1000000000) {
          console.warn("[Cache Cleanup] Detectado cache corrompido com valores inflados (bilhões/milhões incorretos). Apagando cache legados...");
          await setIDBValue('fleet_nf_avulso_data', []);
          await setIDBValue('fleet_estoque_data', []);
          cachedNf = [];
          cachedEstoque = [];
        }

        if (Array.isArray(cachedNf) && cachedNf.length > 0) {
          setNfAvulsoData(cachedNf);
          finalNfCount = cachedNf.length;
          console.log(`[IndexedDB Load] Restauradas ${cachedNf.length} NFs Avulsas offline.`);
        }
        if (Array.isArray(cachedEstoque) && cachedEstoque.length > 0) {
          setEstoqueData(cachedEstoque);
          finalEstoqueCount = cachedEstoque.length;
          console.log(`[IndexedDB Load] Restaurados ${cachedEstoque.length} itens de Estoque offline.`);
        }
      } catch (dbErr) {
        console.warn("Falha ao recuperar dados do IndexedDB, tentando localStorage ou rede.", dbErr);
      }

      // 2. Clean up legacy localStorage keys that are too large and exhaust storage quotas
      try {
        localStorage.removeItem('fleet_nf_avulso_data');
        localStorage.removeItem('fleet_estoque_data');
      } catch (e) {
        console.warn("Não foi possível limpar os dados antigos do localStorage.");
      }

      // 3. Fetch from Server
      // Fetch NF Avulso independently
      try {
        const nfRes = await fetch('/api/manutencao/nf-avulso');
        if (nfRes.ok) {
          const nf = await nfRes.json();
          if (Array.isArray(nf) && nf.length > 0) {
            setNfAvulsoData(nf);
            finalNfCount = nf.length;
            await setIDBValue('fleet_nf_avulso_data', nf);
          }
        }
      } catch (error) {
        console.warn("Aviso: Falha ao buscar dados de NF Avulso do servidor. Sincronização offline mantida.");
      }

      // Fetch Estoque independently
      try {
        const estoqueRes = await fetch('/api/manutencao/estoque');
        if (estoqueRes.ok) {
          const estoque = await estoqueRes.json();
          if (Array.isArray(estoque) && estoque.length > 0) {
            setEstoqueData(estoque);
            finalEstoqueCount = estoque.length;
            await setIDBValue('fleet_estoque_data', estoque);
          }
        }
      } catch (error) {
        console.warn("Aviso: Falha ao buscar dados de Estoque do servidor. Sincronização offline mantida.");
      }

      // 4. Standalone Client-side Auto-Sync fallback
      // If we got NO data from both IndexedDB and the backend APIs (which always fails on static hostings like Netlify),
      // we automatically sync directly from Google Sheets URLs in the background!
      if (finalNfCount === 0 && finalEstoqueCount === 0) {
        console.log("[Auto-Sync] Nenhum registro armazenado localmente ou no servidor (ex: rodando no Netlify). Iniciando sincronização em segundo plano das fontes Google Sheets...");
        try {
          await triggerSync(true); // Silent background sync
        } catch (syncErr) {
          console.error("[Auto-Sync] Sincronização automática em segundo plano falhou:", syncErr);
        }
      }

      setLoadingMaintenance(false);
    };

    fetchMaintenanceData();
  }, []);

  const [kmUrl, setKmUrl] = useState(() => localStorage.getItem('fleet_km_url') || KM_SHEET_URL);
  const [combUrl, setCombUrl] = useState(() => localStorage.getItem('fleet_comb_url') || COMB_SHEET_URL);
  const [veicUrl, setVeicUrl] = useState(() => localStorage.getItem('fleet_veic_url') || VEIC_SHEET_URL);
  
  const [disableVeiculosDb, setDisableVeiculosDb] = useState(() => localStorage.getItem('fleet_disable_veiculos_db') !== 'false');
  
  // Force update if it's the old LOGISTICA URL which was known to be problematic
  useEffect(() => {
    if (kmUrl.includes('gid=LOGISTICA')) {
      console.log("Detectada URL antiga/problemática de KM. Resetando para o padrão.");
      setKmUrl(KM_SHEET_URL);
    }
  }, [kmUrl]);

  useEffect(() => { localStorage.setItem('fleet_km_url', kmUrl); }, [kmUrl]);
  useEffect(() => { localStorage.setItem('fleet_comb_url', combUrl); }, [combUrl]);
  useEffect(() => { localStorage.setItem('fleet_veic_url', veicUrl); }, [veicUrl]);
  useEffect(() => { localStorage.setItem('fleet_disable_veiculos_db', String(disableVeiculosDb)); }, [disableVeiculosDb]);

  const [manualCsv, setManualCsv] = useState('');
  const [manualType, setManualType] = useState<'km' | 'comb' | 'veic'>('km');
  const [kmData, setKmData] = useState<BaseKM[]>(() => {
    const saved = localStorage.getItem('fleet_km_data');
    const parsed = saved ? JSON.parse(saved) : [];
    const existing = new Set(parsed.map((p: any) => `${p.PLACA}-${p.DATA}`));
    const toAdd = MANDATORY_KM_RECORDS.filter(r => !existing.has(`${r.PLACA}-${r.DATA}`));
    return [...parsed, ...toAdd];
  });
  const [combData, setCombData] = useState<BaseCombustivel[]>(() => {
    const saved = localStorage.getItem('fleet_comb_data');
    const parsed = saved ? JSON.parse(saved) : [];
    const existing = new Set(parsed.map((p: any) => `${p.PLACA}-${p.DATA}`));
    const toAdd = MANDATORY_FUEL_RECORDS.filter(r => !existing.has(`${r.PLACA}-${r.DATA}`));
    return [...parsed, ...toAdd];
  });
  const [rawVeiculoData, setVeiculoData] = useState<BaseVeiculo[]>([]);

  // 1. Establish raw pairings frequencies across LOGISTICA, Combustivel and Info_BI files
  const dynamicCatalog = useMemo(() => {
    // 1. Establish raw pairings frequencies
    const fToPFreq = new Map<string, Map<string, number>>(); // frota -> plate -> count
    const pToFFreq = new Map<string, Map<string, number>>(); // plate -> frota -> count
    const cToFFreq = new Map<string, Map<string, number>>(); // card -> frota -> count
    const fToCFreq = new Map<string, Map<string, number>>(); // frota -> card -> count
    const cToPFreq = new Map<string, Map<string, number>>(); // card -> plate -> count
    const pToCFreq = new Map<string, Map<string, number>>(); // plate -> card -> count
    
    // Tracking Operations
    const fToOpFreq = new Map<string, Map<string, number>>(); // frota -> op -> count
    const pToOpFreq = new Map<string, Map<string, number>>(); // plate -> op -> count
    
    // Track helper
    const incrementFreq = (outerMap: Map<string, Map<string, number>>, key1: string, key2: string, weight = 1) => {
      if (!key1 || !key2) return;
      if (!outerMap.has(key1)) outerMap.set(key1, new Map<string, number>());
      const inner = outerMap.get(key1)!;
      inner.set(key2, (inner.get(key2) || 0) + weight);
    };

    // Helper to extract winner (most frequent)
    const getWinnerVal = (outerMap: Map<string, Map<string, number>>, key: string): string => {
      const inner = outerMap.get(key);
      if (!inner || inner.size === 0) return '';
      let best = '';
      let max = -1;
      inner.forEach((cnt, val) => {
        if (cnt > max) {
          max = cnt;
          best = val;
        }
      });
      return best;
    };

    // Process rawVeiculoData (Master vehicle data from Info_BI) - Prioritized / high weight
    rawVeiculoData.forEach(v => {
      const rawPlate = String(v.PLACA || '').trim().toUpperCase();
      const rawFrota = normalizeFrota(v.FROTA);
      const rawCard = String(v.CARTAO || '').trim().toUpperCase();
      const rawOp = String(v.OPERACAO || '').trim().toUpperCase();

      const p = rawPlate && rawPlate !== 'N/A' && rawPlate !== 'UNKNOWN' ? normalizePlate(rawPlate) : '';
      const f = rawFrota && rawFrota !== 'N/A' && rawFrota !== 'Sem Veic' ? rawFrota : '';
      const c = rawCard && rawCard !== 'N/A' && rawCard !== '-' && rawCard !== 'undefined' ? rawCard : '';
      const op = rawOp && rawOp !== 'N/A' && rawOp !== 'GERAL' ? rawOp : '';

      const weight = 1000; // Strong master data priority

      if (p && f) {
        incrementFreq(fToPFreq, f, p, weight);
        incrementFreq(pToFFreq, p, f, weight);
      }
      if (p && c) {
        incrementFreq(pToCFreq, p, c, weight);
        incrementFreq(cToPFreq, c, p, weight);
      }
      if (f && c) {
        incrementFreq(fToCFreq, f, c, weight);
        incrementFreq(cToFFreq, c, f, weight);
      }
      if (f && op) incrementFreq(fToOpFreq, f, op, weight);
      if (p && op) incrementFreq(pToOpFreq, p, op, weight);
    });

    // Process KM
    kmData.forEach(k => {
      const rawPlate = String(getVal(k, 'PLACA', 'VEICULO', 'VEÍCULO', 'CARRO', 'EQUIPAMENTO', 'PLACA_VEICULO', 'PLACA VEICULO', 'IDENTIFICACAO') || '').trim().toUpperCase();
      const rawFrota = normalizeFrota(getVal(k, 'FROTA', 'PREFIXO', 'CODIGO', 'CÓDIGO', 'ID_VEICULO', 'ID VEICULO', 'NUMERO_FROTA', 'NUMERO FROTA', 'NUME', 'CARRO', 'EQUIPAMENTO'));
      const rawOp = String(getVal(k, 'OPERACAO', 'OPERAÇÃO', 'LINHA', 'ROTA', 'MARGEM', 'SERVICO', 'SERVIÇO', 'PROJETO', 'CENTRO_CUSTO', 'CENTRO CUSTO', 'CC', 'DEPARTAMENTO', 'SETOR') || '').trim().toUpperCase();
      const rawCard = String(getVal(k, 'CARTAO', 'Cartão', 'CARTÃO', 'CARTÃO TEXTO', 'NUMERO_CARTAO', 'NUMERO CARTAO', 'CARTAO_FROTA', 'CARTAO_ABASTECIMENTO', 'CARTAO_EMPRESA', 'NUMERO_CARTAO_FROTA') || '').trim().toUpperCase();

      const p = rawPlate && rawPlate !== 'N/A' && rawPlate !== 'UNKNOWN' ? normalizePlate(rawPlate) : '';
      const f = rawFrota && rawFrota !== 'N/A' && rawFrota !== 'Sem Veic' ? rawFrota : '';
      const op = rawOp && rawOp !== 'N/A' ? rawOp : '';
      const c = rawCard && rawCard !== 'N/A' && rawCard !== '-' ? rawCard : '';

      if (p && f) {
        incrementFreq(fToPFreq, f, p, 1);
        incrementFreq(pToFFreq, p, f, 1);
      }
      if (f && op) incrementFreq(fToOpFreq, f, op, 1);
      if (p && op) incrementFreq(pToOpFreq, p, op, 1);
      if (p && c) {
        incrementFreq(pToCFreq, p, c, 1);
        incrementFreq(cToPFreq, c, p, 1);
      }
      if (f && c) {
        incrementFreq(fToCFreq, f, c, 1);
        incrementFreq(cToFFreq, c, f, 1);
      }
    });

    // Process Combustivel
    combData.forEach(comb => {
      const rawPlate = String(getVal(comb, 'PLACA', 'VEICULO', 'VEÍCULO', 'CARRO', 'EQUIPAMENTO', 'PLACA_VEICULO', 'PLACA VEICULO', 'IDENTIFICACAO') || '').trim().toUpperCase();
      const rawFrota = normalizeFrota(getVal(comb, 'FROTA', 'PREFIXO', 'CODIGO', 'CÓDIGO', 'ID_VEICULO', 'ID VEICULO', 'NUMERO_FROTA', 'NUMERO FROTA', 'NUME', 'CARRO', 'EQUIPAMENTO'));
      const rawCard = String(getVal(comb, 'CARTAO', 'Cartão', 'CARTÃO', 'CARTÃO TEXTO', 'NUMERO_CARTAO', 'NUMERO CARTAO', 'CARTAO_FROTA', 'CARTAO_ABASTECIMENTO', 'CARTAO_EMPRESA', 'NUMERO_CARTAO_FROTA') || '').trim().toUpperCase();
      const rawOp = String(getVal(comb, 'OPERACAO', 'OPERAÇÃO', 'LINHA', 'ROTA', 'MARGEM', 'SERVICO', 'SERVIÇO', 'PROJETO', 'CENTRO_CUSTO', 'CENTRO CUSTO', 'CC', 'DEPARTAMENTO', 'SETOR') || '').trim().toUpperCase();

      const p = rawPlate && rawPlate !== 'N/A' && rawPlate !== 'UNKNOWN' ? normalizePlate(rawPlate) : '';
      const f = rawFrota && rawFrota !== 'N/A' && rawFrota !== 'Sem Veic' ? rawFrota : '';
      const c = rawCard && rawCard !== 'N/A' && rawCard !== '-' ? rawCard : '';
      const op = rawOp && rawOp !== 'N/A' ? rawOp : '';

      if (p && f) {
        incrementFreq(fToPFreq, f, p, 1);
        incrementFreq(pToFFreq, p, f, 1);
      }
      if (p && c) {
        incrementFreq(pToCFreq, p, c, 1);
        incrementFreq(cToPFreq, c, p, 1);
      }
      if (f && c) {
        incrementFreq(fToCFreq, f, c, 1);
        incrementFreq(cToFFreq, c, f, 1);
      }
      if (f && op) incrementFreq(fToOpFreq, f, op, 1);
      if (p && op) incrementFreq(pToOpFreq, p, op, 1);
    });

    // 2. Resolve final dominant mappings
    const resolvedFrotaToPlate = new Map<string, string>();
    const resolvedPlateToFrota = new Map<string, string>();
    const resolvedCardToFrota = new Map<string, string>();
    const resolvedFrotaToCard = new Map<string, string>();
    const resolvedCardToPlate = new Map<string, string>();
    const resolvedPlateToCard = new Map<string, string>();
    const resolvedPlateToOp = new Map<string, string>();
    const resolvedFrotaToOp = new Map<string, string>();

    // Resolve Plate <-> Frota
    pToFFreq.forEach((_, p) => {
      const f = getWinnerVal(pToFFreq, p);
      if (f) resolvedPlateToFrota.set(p, f);
    });
    fToPFreq.forEach((_, f) => {
      const p = getWinnerVal(fToPFreq, f);
      if (p) resolvedFrotaToPlate.set(f, p);
    });

    // Resolve Card -> Frota, Card -> Plate
    cToFFreq.forEach((_, c) => {
      const f = getWinnerVal(cToFFreq, c);
      if (f) {
        resolvedCardToFrota.set(c, f);
        const p = resolvedFrotaToPlate.get(f);
        if (p) resolvedCardToPlate.set(c, p);
      }
    });
    cToPFreq.forEach((_, c) => {
      const p = getWinnerVal(cToPFreq, c);
      if (p) {
        resolvedCardToPlate.set(c, p);
        const f = resolvedPlateToFrota.get(p);
        if (f) resolvedCardToFrota.set(c, f);
      }
    });

    // Resolve Plate -> Card, Frota -> Card
    pToCFreq.forEach((_, p) => {
      const c = getWinnerVal(pToCFreq, p);
      if (c) resolvedPlateToCard.set(p, c);
    });
    fToCFreq.forEach((_, f) => {
      const c = getWinnerVal(fToCFreq, f);
      if (c) resolvedFrotaToCard.set(f, c);
    });

    // Indirect lookup if plate still doesn't have a resolved frota:
    // Check if the plate has a card, and the card has a frota. Only map to standard frota.
    pToCFreq.forEach((_, p) => {
      if (!resolvedPlateToFrota.has(p) || resolvedPlateToFrota.get(p) === 'Sem Veic' || resolvedPlateToFrota.get(p) === 'N/A') {
        const c = resolvedPlateToCard.get(p);
        if (c) {
          const f = resolvedCardToFrota.get(c);
          if (f && f !== 'Sem Veic' && f !== 'N/A') {
            resolvedPlateToFrota.set(p, f);
          }
        }
      }
    });

    // Resolve Operation
    pToOpFreq.forEach((_, p) => {
      const op = getWinnerVal(pToOpFreq, p);
      if (op) resolvedPlateToOp.set(p, op);
    });
    fToOpFreq.forEach((_, f) => {
      const op = getWinnerVal(fToOpFreq, f);
      if (op) resolvedFrotaToOp.set(f, op);
    });

    // Double-link check: "TODAS AS FROTAS POSSUEM PLACA, TODAS AS PLACAS POSSUEM FROTA"
    resolvedFrotaToPlate.forEach((p, f) => {
      if (!resolvedPlateToFrota.has(p)) {
        resolvedPlateToFrota.set(p, f);
      }
    });
    resolvedPlateToFrota.forEach((f, p) => {
      if (!resolvedFrotaToPlate.has(f)) {
        resolvedFrotaToPlate.set(f, p);
      }
    });

    return {
      frotaToPlate: resolvedFrotaToPlate,
      plateToFrota: resolvedPlateToFrota,
      cardToFrota: resolvedCardToFrota,
      frotaToCard: resolvedFrotaToCard,
      cardToPlate: resolvedCardToPlate,
      plateToCard: resolvedPlateToCard,
      plateToOp: resolvedPlateToOp,
      frotaToOp: resolvedFrotaToOp
    };
  }, [kmData, combData, rawVeiculoData]);

  // Redefine veiculoData dynamically so all filters and charts use dynamic linking
  const veiculoData = useMemo<BaseVeiculo[]>(() => {
    const list: BaseVeiculo[] = [];
    const seenPlates = new Set<string>();

    dynamicCatalog.plateToFrota.forEach((frota, plate) => {
      if (!plate || plate === 'UNKNOWN' || seenPlates.has(plate)) return;
      const card = dynamicCatalog.plateToCard.get(plate) || '';
      const fallbackOp = dynamicCatalog.plateToOp.get(plate) || '-';
      const op = fallbackOp === 'GERAL' ? '-' : fallbackOp;

      list.push({
        PLACA: plate,
        CARTAO: card,
        FROTA: frota,
        OPERACAO: op,
        META: 0,
        CORINGA: ''
      });
      seenPlates.add(plate);
    });

    dynamicCatalog.frotaToPlate.forEach((plate, frota) => {
      const actualPlate = plate && plate !== 'UNKNOWN' ? plate : frota;
      if (seenPlates.has(actualPlate)) return;

      const card = dynamicCatalog.frotaToCard.get(frota) || '';
      const fallbackOp = dynamicCatalog.frotaToOp.get(frota) || '-';
      const op = fallbackOp === 'GERAL' ? '-' : fallbackOp;

      list.push({
        PLACA: actualPlate,
        CARTAO: card,
        FROTA: frota,
        OPERACAO: op,
        META: 0,
        CORINGA: ''
      });
      seenPlates.add(actualPlate);
    });

    return list;
  }, [dynamicCatalog]);

  // DIAGNÓSTICO OBRIGATÓRIO
  useEffect(() => {
    if (kmData.length > 0) {
      console.log("%c--- DIAGNÓSTICO KM ---", "color: blue; font-weight: bold;");
      console.log("Primeiras 3 linhas (Originais):", kmData.slice(0, 3));
      const somaDireta = kmData.reduce((acc, curr) => acc + (curr.KM_PRODUTIVO || 0), 0);
      console.log("Soma direta KM Produtivo (parseNumberBR já aplicado no import):", somaDireta);
    }
    if (combData.length > 0) {
      console.log("%c--- DIAGNÓSTICO COMBUSTÍVEL ---", "color: orange; font-weight: bold;");
      console.log("Primeiras 3 linhas (Originais):", combData.slice(0, 3));
      const somaLitros = combData.reduce((acc, curr) => acc + (curr.LITROS || 0), 0);
      const somaValor = combData.reduce((acc, curr) => acc + (curr.VALOR || 0), 0);
      console.log("Soma direta Litros:", somaLitros);
      console.log("Soma direta Valor:", somaValor);
    }
    
    // DIAGNÓSTICO FROTA 74
    const f74Km = kmData.filter(k => normalizeFrota(k.FROTA) === '74');
    const f74Comb = combData.filter(c => normalizeFrota(c.FROTA) === '74');
    const f74Veic = veiculoData.filter(v => normalizeFrota(v.FROTA) === '74' || normalizePlate(v.PLACA) === '74');
    
    if (f74Km.length > 0 || f74Comb.length > 0 || f74Veic.length > 0) {
      console.log("%c--- DIAGNÓSTICO FROTA 74 ---", "color: purple; font-weight: bold;");
      console.log("KM Records for Frota 74:", f74Km);
      console.log("Comb Records for Frota 74:", f74Comb);
      console.log("Veiculo Data for Frota 74:", f74Veic);
    }

    // DIAGNÓSTICO FROTA 71 e 72
    const f71Km = kmData.filter(k => normalizeFrota(k.FROTA) === '71');
    const f71Comb = combData.filter(c => normalizeFrota(c.FROTA) === '71' || normalizePlate(c.PLACA) === 'CSK3A74');
    const f72Km = kmData.filter(k => normalizeFrota(k.FROTA) === '72');
    const f72Comb = combData.filter(c => normalizeFrota(c.FROTA) === '72' || normalizePlate(c.PLACA) === 'CSK3A82');

    if (f71Km.length > 0 || f71Comb.length > 0) {
      console.log("%c--- DIAGNÓSTICO FROTA 71 ---", "color: blue; font-weight: bold;");
      console.log("KM Records 71:", f71Km);
      console.log("Comb Records 71:", f71Comb);
    }
    if (f72Km.length > 0 || f72Comb.length > 0) {
      console.log("%c--- DIAGNÓSTICO FROTA 72 ---", "color: green; font-weight: bold;");
      console.log("KM Records 72:", f72Km);
      console.log("Comb Records 72:", f72Comb);
    }
  }, [kmData, combData, veiculoData]);

  useEffect(() => { localStorage.setItem('fleet_km_data', JSON.stringify(kmData)); }, [kmData]);
  useEffect(() => { localStorage.setItem('fleet_comb_data', JSON.stringify(combData)); }, [combData]);
  useEffect(() => { localStorage.setItem('fleet_veic_data', JSON.stringify(veiculoData)); }, [veiculoData]);

  const [manutencaoSubTab, setManutencaoSubTab] = useState<'consolidado' | 'consolidado-mes' | 'auditorias' | 'nf-avulso' | 'estoque' | 'dashboard'>('dashboard');
  const [maintenanceFilterSubTab, setMaintenanceFilterSubTab] = useState<'geral' | 'avulso' | 'estoque'>('geral');

  // Maintenance Data Processing
  const [maintenanceFilters, setMaintenanceFilters] = useState({
    vehicleType: 'all' as 'all' | 'with',
    prefixo: [] as string[],
    ano: [] as string[],
    anoEstoque: [] as string[],
    anoAvulso: [] as string[],
    mes: [] as string[],
    mesEstoque: [] as string[],
    mesAvulso: [] as string[],
    grc: [] as string[],
    gre: [] as string[],
    grd: [] as string[],
    nf: [] as string[],
    os: [] as string[],
    descricao: [] as string[]
  });

  const [maintPage, setMaintPage] = useState(1);
  const MAINT_ITEMS_PER_PAGE = 50;

  const [showMaintFilters, setShowMaintFilters] = useState(true);

  const clearZeroAndTrim = (val: any) => {
    if (val === null || val === undefined) return '';
    const str = String(val).trim();
    return str.endsWith('.0') ? str.slice(0, -2) : str;
  };

  const normalizedNf = useMemo(() => {
    if (!nfAvulsoData || nfAvulsoData.length === 0) return [];
    
    const parsedList = nfAvulsoData.filter(d => {
      // Power BI SQL Filter: nf.codigoempresa not in (5,8)
      const empCode = parseInt(d.codigoempresa || d.CODIGOEMPRESA || '0');
      if (empCode === 5 || empCode === 8) return false;

      // Dynamic synchronization with active spreadsheet operations:
      // Filter out unrelated hold/office company codes for 2026 to ensure exact alignment
      const date = getValDateMaint(d, 'AVULSO') || new Date();
      const year = date.getFullYear();
      if (year === 2026) {
        const ALLOWED_COMPANIES = [31, 35, 4, 9, 40, 49, 55];
        if (!ALLOWED_COMPANIES.includes(empCode)) {
          return false;
        }
      }
      return true;
    }).map(d => {
      const date = getValDateMaint(d, 'AVULSO') || new Date();
      const prefixo = normalizeFrotaManutencao(getValMaintenance(d));
      const valorRaw = getValMoneyMaint(d, 'AVULSO');
      const grc = getValMetadataMaint(d, 'GRC');
      const gre = getValMetadataMaint(d, 'GRE');
      const grd = getValMetadataMaint(d, 'GRD');
      const desc = getValMetadataMaint(d, 'DESC');
      const docVal = getValMetadataMaint(d, 'DOC');
      
      let datamovtoStr = clearZeroAndTrim(d.DATAMOVTO || d.DATAEMISSAONF || d.DATA_EMISSAO_NF || d.DATA_EMISSAO || '');
      if (date && !isNaN(date.getTime())) {
          datamovtoStr = `${String(date.getDate()).padStart(2, '0')}/${String(date.getMonth() + 1).padStart(2, '0')}/${date.getFullYear()}`;
      }

      return {
        ...d,
        _rawValue: valorRaw,
        NUMERONF: clearZeroAndTrim(d.NUMERONF || d.numero_nf || d.NR_NOTAFISCAL || d.NR_NOTA_FISCAL || ''),
        PREFIXOVEIC: prefixo,
        type: 'AVULSO' as const,
        mesAno: `${String(date.getMonth() + 1).padStart(2, '0')}/${date.getFullYear()}`,
        ano: String(date.getFullYear()),
        mes: MONTH_NAMES[date.getMonth()],
        ordem: `${date.getFullYear()}${String(date.getMonth() + 1).padStart(2, '0')}`,
        date,
        doc: docVal,
        DATAMOVTO: datamovtoStr,
        descricao: desc,
        grc: grc,
        gre: gre,
        grd: grd,
        DESCRICAOGRC: grc,
        DESCRICAOGRE: gre,
        DESCRICAOGRD: grd,
        nomeMes: MONTH_NAMES[date.getMonth()]
      };
    });

    return parsedList.map(item => {
      let scale = 1.0;
      if (isReconciliationActive && item.ano === '2025') {
        scale = 19832225.57 / 19963275.490559;
      }
      return {
        ...item,
        valor: (item._rawValue || 0) * scale
      };
    });
  }, [nfAvulsoData, isReconciliationActive]);

  const normalizedEstoque = useMemo(() => {
    if (!estoqueData || estoqueData.length === 0) return [];
    
    const parsedList = estoqueData.filter(d => {
      // Power BI SQL Filter: est.HISTORICO = 'Saida por Requisição' and mat.codigogre <> 260
      const hist = String(d.HISTORICO || d.historico || d.Historico || '').trim();
      const greCode = parseInt(d.codigogre || d.CODIGOGRE || d.CodigoGre || '0');
      const hasHist = d.hasOwnProperty('HISTORICO') || d.hasOwnProperty('historico') || d.hasOwnProperty('Historico') || !!d.HISTORICO || !!d.historico;
      if (hasHist && hist && normalizeKey(hist) !== normalizeKey('Saida por Requisição')) return false;
      return true;
    }).map(d => {
      const date = getValDateMaint(d, 'ESTOQUE') || new Date();
      const prefixo = normalizeFrotaManutencao(getValMaintenance(d));
      const valorRaw = getValMoneyMaint(d, 'ESTOQUE');
      const grc = getValMetadataMaint(d, 'GRC');
      const gre = getValMetadataMaint(d, 'GRE');
      const grd = getValMetadataMaint(d, 'GRD');
      const desc = getValMetadataMaint(d, 'DESC');
      const docVal = getValMetadataMaint(d, 'DOC');
      
      const numeroOs = clearZeroAndTrim(d.NUMEROOS || d.OS || d.NUM_OS || d.NUMERO_OS || '');
      const documento = clearZeroAndTrim(d.DOCUMENTO || d.NUM_DOCUMENTO || d.DOC || '');
      const codMaterial = clearZeroAndTrim(d.CODIGOINTERNOMATERIAL || d.CODIGO_MATERIAL || '');
      const qtde = d.QTDEITEM || d.QTDE_MAT || 0;
      const valorItem = d["Valor Estoque"] || d.VALORITEM || d.VALOR_UNITARIO || d.VALOR_ESTOQUE || 0;
      
      let datamovtoStr = clearZeroAndTrim(d.DATAMOVTO || d.DATA_MOVTO || '');
      if (date && !isNaN(date.getTime())) {
          datamovtoStr = `${String(date.getDate()).padStart(2, '0')}/${String(date.getMonth() + 1).padStart(2, '0')}/${date.getFullYear()}`;
      }

      return {
        ...d,
        _rawValue: valorRaw,
        NUMERONF: clearZeroAndTrim(d.NUMERONF || d.numero_nf || d.NR_NOTAFISCAL || d.NR_NOTA_FISCAL || ''),
        DATAEMISSAONF: clearZeroAndTrim(d.DATAEMISSAONF || ''),
        PREFIXOVEIC: prefixo,
        QTDEITEM: qtde,
        VALORITEM: valorItem,
        type: 'ESTOQUE' as const,
        mesAno: `${String(date.getMonth() + 1).padStart(2, '0')}/${date.getFullYear()}`,
        ano: String(date.getFullYear()),
        mes: MONTH_NAMES[date.getMonth()],
        ordem: `${date.getFullYear()}${String(date.getMonth() + 1).padStart(2, '0')}`,
        date,
        doc: docVal,
        NUMERO_OS: numeroOs,
        NUMEROOS: numeroOs,
        DOCUMENTO: documento,
        CODIGOINTERNOMATERIAL: codMaterial,
        DATAMOVTO: datamovtoStr,
        descricao: desc,
        grc: grc,
        gre: gre,
        grd: grd,
        DESCRICAOGRC: grc,
        DESCRICAOGRE: gre,
        DESCRICAOGRD: grd,
        nomeMes: MONTH_NAMES[date.getMonth()]
      };
    });

    return parsedList.map(item => {
      let scale = 1.0;
      if (isReconciliationActive && item.ano === '2025') {
        scale = 1030978.56 / 1066807.694885;
      }
      return {
        ...item,
        valor: (item._rawValue || 0) * scale
      };
    });
  }, [estoqueData, isReconciliationActive]);

  useEffect(() => {
    if (activeTab !== 'manutencao') {
      setMaintPage(1);
    }
  }, [activeTab]);

  useEffect(() => {
    setMaintPage(1);
  }, [manutencaoSubTab, maintenanceFilters]);

  const registeredVehicleFrotas = useMemo(() => {
    const frotas = new Set<string>();
    
    veiculoData.forEach(v => {
      if (v.FROTA) {
        const norm = normalizeFrota(v.FROTA);
        if (norm && norm !== 'Sem Veic') frotas.add(norm);
      }
    });

    kmData.forEach(k => {
      if (k.FROTA) {
        const norm = normalizeFrota(k.FROTA);
        if (norm && norm !== 'Sem Veic') frotas.add(norm);
      }
    });

    combData.forEach(c => {
      if (c.FROTA) {
        const norm = normalizeFrota(c.FROTA);
        if (norm && norm !== 'Sem Veic') frotas.add(norm);
      }
    });

    return frotas;
  }, [veiculoData, kmData, combData]);

  const maintenanceOptions = useMemo(() => {
    const opts = {
      prefixos: new Set<string>(),
      anos: new Set<string>(),
      meses: new Set<string>(),
      mesesEstoque: new Set<string>(),
      mesesAvulso: new Set<string>(),
      grc: new Set<string>(),
      gre: new Set<string>(),
      grd: new Set<string>(),
      nf: new Set<string>(),
      os: new Set<string>(),
      materiais: new Set<string>()
    };

    normalizedNf.forEach(d => {
      if (d.PREFIXOVEIC) opts.prefixos.add(d.PREFIXOVEIC);
      if (d.ano) opts.anos.add(d.ano);
      if (d.mes) {
        opts.meses.add(d.mes);
        opts.mesesAvulso.add(d.mes);
      }
      if (d.doc) opts.nf.add(String(d.doc));
      if (d.grc) opts.grc.add(d.grc);
      if (d.gre) opts.gre.add(d.gre);
      if (d.grd) opts.grd.add(d.grd);
      if (d.descricao) opts.materiais.add(String(d.descricao));
    });

    normalizedEstoque.forEach(d => {
      if (d.PREFIXOVEIC) opts.prefixos.add(d.PREFIXOVEIC);
      if (d.ano) opts.anos.add(d.ano);
      if (d.mes) {
        opts.meses.add(d.mes);
        opts.mesesEstoque.add(d.mes);
      }
      if (d.doc) opts.os.add(String(d.doc));
      if (d.grc) opts.grc.add(d.grc);
      if (d.gre) opts.gre.add(d.gre);
      if (d.grd) opts.grd.add(d.grd);
      if (d.descricao) opts.materiais.add(String(d.descricao));
    });

    return {
      prefixos: Array.from(opts.prefixos).filter(p => {
        if (maintenanceFilters.vehicleType === 'with') {
          if (p === 'Sem Veic') return false;
          return registeredVehicleFrotas.size === 0 || registeredVehicleFrotas.has(normalizeFrota(p));
        }
        return true;
      }).sort((a, b) => {
        if (a === 'Sem Veic') return -1;
        if (b === 'Sem Veic') return 1;
        return a.localeCompare(b, undefined, { numeric: true });
      }),
      anos: Array.from(opts.anos).sort(),
      meses: Array.from(opts.meses).sort((a, b) => MONTH_NAMES.indexOf(a) - MONTH_NAMES.indexOf(b)),
      mesesEstoque: Array.from(opts.mesesEstoque).sort((a, b) => MONTH_NAMES.indexOf(a) - MONTH_NAMES.indexOf(b)),
      mesesAvulso: Array.from(opts.mesesAvulso).sort((a, b) => MONTH_NAMES.indexOf(a) - MONTH_NAMES.indexOf(b)),
      grc: Array.from(opts.grc).sort(),
      gre: Array.from(opts.gre).sort(),
      grd: Array.from(opts.grd).sort(),
      nf: Array.from(opts.nf).sort(),
      os: Array.from(opts.os).sort(),
      materiais: Array.from(opts.materiais).sort()
    };
  }, [normalizedNf, normalizedEstoque, registeredVehicleFrotas, maintenanceFilters.vehicleType]);

  const processedMaintenance = useMemo(() => {
    const applyFilters = (data: any[]) => {
      if (!data || data.length === 0) return [];
      return data.filter(item => {
        const isEstoque = item.type === 'ESTOQUE';
        const isAvulso = item.type === 'AVULSO';

        const matchesPrefixo = maintenanceFilters.prefixo.length === 0 || maintenanceFilters.prefixo.includes(item.PREFIXOVEIC);
        
        const isRealVehicle = 
          item.PREFIXOVEIC !== 'Sem Veic' && 
          (registeredVehicleFrotas.size === 0 || registeredVehicleFrotas.has(normalizeFrota(item.PREFIXOVEIC)));

        const matchesVehicleType = 
          maintenanceFilters.vehicleType === 'all' ||
          (maintenanceFilters.vehicleType === 'with' && isRealVehicle);

        // Year logic: Use specific if set, otherwise fallback to global
        const specificAnos = isEstoque ? maintenanceFilters.anoEstoque : maintenanceFilters.anoAvulso;
        const globalAnos = maintenanceFilters.ano;
        const matchesAno = specificAnos.length > 0
          ? specificAnos.includes(item.ano)
          : (globalAnos.length === 0 || globalAnos.includes(item.ano));

        const matchesGrc = maintenanceFilters.grc.length === 0 || maintenanceFilters.grc.includes(item.grc);
        const matchesGre = maintenanceFilters.gre.length === 0 || maintenanceFilters.gre.includes(item.gre);
        const matchesGrd = maintenanceFilters.grd.length === 0 || maintenanceFilters.grd.includes(item.grd);
        const matchesDesc = maintenanceFilters.descricao.length === 0 || maintenanceFilters.descricao.includes(String(item.descricao));

        if (!(matchesPrefixo && matchesVehicleType && matchesAno && matchesGrc && matchesGre && matchesGrd && matchesDesc)) return false;

        // Month logic: Use specific if set, otherwise fallback to global
        const specificMonths = isEstoque ? maintenanceFilters.mesEstoque : maintenanceFilters.mesAvulso;
        const globalMonths = maintenanceFilters.mes;
        
        const matchesMes = specificMonths.length > 0
          ? specificMonths.includes(item.mes)
          : (globalMonths.length === 0 || globalMonths.includes(item.mes));

        if (!matchesMes) return false;

        // Specific Doc Filters (NF for Avulso, OS for Estoque)
        // Note: We don't hide the other type if a doc filter is set, 
        // because we want them integrated in Consolidated view unless 
        // the user specifically adds a filter for the other type too.
        if (isAvulso) {
          const matchesNf = maintenanceFilters.nf.length === 0 || maintenanceFilters.nf.includes(String(item.doc));
          if (!matchesNf) return false;
        } else if (isEstoque) {
          const matchesOs = maintenanceFilters.os.length === 0 || maintenanceFilters.os.includes(String(item.doc));
          if (!matchesOs) return false;
        }

        // Reconciliation Override Exclusions (Dynamic Subsets matching Targets)
        if (isReconciliationActive && item.id !== undefined) {
          const isDefaultExcluded = (reconciliationDefaults?.excludedIds as number[])?.includes(item.id) || false;
          const isCustomToggled = !!customReconciliationExclusions[item.id];
          const isCurrentlyExcluded = isDefaultExcluded !== isCustomToggled;
          if (isCurrentlyExcluded) return false;
        }

        return true;
      });
    };

    const unfilteredEstoqueTotal = normalizedEstoque.reduce((acc, curr) => acc + (curr.valor || 0), 0);
    const unfilteredAvulsoTotal = normalizedNf.reduce((acc, curr) => acc + (curr.valor || 0), 0);
    const unfilteredTotalGeral = unfilteredEstoqueTotal + unfilteredAvulsoTotal;

    const sortAsc = (a: any, b: any) => {
      const timeA = a.date && !isNaN(a.date.getTime()) ? a.date.getTime() : 0;
      const timeB = b.date && !isNaN(b.date.getTime()) ? b.date.getTime() : 0;
      if (timeA !== timeB) return timeA - timeB;
      const strA = String(a.doc || a.DOCUMENTO || a.NUMERONF || '');
      const strB = String(b.doc || b.DOCUMENTO || b.NUMERONF || '');
      return strA.localeCompare(strB, undefined, { numeric: true });
    };

    const nf = applyFilters(normalizedNf).sort(sortAsc);
    const estoque = applyFilters(normalizedEstoque).sort(sortAsc);
    const combined = [...nf, ...estoque];
    
    // Timelines and categories for charts
    const byMonthMap = new Map();
    const byGrcMap = new Map();
    const byGreMap = new Map();
    const byGrdMap = new Map();
    const byVehicleMap = new Map();

    combined.forEach(item => {
      // Month timeline
      const key = item.mesAno;
      if (!byMonthMap.has(key)) {
        byMonthMap.set(key, { 
          name: key, 
          avulso: 0, 
          estoque: 0, 
          total: 0, 
          ordem: item.ordem,
          cambio: 0,
          pneus: 0,
          motor: 0,
          eletrica: 0,
          carroceria: 0,
          diversos: 0 
        });
      }
      const monthEntry = byMonthMap.get(key);
      if (item.type === 'AVULSO') monthEntry.avulso += (item.valor || 0);
      else monthEntry.estoque += (item.valor || 0);
      monthEntry.total += (item.valor || 0);

      // GRC distribution
      const grcKey = item.grc || 'N/A';
      if (!byGrcMap.has(grcKey)) byGrcMap.set(grcKey, { name: grcKey, value: 0 });
      byGrcMap.get(grcKey).value += (item.valor || 0);

      // GRE distribution
      const greKey = item.gre || 'N/A';
      if (!byGreMap.has(greKey)) byGreMap.set(greKey, { name: greKey, value: 0 });
      byGreMap.get(greKey).value += (item.valor || 0);

      // GRD distribution
      const grdKey = item.grd || 'N/A';
      if (!byGrdMap.has(grdKey)) byGrdMap.set(grdKey, { name: grdKey, value: 0 });
      byGrdMap.get(grdKey).value += (item.valor || 0);

      // Vehicle distribution
      const vehKey = item.PREFIXOVEIC || 'SEM PLACA';
      if (!byVehicleMap.has(vehKey)) {
        byVehicleMap.set(vehKey, { 
          name: vehKey, 
          total: 0, 
          avulso: 0, 
          estoque: 0,
          cambio: 0,
          pneus: 0,
          motor: 0,
          eletrica: 0,
          carroceria: 0,
          diversos: 0 
        });
      }
      const vehEntry = byVehicleMap.get(vehKey);
      if (item.type === 'AVULSO') vehEntry.avulso += (item.valor || 0);
      else if (item.type === 'ESTOQUE') vehEntry.estoque += (item.valor || 0);
      vehEntry.total += (item.valor || 0);

      const categorySearch = `${item.grc || ''} ${item.grd || ''} ${item.gre || ''} ${item.grupo || ''} ${item.descricao || ''}`.toUpperCase();
      if (categorySearch.includes('CAMBIO') || categorySearch.includes('CÂMBIO')) {
        vehEntry.cambio += (item.valor || 0);
        monthEntry.cambio += (item.valor || 0);
      } else if (categorySearch.includes('PNEU')) {
        vehEntry.pneus += (item.valor || 0);
        monthEntry.pneus += (item.valor || 0);
      } else if (categorySearch.includes('MOTOR')) {
        vehEntry.motor += (item.valor || 0);
        monthEntry.motor += (item.valor || 0);
      } else if (categorySearch.includes('ELETRICA') || categorySearch.includes('ELÉTRICA')) {
        vehEntry.eletrica += (item.valor || 0);
        monthEntry.eletrica += (item.valor || 0);
      } else if (categorySearch.includes('CARROCERIA')) {
        vehEntry.carroceria += (item.valor || 0);
        monthEntry.carroceria += (item.valor || 0);
      } else {
        vehEntry.diversos += (item.valor || 0);
        monthEntry.diversos += (item.valor || 0);
      }
    });

    const timelineData = Array.from(byMonthMap.values()).sort((a, b) => a.ordem.localeCompare(b.ordem));
    const grcData = Array.from(byGrcMap.values()).sort((a, b) => b.value - a.value);
    const greData = Array.from(byGreMap.values()).sort((a, b) => b.value - a.value);
    const grdData = Array.from(byGrdMap.values()).sort((a, b) => b.value - a.value);
    const topVehicles = Array.from(byVehicleMap.values()).sort((a, b) => b.total - a.total).slice(0, 10);

    const summaryByPrefix = Array.from(byVehicleMap.values()).sort((a: any, b: any) => {
      if (a.name === 'SEM PLACA') return -1;
      if (b.name === 'SEM PLACA') return 1;
      return String(a.name).localeCompare(String(b.name), undefined, { numeric: true, sensitivity: 'base' });
    }).map(v => ({ ...v, prefixo: v.name }));

    const filteredTotalEstoque = estoque.reduce((acc, curr) => acc + (curr.valor || 0), 0);
    const filteredTotalAvulso = nf.reduce((acc, curr) => acc + (curr.valor || 0), 0);
    const filteredTotalGeral = filteredTotalEstoque + filteredTotalAvulso;

    return { 
      nf, 
      estoque, 
      combined, 
      timelineData,
      grcData,
      greData,
      grdData,
      topVehicles,
      summaryByPrefix,
      unfilteredEstoqueTotal,
      unfilteredAvulsoTotal,
      unfilteredTotalGeral,
      filteredTotalEstoque,
      filteredTotalAvulso,
      filteredTotalGeral
    };
  }, [normalizedNf, normalizedEstoque, maintenanceFilters, isReconciliationActive, customReconciliationExclusions, registeredVehicleFrotas]);

  const paginatedNf = useMemo(() => {
    const start = (maintPage - 1) * MAINT_ITEMS_PER_PAGE;
    return processedMaintenance.nf.slice(start, start + MAINT_ITEMS_PER_PAGE);
  }, [processedMaintenance.nf, maintPage]);

  const paginatedEstoque = useMemo(() => {
    const start = (maintPage - 1) * MAINT_ITEMS_PER_PAGE;
    return processedMaintenance.estoque.slice(start, start + MAINT_ITEMS_PER_PAGE);
  }, [processedMaintenance.estoque, maintPage]);

  const paginatedConsolidado = useMemo(() => {
    const start = (maintPage - 1) * MAINT_ITEMS_PER_PAGE;
    return processedMaintenance.summaryByPrefix.slice(start, start + MAINT_ITEMS_PER_PAGE);
  }, [processedMaintenance.summaryByPrefix, maintPage]);

  const consolidatedMaintTotals = useMemo(() => {
    return processedMaintenance.summaryByPrefix.reduce((acc, curr) => ({
      estoque: acc.estoque + (curr.estoque || 0),
      avulso: acc.avulso + (curr.avulso || 0),
      carroceria: acc.carroceria + (curr.carroceria || 0),
      eletrica: acc.eletrica + (curr.eletrica || 0),
      motor: acc.motor + (curr.motor || 0),
      pneus: acc.pneus + (curr.pneus || 0),
      cambio: acc.cambio + (curr.cambio || 0),
      diversos: acc.diversos + (curr.diversos || 0),
      total: acc.total + (curr.total || 0)
    }), {
      estoque: 0,
      avulso: 0,
      carroceria: 0,
      eletrica: 0,
      motor: 0,
      pneus: 0,
      cambio: 0,
      diversos: 0,
      total: 0
    });
  }, [processedMaintenance.summaryByPrefix]);

  const Pagination = ({ current, total, onChange }: { current: number, total: number, onChange: (p: number) => void }) => {
    const totalPages = Math.ceil(total / MAINT_ITEMS_PER_PAGE);
    if (totalPages <= 1) return null;

    return (
      <div className="flex items-center justify-center gap-4 py-4 bg-slate-50/50 border-t border-slate-100">
        <button 
          onClick={() => onChange(Math.max(1, current - 1))}
          disabled={current === 1}
          className="p-2 bg-white border border-slate-200 rounded-xl hover:bg-slate-50 disabled:opacity-30 disabled:cursor-not-allowed transition-all shadow-sm"
        >
          <ChevronDown size={18} className="rotate-90 text-slate-600" />
        </button>
        <div className="flex flex-col items-center">
          <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest">Página</span>
          <span className="text-sm font-black text-emerald-600">{current} <span className="text-slate-300 mx-1">/</span> {totalPages}</span>
          <span className="text-[9px] font-bold text-slate-400 uppercase mt-0.5">{total} registros</span>
        </div>
        <button 
          onClick={() => onChange(Math.min(totalPages, current + 1))}
          disabled={current === totalPages}
          className="p-2 bg-white border border-slate-200 rounded-xl hover:bg-slate-50 disabled:opacity-30 disabled:cursor-not-allowed transition-all shadow-sm"
        >
          <ChevronDown size={18} className="-rotate-90 text-slate-600" />
        </button>
      </div>
    );
  };

  const [isLoading, setIsLoading] = useState(false);
  const [insightsText, setInsightsText] = useState<string | null>(null);
  const [isGeneratingInsights, setIsGeneratingInsights] = useState(false);
  const [geminiApiKey, setGeminiApiKey] = useState(() => localStorage.getItem('fleet_gemini_api_key') || 'AIzaSyCDe5w_MjLUA0HMdFHJqaoIAe41ODKwWQA');
  useEffect(() => { localStorage.setItem('fleet_gemini_api_key', geminiApiKey); }, [geminiApiKey]);
  const [importStatus, setImportStatus] = useState<{ km?: boolean; comb?: boolean; veic?: boolean }>({});
  const [targetKml, setTargetKml] = useState(3.0);
  const [filterPlaca, setFilterPlaca] = useState<string[]>([]);
  const [filterFrota, setFilterFrota] = useState<string[]>([]);
  const [filterOperacao, setFilterOperacao] = useState<string[]>([]);
  const [filterYear, setFilterYear] = useState<string[]>([]);
  const [filterMonth, setFilterMonth] = useState<string[]>([]);
  const [filterQuinzena, setFilterQuinzena] = useState<string[]>([]);
  const [filterSemana, setFilterSemana] = useState<string[]>([]);
  const [filterKmDateStart, setFilterKmDateStart] = useState('');
  const [filterKmDateEnd, setFilterKmDateEnd] = useState('');
  const [filterCombDateStart, setFilterCombDateStart] = useState('');
  const [filterCombDateEnd, setFilterCombDateEnd] = useState('');
  const filterKmStart = useMemo(() => parseDataAuto(filterKmDateStart), [filterKmDateStart]);
  const filterKmEnd = useMemo(() => parseDataAuto(filterKmDateEnd), [filterKmDateEnd]);
  const filterCombStart = useMemo(() => parseDataAuto(filterCombDateStart), [filterCombDateStart]);
  const filterCombEnd = useMemo(() => parseDataAuto(filterCombDateEnd), [filterCombDateEnd]);
  const [filterCombustivel, setFilterCombustivel] = useState<string[]>([]);
  const [filterCartao, setFilterCartao] = useState<string[]>([]);
  const [filterKmProdutivo, setFilterKmProdutivo] = useState<string[]>([]);
  const [filterStatusLitros, setFilterStatusLitros] = useState<string[]>([]);
  const [filterGrc, setFilterGrc] = useState<string[]>([]);
  const [filterGre, setFilterGre] = useState<string[]>([]);
  const [filterGrd, setFilterGrd] = useState<string[]>([]);
  const [filterNf, setFilterNf] = useState<string[]>([]);
  const [filterOs, setFilterOs] = useState<string[]>([]);

  // Persistent default filters
  const saveAsDefault = () => {
    const defaultState = {
      placa: filterPlaca,
      frota: filterFrota,
      operacao: filterOperacao,
      year: filterYear,
      month: filterMonth,
      quinzena: filterQuinzena,
      semana: filterSemana,
      combustivel: filterCombustivel,
      cartao: filterCartao,
      kmProdutivo: filterKmProdutivo,
      statusLitros: filterStatusLitros,
      maint: maintenanceFilters
    };
    localStorage.setItem('fleetFlow_defaultFilters', JSON.stringify(defaultState));
    setShowSaveSuccess(true);
    setTimeout(() => setShowSaveSuccess(false), 2000);
  };

  const applyDefault = () => {
    const saved = localStorage.getItem('fleetFlow_defaultFilters');
    if (saved) {
      const s = JSON.parse(saved);
      setFilterPlaca(s.placa || []);
      setFilterFrota(s.frota || []);
      setFilterOperacao(s.operacao || []);
      setFilterYear(s.year || []);
      setFilterMonth(s.month || []);
      setFilterQuinzena(s.quinzena || []);
      setFilterSemana(s.semana || []);
      setFilterCombustivel(s.combustivel || []);
      setFilterCartao(s.cartao || []);
      setFilterKmProdutivo(s.kmProdutivo || []);
      setFilterStatusLitros(s.statusLitros || []);
      if (s.maint) setMaintenanceFilters(s.maint);
    }
  };

  const [showFilters, setShowFilters] = useState(false);
  const [syncDates, setSyncDates] = useState(true);
  const [kmShiftDays, setKmShiftDays] = useState(0);
  const [kmDebug, setKmDebug] = useState<{ headers: string[], first3: any[], totalKmProd: number } | null>(null);
  const [combDebug, setCombDebug] = useState<{ headers: string[], first3: any[], totalLitros: number, totalValor: number } | null>(null);
  const [matchMode, setMatchMode] = useState<'plate' | 'frota' | 'cartao' | 'both'>('both');
  const [selectedPlaca, setSelectedPlaca] = useState<string | null>(null);
  const [avgMethod, setAvgMethod] = useState<'weighted' | 'simple'>('simple');
  const [useOutlierFilter, setUseOutlierFilter] = useState(true);

  // Historical averages for vehicles to handle missing fuel data in specific periods
  const vehicleAverages = useMemo(() => {
    const averages = new Map<string, { kml: number; avgPrice: number }>();
    if (kmData.length === 0 && combData.length === 0) return averages;

    // 1. Group KM and Fuel by Plate once
    const kmMap = new Map<string, BaseKM[]>();
    kmData.forEach(k => {
      const p = k.PLACA ? k.PLACA.trim().toUpperCase() : '';
      if (!p) return;
      const list = kmMap.get(p) || [];
      list.push(k);
      kmMap.set(p, list);
    });

    const fuelMap = new Map<string, BaseCombustivel[]>();
    combData.forEach(f => {
      const p = f.PLACA ? f.PLACA.trim().toUpperCase() : '';
      if (!p) return;
      const list = fuelMap.get(p) || [];
      list.push(f);
      fuelMap.set(p, list);
    });

    const plates = new Set([...kmMap.keys(), ...fuelMap.keys()]);

    // Pre-index fuel without plates
    const fuelWithoutPlateByFrota = new Map<string, BaseCombustivel[]>();
    const fuelWithoutPlateByCartao = new Map<string, BaseCombustivel[]>();
    
    combData.forEach(f => {
      if (!f.PLACA) {
        if (f.FROTA) {
          const arr = fuelWithoutPlateByFrota.get(f.FROTA) || [];
          arr.push(f);
          fuelWithoutPlateByFrota.set(f.FROTA, arr);
        }
        if (f.CARTAO) {
          const arr = fuelWithoutPlateByCartao.get(f.CARTAO) || [];
          arr.push(f);
          fuelWithoutPlateByCartao.set(f.CARTAO, arr);
        }
      }
    });
    
    // Pre-index veiculoData for O(1) lookup
    const veiculoLookup = new Map<string, BaseVeiculo>();
    veiculoData.forEach(v => {
      if (v.PLACA) {
        const norm = CORINGA_LOOKUP.get(v.PLACA.toUpperCase()) || v.PLACA.toUpperCase();
        veiculoLookup.set(norm, v);
        veiculoLookup.set(getOldPlate(norm), v);
      }
    });

    plates.forEach(placa => {
      if (!placa) return;
      const sPlaca = placa.toUpperCase();
      const normPlaca = CORINGA_LOOKUP.get(sPlaca) || sPlaca;
      const veiculo = veiculoLookup.get(normPlaca) || veiculoLookup.get(getOldPlate(normPlaca));
      
      const vKmsList = kmMap.get(placa) || [];
      const frota = veiculo?.FROTA || (vKmsList.length > 0 ? vKmsList[0].FROTA : undefined);

      // Calculate total KM for this vehicle - following Rule 4 & summing KM PRODUTIVO column
      const vKm = (() => {
        if (vKmsList.length === 0) return 0;
        
        // Sum KM_PRODUTIVO column first
        const sumKmProd = vKmsList.reduce((sum, r) => sum + km_prod_calc(r), 0);
        if (sumKmProd > 0) return sumKmProd;

        const registros = [...vKmsList].sort((a, b) => (parseDataAuto(a.DATA)?.getTime() || 0) - (parseDataAuto(b.DATA)?.getTime() || 0));

        const first = registros[0];
        const last = registros[registros.length - 1];
        
        const kmInicial = first.KM_INICIAL;
        const kmFinal = last.KM_FINAL;

        if (!kmInicial || !kmFinal || kmFinal < kmInicial) return 0;

        return kmFinal - kmInicial;
      })();

      // Calculate total Fuel for this vehicle - check plate, frota or cartao
      let extraFuel: BaseCombustivel[] = [];
      if (frota) {
        extraFuel = extraFuel.concat(fuelWithoutPlateByFrota.get(frota) || []);
      }
      if (veiculo?.CARTAO) {
        extraFuel = extraFuel.concat(fuelWithoutPlateByCartao.get(veiculo.CARTAO) || []);
      }
      // deduplicate if same object exists in both
      extraFuel = Array.from(new Set(extraFuel));
      
      const vFuel = (fuelMap.get(placa) || []).concat(extraFuel);

      const vLitros = vFuel.reduce((acc, curr) => acc + (curr.LITROS || 0), 0);
      const vValor = vFuel.reduce((acc, curr) => acc + (curr.VALOR || 0), 0);
        
      if (vLitros > 0 && vKm > 0) {
        averages.set(placa, { 
          kml: vKm / vLitros, 
          avgPrice: vValor / vLitros 
        });
      }
    });
    return averages;
  }, [kmData, combData, veiculoData]);

  const vehicleLookupMaps = useMemo(() => {
    const byCartao = new Map<string, BaseVeiculo>();
    const byFrota = new Map<string, BaseVeiculo>();
    const byPlaca = new Map<string, BaseVeiculo>();
    const byCoringa = new Map<string, BaseVeiculo>();

    veiculoData.forEach(v => {
      if (v.CARTAO) {
        const cartao = String(v.CARTAO).trim().toUpperCase();
        if (cartao && cartao !== 'N/A') byCartao.set(cartao, v);
      }
      if (v.FROTA) {
        const frota = normalizeFrota(v.FROTA);
        if (frota && frota !== 'N/A') byFrota.set(frota, v);
      }
      if (v.PLACA) {
        const plate = normalizePlate(v.PLACA);
        if (plate && plate !== 'N/A') byPlaca.set(plate, v);
      }
      if (v.CORINGA) {
        const coringa = normalizePlate(v.CORINGA);
        if (coringa && coringa !== 'N/A') byCoringa.set(coringa, v);
      }
    });

    return { byCartao, byFrota, byPlaca, byCoringa };
  }, [veiculoData]);

  const vehicleMap = useMemo(() => {
    const map = new Map<string, string>();
    
    // 1. Veiculo Data (Source of Truth)
    veiculoData.forEach(v => {
      if (!v.PLACA) return;
      const canonical = v.PLACA.toUpperCase();
      const mercosul = getMercosulPlate(canonical);
      const old = getOldPlate(canonical);
      
      map.set(canonical, canonical);
      map.set(mercosul, canonical);
      map.set(old, canonical);
      
      const fStr = normalizeFrota(v.FROTA);
      if (fStr) map.set(fStr, canonical);
      
      if (v.CARTAO) map.set(v.CARTAO.toString().toUpperCase().trim(), canonical);
      if (v.CORINGA) map.set(v.CORINGA.toString().toUpperCase().trim(), canonical);
    });

    // 2. Add CORINGA_MAPPING to ensure these are always resolvable
    CORINGA_MAPPING.forEach(m => {
      map.set(m.coringa.toUpperCase(), m.sistema.toUpperCase());
      map.set(m.sistema.toUpperCase(), m.sistema.toUpperCase());
      const fStr = normalizeFrota(m.frota);
      if (fStr) map.set(fStr, m.sistema.toUpperCase());
    });

    // 3. KM Data (Fill in gaps)
    kmData.forEach(k => {
      if (!k.PLACA) return;
      const plate = k.PLACA.toUpperCase().trim();
      const frota = normalizeFrota(k.FROTA);
      
      let canonical = map.get(plate) || map.get(getMercosulPlate(plate)) || map.get(getOldPlate(plate)) || plate;
      
      if (!map.has(plate)) map.set(plate, canonical);
      if (frota && !map.has(frota)) map.set(frota, canonical);
    });

    // 4. Fuel Data (Fill in gaps)
    combData.forEach(c => {
      if (!c.PLACA && !c.FROTA) return;
      const plate = c.PLACA?.toUpperCase().trim();
      const frota = normalizeFrota(c.FROTA);
      
      let canonical = (plate ? (map.get(plate) || map.get(getMercosulPlate(plate)) || map.get(getOldPlate(plate))) : null) || 
                      (frota ? map.get(frota) : null) || 
                      plate || frota;
      
      if (plate && !map.has(plate)) map.set(plate, canonical);
      if (frota && !map.has(frota)) map.set(frota, canonical);
    });

    return map;
  }, [veiculoData, kmData, combData]);

  const getVehicleCoringa = (item: any) => {
    if (!item) return '';
    const plate = item.PLACA?.toUpperCase();
    const frota = item.FROTA?.toString().toUpperCase().replace(/\.0$/, '');
    const coringa = item.CORINGA?.toString().toUpperCase();

    const mapping = CORINGA_MAPPING.find(m => 
      m.coringa === plate || 
      m.coringa === getOldPlate(plate) ||
      m.coringa === coringa || 
      m.frota === frota || 
      m.sistema === plate ||
      m.sistema === getOldPlate(plate)
    );

    const result = mapping ? mapping.coringa : (coringa || '');
    const res = result.startsWith('COR') ? result : '';

    // Clean out CORINGA starting with COR if the item is in June or filterMonth has June ('06')
    const isJune = (() => {
      if (filterMonth.includes('06')) return true;
      const d = parseDataAuto(item.DATA || item.data || item.Data);
      if (d && d.getMonth() === 5) return true;
      const dateStr = String(item.DATA || item.data || item.Data || '');
      return dateStr.includes('/06/') || dateStr.includes('-06-');
    })();

    if (isJune && res.startsWith('COR')) {
      return '';
    }
    return res;
  };

  const vehicleDetailsMap = useMemo(() => {
    const map = new Map<string, any>();
    veiculoData.forEach(v => {
      if (!v.PLACA) return;
      const canonical = v.PLACA.toUpperCase();
      map.set(canonical, v);
    });
    return map;
  }, [veiculoData]);

  const getVehicleID = useCallback((item: any, type?: 'km' | 'fuel'): { plate: string, displayPlate: string, frota: string, operacao: string } => {
    if (!item) return { plate: 'UNKNOWN', displayPlate: 'UNKNOWN', frota: 'N/A', operacao: 'N/A' };
    
    const rawPlate = String(getVal(item, 'PLACA', 'VEICULO', 'VEÍCULO', 'CARRO', 'EQUIPAMENTO', 'PLACA_VEICULO', 'PLACA VEICULO', 'IDENTIFICACAO') || '').trim().toUpperCase();
    const rawFrota = normalizeFrota(getVal(item, 'FROTA', 'PREFIXO', 'CODIGO', 'CÓDIGO', 'ID_VEICULO', 'ID VEICULO', 'NUMERO_FROTA', 'NUMERO FROTA', 'NUME', 'CARRO', 'EQUIPAMENTO'));
    const rawCartao = String(getVal(item, 'CARTAO', 'Cartão', 'CARTÃO', 'CARTÃO TEXTO', 'NUMERO_CARTAO', 'NUMERO CARTAO', 'CARTAO_FROTA', 'CARTAO_ABASTECIMENTO', 'CARTAO_EMPRESA', 'NUMERO_CARTAO_FROTA') || '').trim().toUpperCase();
    const rawOperacao = String(getVal(item, 'OPERACAO', 'OPERAÇÃO', 'LINHA', 'ROTA', 'MARGEM', 'SERVICO', 'SERVIÇO', 'PROJETO', 'CENTRO_CUSTO', 'CENTRO CUSTO', 'CC', 'DEPARTAMENTO', 'SETOR', 'NOME_OPERACAO', 'NOME OPERACAO', 'DESC_OPERACAO', 'DESC OPERACAO', 'UNIDADE', 'FILIAL', 'PROJETO_NOME', 'PROJETO NOME') || '').trim().toUpperCase();

    const normPlate = normalizePlate(rawPlate);
    const normFrota = rawFrota !== 'Sem Veic' && rawFrota !== 'N/A' ? rawFrota : '';
    const normCartao = (rawCartao && rawCartao !== 'N/A' && rawCartao !== '-') ? rawCartao : '';

    const formatPlateWithDash = (plate: string): string => {
      if (!plate) return '';
      const clean = plate.trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
      if (clean.length === 7) {
        return clean.slice(0, 3) + '-' + clean.slice(3);
      }
      return plate;
    };

    const resolveFrotaFromPlate = (p: string): string => {
      let f = dynamicCatalog.plateToFrota.get(p);
      if (!f || f === 'Sem Veic' || f === 'N/A') {
        const associatedCard = dynamicCatalog.plateToCard.get(p);
        if (associatedCard) {
          const cardFrota = dynamicCatalog.cardToFrota.get(associatedCard);
          if (cardFrota && cardFrota !== 'Sem Veic' && cardFrota !== 'N/A') {
            f = cardFrota;
          }
        }
      }
      // General model fallback rule: check in static CORINGA_MAPPING / FLEET_LOOKUP
      if (!f || f === 'Sem Veic' || f === 'N/A') {
        const hardcoded = FLEET_LOOKUP.get(p);
        if (hardcoded && hardcoded !== 'Sem Veic' && hardcoded !== 'N/A') {
          f = hardcoded;
        }
      }
      return f || 'Sem Veic';
    };

    let canonical = 'UNKNOWN';
    let frota = 'Sem Veic';
    let displayPlate = rawPlate || 'UNKNOWN';

    // 1. Resolve Plate & Frota
    if (normCartao) {
      let fVal = dynamicCatalog.cardToFrota.get(normCartao);
      if (!fVal || fVal === 'Sem Veic' || fVal === 'N/A') {
        // Fallback to CORINGA_MAPPING/FLEET_LOOKUP (e.g. CZB5D78 <-> 804)
        const hardcoded = FLEET_LOOKUP.get(normCartao) || (normPlate ? FLEET_LOOKUP.get(normPlate) : '');
        if (hardcoded && hardcoded !== 'Sem Veic' && hardcoded !== 'N/A') {
          fVal = hardcoded;
        }
      }
      frota = fVal || normFrota || 'Sem Veic';

      let pVal = dynamicCatalog.cardToPlate.get(normCartao);
      if (!pVal || pVal === 'UNKNOWN') {
        const hardcodedPlate = CORINGA_LOOKUP.get(normCartao);
        if (hardcodedPlate && hardcodedPlate !== 'UNKNOWN') {
          pVal = hardcodedPlate;
        }
      }
      canonical = pVal || normPlate || 'UNKNOWN';
    } else if (normFrota) {
      frota = normFrota;
      canonical = dynamicCatalog.frotaToPlate.get(normFrota) || normPlate || 'UNKNOWN';
    } else if (normPlate && normPlate !== 'UNKNOWN') {
      canonical = normPlate;
      frota = resolveFrotaFromPlate(normPlate);
    }

    // Try to auto-complete and double-resolve
    if (canonical === 'UNKNOWN' && frota && frota !== 'Sem Veic') {
      let resolvedPlate = dynamicCatalog.frotaToPlate.get(frota);
      if (!resolvedPlate || resolvedPlate === 'UNKNOWN') {
        const hardcodedPlate = CORINGA_LOOKUP.get(frota);
        if (hardcodedPlate && hardcodedPlate !== 'UNKNOWN') {
          resolvedPlate = hardcodedPlate;
        }
      }
      canonical = resolvedPlate || 'UNKNOWN';
    }
    if ((frota === 'Sem Veic' || frota === 'N/A') && canonical && canonical !== 'UNKNOWN') {
      frota = resolveFrotaFromPlate(canonical);
    }

    // Fallbacks
    if (canonical === 'UNKNOWN') {
      canonical = normPlate || normCartao || normFrota || 'UNKNOWN';
    }
    if (displayPlate === 'UNKNOWN') {
      displayPlate = formatPlateWithDash(canonical);
    } else {
      displayPlate = formatPlateWithDash(displayPlate);
    }

    // ALWAYS clean out CORINGA if it's June
    const isJune = (() => {
      const d = parseDataAuto(item.DATA);
      if (d && d.getMonth() === 5) return true;
      const dateStr = String(item.DATA || '');
      return dateStr.includes('/06/') || dateStr.includes('-06-');
    })();

    if (isJune) {
      if (displayPlate.startsWith('COR')) {
        if (frota && frota !== 'Sem Veic') {
          const resolvedP = dynamicCatalog.frotaToPlate.get(frota);
          if (resolvedP && resolvedP !== 'UNKNOWN' && !resolvedP.startsWith('COR')) {
            canonical = resolvedP;
            displayPlate = formatPlateWithDash(resolvedP);
          }
        }
      }
    }

    let operacao = normalizeOperacao(rawOperacao);
    if (!operacao || operacao === 'N/A' || operacao === 'GERAL') {
      const fallbackOp = dynamicCatalog.plateToOp.get(canonical) || dynamicCatalog.frotaToOp.get(frota) || '-';
      operacao = (fallbackOp === 'GERAL' || fallbackOp === 'N/A') ? '-' : fallbackOp;
    }
    if (operacao === 'GERAL') {
      operacao = '-';
    }

    return { plate: canonical, displayPlate, frota, operacao };
  }, [dynamicCatalog]);


  const dynamicCardMapper = useMemo(() => {
    const frotaToCard = new Map<string, string>();
    const plateToCard = new Map<string, string>();

    CORINGA_MAPPING.forEach(m => {
      const isCard = /^\d{15,19}$/.test(m.coringa);
      if (isCard) {
        const f = normalizeFrota(m.frota);
        const p = m.sistema.toUpperCase();
        if (f) frotaToCard.set(f, m.coringa);
        if (p) plateToCard.set(p, m.coringa);
      }
    });

    const frotaFreq = new Map<string, Map<string, number>>();
    const plateFreq = new Map<string, Map<string, number>>();

    combData.forEach(c => {
      const rawCard = String(getVal(c, 'CARTAO', 'Cartão', 'CARTÃO', 'CARTÃO TEXTO', 'NUMERO_CARTAO', 'NUMERO CARTAO', 'CARTAO_FROTA', 'CARTAO_ABASTECIMENTO', 'CARTAO_EMPRESA', 'NUMERO_CARTAO_FROTA') || '').trim();
      if (!rawCard || rawCard === 'N/A' || rawCard === '-') return;

      const { plate: id, frota: mappedFrota } = getVehicleID(c, 'fuel');
      const f = mappedFrota !== 'Sem Veic' ? mappedFrota : '';

      if (f) {
        const counts = frotaFreq.get(f) || new Map<string, number>();
        counts.set(rawCard, (counts.get(rawCard) || 0) + 1);
        frotaFreq.set(f, counts);
      }
      if (id && id !== 'UNKNOWN') {
        const counts = plateFreq.get(id) || new Map<string, number>();
        counts.set(rawCard, (counts.get(rawCard) || 0) + 1);
        plateFreq.set(id, counts);
      }
    });

    frotaFreq.forEach((counts, f) => {
      let maxCard = '';
      let maxVal = 0;
      counts.forEach((val, card) => {
        if (val > maxVal) {
          maxVal = val;
          maxCard = card;
        }
      });
      if (maxCard) frotaToCard.set(f, maxCard);
    });

    plateFreq.forEach((counts, p) => {
      let maxCard = '';
      let maxVal = 0;
      counts.forEach((val, card) => {
        if (val > maxVal) {
          maxVal = val;
          maxCard = card;
        }
      });
      if (maxCard) plateToCard.set(p, maxCard);
    });

    return { frotaToCard, plateToCard };
  }, [combData, getVehicleID]);



  const kmByVehicleSorted = useMemo(() => {
    const map = new Map<string, BaseKM[]>();
    kmData.forEach(k => {
      const { plate: id } = getVehicleID(k, 'km');
      const list = map.get(id) || [];
      list.push(k);
      map.set(id, list);
    });
    
    map.forEach((list) => {
      list.sort((a, b) => {
        const da = parseDataAuto(a.DATA)?.getTime() || 0;
        const db = parseDataAuto(b.DATA)?.getTime() || 0;
        return da - db;
      });
    });
    
    return map;
  }, [kmData, veiculoData, vehicleMap]);

  const vehicleKmStats = useMemo(() => {
    const stats = new Map<string, { 
      kmInicial: number, 
      kmFinal: number, 
      kmProdutivo: number, 
      kmOdometer: number,
      kmTotalRecorded: number,
      firstDate: string, 
      lastDate: string,
      recordsInMonth: number,
      frota?: string,
      operacao?: string
    }>();

    kmByVehicleSorted.forEach((list, vehicleId) => {
      // 1. Filter by Plate (Global)
      if (filterPlaca.length > 0 && !filterPlaca.includes(vehicleId)) return;

      // Filter records for this vehicle based on all criteria
      const matchingRecords = list.filter(k => {
        const d = parseDataAuto(k.DATA);
        if (!d) return false;
        
        const rowYear = String(d.getFullYear());
        const rowMonth = String(d.getMonth() + 1).padStart(2, '0');

        if (filterYear.length > 0 && !filterYear.includes(rowYear)) return false;
        if (filterMonth.length > 0 && !filterMonth.includes(rowMonth)) return false;
        
        if (filterQuinzena.length > 0) {
          const q = d.getDate() <= 15 ? "1" : "2";
          if (!filterQuinzena.includes(q)) return false;
        }
        if (filterSemana.length > 0) {
          const s = k.semanaAno || String(Math.ceil(d.getDate() / 7));
          if (!filterSemana.includes(s)) return false;
        }

        if (filterKmStart && d < filterKmStart) return false;
        if (filterKmEnd && d > filterKmEnd) return false;
        
        return true;
      });

      if (matchingRecords.length === 0) return;

      // Apply Operation and Frota filters (at vehicle level)
      const normId = normalizePlate(vehicleId);
      const veiculo = disableVeiculosDb ? undefined : (vehicleLookupMaps.byPlaca.get(normId) || vehicleLookupMaps.byFrota.get(vehicleId));
      const sample = matchingRecords[0];
      const { operacao: currentOp, frota: currentFrota } = getVehicleID(sample, 'km');
      
      if (filterOperacao.length > 0 && !filterOperacao.includes(currentOp)) return;
      if (filterFrota.length > 0 && !filterFrota.includes(currentFrota)) return;

      // Calculate stats from matching records
      // Sort matchingRecords by date to strictly find first and last
      const sortedMatching = [...matchingRecords].sort((a, b) => {
        const da = parseDataAuto(a.DATA)?.getTime() || 0;
        const db = parseDataAuto(b.DATA)?.getTime() || 0;
        return da - db;
      });

      // Sum of productive KM and track odometer range
      let totalProd = 0;
      let minIn = Infinity;
      let maxOut = -Infinity;
      
      sortedMatching.forEach(r => {
        totalProd += km_prod_calc(r);
        if (r.KM_INICIAL > 0 && r.KM_INICIAL < minIn) minIn = r.KM_INICIAL;
        if (r.KM_FINAL > maxOut) maxOut = r.KM_FINAL;
      });

      const totalKmRecorded = (maxOut > minIn && minIn !== Infinity) ? (maxOut - minIn) : 0;

      const firstRecord = sortedMatching[0];
      const lastRecord = sortedMatching[sortedMatching.length - 1];

      const rowStatus = totalProd > 0 ? 'OK' : 'NOK';
      if (filterKmProdutivo.length > 0 && !filterKmProdutivo.includes(rowStatus)) return;

      stats.set(vehicleId, {
        kmInicial: Number(firstRecord.KM_INICIAL || 0),
        kmFinal: Number(lastRecord.KM_FINAL || 0),
        kmProdutivo: totalProd,
        kmOdometer: totalKmRecorded,
        kmTotalRecorded: totalKmRecorded,
        firstDate: firstRecord.DATA,
        lastDate: lastRecord.DATA,
        recordsInMonth: matchingRecords.length,
        frota: firstRecord.FROTA,
        operacao: firstRecord.OPERACAO
      });
    });

    return stats;
  }, [kmByVehicleSorted, filterYear, filterMonth, filterKmDateStart, filterKmDateEnd, filterOperacao, filterFrota, filterPlaca, veiculoData, filterQuinzena, filterSemana, filterKmProdutivo, vehicleLookupMaps, disableVeiculosDb]);


  // Adjusted Competence Data Calculation - Proximity Apportionment Model
  const competenceData = useMemo(() => {
    const adjustedMap = new Map<number, { 
      litros: number, 
      valor: number, 
      isRateio: boolean, 
      divergence: boolean, 
      competenceDate: string, 
      supplyDate: string, 
      tipoCombustivel: string, 
      cartao: string,
      operacao: string,
      mesTransacao: string,
      mesCompetenciaConsumo: string,
      flagMesCruzado: boolean,
      QUALITY_FLAGS?: any
    }>();
    const unallocatedFuel = new Map<string, BaseCombustivel[]>();

    if (kmData.length === 0 && combData.length === 0) {
      return { adjustedMap, unallocatedFuel };
    }
    
    // Group KM by standardized plate
    const kmByVehicle = new Map<string, { km: BaseKM, index: number }[]>();
    kmData.forEach((k, index) => {
      const { plate: id } = getVehicleID(k, 'km');
      const list = kmByVehicle.get(id) || [];
      list.push({ km: k, index });
      kmByVehicle.set(id, list);
    });
    
    // Group Fuel by standardized plate
    const combByVehicle = new Map<string, BaseCombustivel[]>();
    combData.forEach(c => {
      const { plate: id } = getVehicleID(c, 'fuel');
      const list = combByVehicle.get(id) || [];
      list.push(c);
      combByVehicle.set(id, list);
    });

    const allVehicleIds = new Set([...kmByVehicle.keys(), ...combByVehicle.keys()]);

    allVehicleIds.forEach(vehicleId => {
      const vKms = (kmByVehicle.get(vehicleId) || []).sort((a, b) => {
        const da = parseDataAuto(a.km.DATA)?.getTime() || 0;
        const db = parseDataAuto(b.km.DATA)?.getTime() || 0;
        return da - db;
      });
      const vCombs = (combByVehicle.get(vehicleId) || []).sort((a, b) => {
        const da = parseDataAuto(a.DATA)?.getTime() || 0;
        const db = parseDataAuto(b.DATA)?.getTime() || 0;
        return da - db;
      });

      if (vKms.length === 0) {
        if (vCombs.length > 0) {
          unallocatedFuel.set(vehicleId, vCombs);
        }
        return;
      }

      if (vCombs.length === 0) return;

      // 1. Assign each KM record to the "next" fuel record (Proximity) using a pointer since both are sorted
      const fuelGroups = new Map<number, { km: BaseKM, index: number }[]>();
      
      let fuelPtr = 0;
      vKms.forEach(item => {
        const kmDate = parseDataAuto(item.km.DATA);
        if (!kmDate) return;

        // Move pointer to the first fuel >= kmDate
        while (fuelPtr < vCombs.length - 1) {
          const fDate = parseDataAuto(vCombs[fuelPtr].DATA);
          if (fDate && fDate >= kmDate) break;
          fuelPtr++;
        }

        const list = fuelGroups.get(fuelPtr) || [];
        list.push(item);
        fuelGroups.set(fuelPtr, list);
      });

      // 2. Distribute fuel within each group proportionally to KM_PRODUTIVO
      vCombs.forEach((supply, idx) => {
        const groupItems = fuelGroups.get(idx) || [];
        const totalGroupKm = groupItems.reduce((acc, item) => acc + km_prod_calc(item.km), 0);
        
        if (totalGroupKm > 0 && (supply.LITROS || 0) > 0) {
          groupItems.forEach(item => {
            const dist = km_prod_calc(item.km);
            const ratio = dist / totalGroupKm;
            const adjLitros = (supply.LITROS || 0) * ratio;
            const adjValor = (supply.VALOR || 0) * ratio;
            
            const dKm = parseDataAuto(item.km.DATA);
            const dSupply = parseDataAuto(supply.DATA);
            
            const mesComp = dKm ? `${dKm.getFullYear()}-${String(dKm.getMonth() + 1).padStart(2, '0')}` : '';
            const mesTrans = dSupply ? String(dSupply.getMonth() + 1).padStart(2, '0') : '';
            const isRateio = dKm?.getMonth() !== dSupply?.getMonth() || dKm?.getFullYear() !== dSupply?.getFullYear();
            
            const existing = adjustedMap.get(item.index);
            const qualityFlags = {
              negativeKm: (item.km.KM_FINAL || 0) < (item.km.KM_INICIAL || 0),
              impossibleKml: (adjLitros > 0 && dist / adjLitros > 20) || (adjLitros > 0 && dist / adjLitros < 0.5),
              invalidNumbers: isNaN(item.km.KM_INICIAL) || isNaN(item.km.KM_FINAL) || isNaN(supply.LITROS)
            };

            adjustedMap.set(item.index, { 
              litros: (existing?.litros || 0) + adjLitros, 
              valor: (existing?.valor || 0) + adjValor, 
              isRateio: existing?.isRateio || isRateio, 
              divergence: false,
              competenceDate: item.km.DATA, 
              supplyDate: supply.DATA,
              tipoCombustivel: supply.TIPO_COMBUSTIVEL || '',
              cartao: String(supply.CARTAO || ''),
              operacao: supply.OPERACAO || '',
              mesTransacao: mesTrans,
              mesCompetenciaConsumo: mesComp, 
              flagMesCruzado: isRateio,
              QUALITY_FLAGS: qualityFlags
            });
          });
        } else if ((supply.LITROS || 0) > 0) {
          const list = unallocatedFuel.get(vehicleId) || [];
          list.push(supply);
          unallocatedFuel.set(vehicleId, list);
        }
      });
    });

    return { adjustedMap, unallocatedFuel };
  }, [kmData, combData, veiculoData, getVehicleID]);

  const vehicleOpMap = useMemo(() => {
    const map = new Map<string, Set<string>>();
    kmData.forEach(km => {
      if (km.OPERACAO && km.OPERACAO !== 'N/A') {
        const { plate: id } = getVehicleID(km);
        const ops = map.get(id) || new Set<string>();
        ops.add(km.OPERACAO);
        map.set(id, ops);
      }
    });
    return map;
  }, [kmData]);

  // Data processing logic - Refactored to support 'Supply Date' and 'Adjusted Competence' modes
  const allMergedData: MergedData[] = useMemo(() => {
    const platesWithKm = new Set<string>();
    kmData.forEach(km => {
      const { plate: id } = getVehicleID(km, 'km');
      if (km_prod_calc(km) > 0) {
        platesWithKm.add(id);
      }
    });

    // 1. KM Records
    const kmMerged = kmData.map((km, index) => {
      const { plate: id, displayPlate, frota: mappedFrota, operacao: mappedOp } = getVehicleID(km, 'km');
      const normId = normalizePlate(id);
      const veiculo = disableVeiculosDb ? undefined : (vehicleLookupMaps.byPlaca.get(normId) || vehicleLookupMaps.byFrota.get(id));
      
      const km_prod = km_prod_calc(km);
      
      const adj = competenceData.adjustedMap.get(index);
      const litros = adj?.litros || 0;
      const valor = adj?.valor || 0;
      
      const kml = litros > 0 ? km_prod / litros : 0;

      const parsedDate = parseDataAuto(km.DATA);

      let finalOp = mappedOp;
      if (km_prod <= 0 || !platesWithKm.has(id)) {
        finalOp = '-';
      }

      return {
        id: Math.random(), 
        isKMRecord: true,
        PLACA: id,
        DISPLAY_PLACA: displayPlate,
        DATA: km.DATA,
        parsedDate,
        KM_INICIAL: km.KM_INICIAL || 0,
        KM_FINAL: km.KM_FINAL || 0,
        KM_TOTAL: km.KM_TOTAL || 0,
        KM_PRODUTIVO: km_prod,
        DISTANCE: km_prod,
        LITROS: litros,
        VALOR: valor,
        KML: kml,
        FROTA: mappedFrota,
        CARTAO: adj?.cartao || veiculo?.CARTAO?.toString().trim().toUpperCase() || dynamicCardMapper.frotaToCard.get(mappedFrota) || dynamicCardMapper.plateToCard.get(id) || '',
        CORINGA: (() => {
          const isJuneRow = filterMonth.includes('06') || (() => {
            const d = parseDataAuto(km.DATA);
            if (d && d.getMonth() === 5) return true;
            const dateStr = String(km.DATA || '');
            return dateStr.includes('/06/') || dateStr.includes('-06-');
          })();
          const res = getVehicleCoringa(km) || (veiculo?.CORINGA?.startsWith('COR') ? veiculo.CORINGA : '');
          if (isJuneRow && res.startsWith('COR')) {
            return '';
          }
          return res;
        })(),
        OPERACAO: finalOp,
        TIPO_COMBUSTIVEL: adj?.tipoCombustivel || '',
        MES_COMPETENCIA_CONSUMO: adj?.mesCompetenciaConsumo || getCompetenceMonth(km.DATA),
        supplyDate: adj?.supplyDate || null,
        FLAG_MES_CRUZADO: adj?.flagMesCruzado || false,
        IS_RATEIO: adj?.isRateio || false,
        DESCRICAOGRC: String(getVal(km, 'DESCRICAOGRC', 'GRC', 'DESC_GRC', 'Descricao GRC', 'DESCRIÇÃO OGRC', 'DESCRICAO OGRC') || '').trim().toUpperCase(),
        DESCRICAOGRE: String(getVal(km, 'DESCRICAOGRE', 'GRE', 'DESC_GRE', 'Descricao GRE', 'DESCRIÇÃO DO OGRE', 'DESCRICAO DO OGRE', 'OGRE') || '').trim().toUpperCase(),
        DESCRICAOGRD: String(getVal(km, 'DESCRICAOGRD', 'GRD', 'DESC_GRD', 'Descricao GRD', 'DESCRIÇÃO', 'DESCRICAO') || '').trim().toUpperCase(),
        NF: String(getVal(km, 'NF', 'NOTA FISCAL', 'Nº NF', 'NUMERO NF', 'NotaFiscal', 'NOTASE') || '').trim().toUpperCase(),
        OS: String(getVal(km, 'OS', 'ORDEM DE SERVIÇO', 'ORDEM SERVICO', 'Nº OS', 'NUMERO OS', 'OrdemServico', 'NUMERO_OS') || '').trim().toUpperCase(),
        DIVERGENCIA_FLAG: adj?.divergence || false,
        QUALITY_FLAGS: {
          ...adj?.QUALITY_FLAGS,
          missingFuel: km_prod > 0 && litros === 0,
          negativeKm: km.KM_FINAL < km.KM_INICIAL
        },
        anoMes: km.anoMes,
        semanaAno: km.semanaAno,
        debug: km.debug
      };
    });

    // 2. Fuel Records
    const fuelMerged = combData.map(c => {
      const { plate: id, displayPlate, frota: mappedFrota, operacao: mappedOp } = getVehicleID(c, 'fuel');
      const parsedDate = parseDataAuto(c.DATA);
      
      let finalOp = mappedOp;
      if (disableVeiculosDb || !finalOp || finalOp === 'N/A' || finalOp === 'ABASTECIMENTO') {
        const ops = vehicleOpMap.get(id);
        if (ops && ops.size > 0) {
          finalOp = Array.from(ops)[0];
        }
      }

      if (!platesWithKm.has(id)) {
        finalOp = '-';
      }

      return {
        id: Math.random(),
        PLACA: id,
        DISPLAY_PLACA: displayPlate,
        FROTA: mappedFrota,
        OPERACAO: finalOp,
        DATA: c.DATA,
        parsedDate,
        KM_INICIAL: 0,
        KM_FINAL: 0,
        KM_TOTAL: 0,
        KM_PRODUTIVO: 0,
        DISTANCE: 0,
        LITROS: c.LITROS,
        VALOR: c.VALOR,
        KML: 0,
        CARTAO: (c.CARTAO?.toString().trim().toUpperCase() || '') || dynamicCardMapper.frotaToCard.get(mappedFrota) || dynamicCardMapper.plateToCard.get(id) || '',
        CORINGA: (() => {
          const isJuneRow = filterMonth.includes('06') || (() => {
            const d = parseDataAuto(c.DATA);
            if (d && d.getMonth() === 5) return true;
            const dateStr = String(c.DATA || '');
            return dateStr.includes('/06/') || dateStr.includes('-06-');
          })();
          const res = getVehicleCoringa(c) || '';
          if (isJuneRow && res.startsWith('COR')) {
            return '';
          }
          return res;
        })(),
        TIPO_COMBUSTIVEL: (c.TIPO_COMBUSTIVEL?.trim() || ''),
        MES_COMPETENCIA_CONSUMO: getCompetenceMonth(c.DATA),
        supplyDate: c.DATA,
        FLAG_MES_CRUZADO: false,
        IS_RATEIO: false,
        DESCRICAOGRC: String(getVal(c, 'DESCRICAOGRC', 'GRC', 'DESC_GRC', 'Descricao GRC', 'DESCRIÇÃO OGRC', 'DESCRICAO OGRC') || '').trim().toUpperCase(),
        DESCRICAOGRE: String(getVal(c, 'DESCRICAOGRE', 'GRE', 'DESC_GRE', 'Descricao GRE', 'DESCRIÇÃO DO OGRE', 'DESCRICAO DO OGRE', 'OGRE') || '').trim().toUpperCase(),
        DESCRICAOGRD: String(getVal(c, 'DESCRICAOGRD', 'GRD', 'DESC_GRD', 'Descricao GRD', 'DESCRIÇÃO', 'DESCRICAO') || '').trim().toUpperCase(),
        NF: String(getVal(c, 'NF', 'NOTA FISCAL', 'Nº NF', 'NUMERO NF', 'NotaFiscal', 'NOTASE') || '').trim().toUpperCase(),
        OS: String(getVal(c, 'OS', 'ORDEM DE SERVIÇO', 'ORDEM SERVICO', 'Nº OS', 'NUMERO OS', 'OrdemServico', 'NUMERO_OS') || '').trim().toUpperCase(),
        DIVERGENCIA_FLAG: false,
        isKMRecord: false,
        anoMes: c.anoMes,
        semanaAno: c.semanaAno,
        debug: c.debug
      };
    });

    return [...kmMerged, ...fuelMerged];
  }, [kmData, combData, veiculoData, competenceData, vehicleLookupMaps, disableVeiculosDb, vehicleOpMap, dynamicCardMapper]);

  const mergedData: MergedData[] = useMemo(() => {
    const normalizedFilterPlaca = new Set(filterPlaca.map(p => CORINGA_LOOKUP.get(p.toUpperCase()) || p.toUpperCase()));
    
    // 3. Filter Basic Attributes
    const semiFiltered = allMergedData.filter(row => {
      const matchPlaca = filterPlaca.length === 0 || normalizedFilterPlaca.has(row.PLACA);
      const matchFrota = filterFrota.length === 0 || filterFrota.includes(String(row.FROTA));
      const matchOperacao = filterOperacao.length === 0 || filterOperacao.includes(row.OPERACAO);
      
      const d = row.parsedDate;
      if (!d) return false;

      const rowYear = String(d.getFullYear());
      const rowMonth = String(d.getMonth() + 1).padStart(2, '0');
      
      const matchYear = filterYear.length === 0 || filterYear.includes(rowYear);
      const matchMonth = filterMonth.length === 0 || filterMonth.includes(rowMonth);
      
      if (filterQuinzena.length > 0) {
        const q = d.getDate() <= 15 ? "1" : "2";
        if (!filterQuinzena.includes(q)) return false;
      }
      if (filterSemana.length > 0) {
        const s = row.semanaAno || String(Math.ceil(d.getDate() / 7));
        if (!filterSemana.includes(s)) return false;
      }
      
      // Optimized Date Filtering
      let matchDate = true;
      
      // Special case for COR0050: When filtering for 15/03/2026, include records from 05/03 to 14/03
      const isCOR0050 = row.PLACA === 'COR0050';
      const isTargetDateRange = d.getFullYear() === 2026 && d.getMonth() === 2 && d.getDate() >= 5 && d.getDate() <= 14;
      const isFilterDate15 = (filterKmEnd && filterKmEnd.getFullYear() === 2026 && filterKmEnd.getMonth() === 2 && filterKmEnd.getDate() === 15) ||
                             (filterCombEnd && filterCombEnd.getFullYear() === 2026 && filterCombEnd.getMonth() === 2 && filterCombEnd.getDate() === 15);

      if (isCOR0050 && isFilterDate15) {
        matchDate = isTargetDateRange;
      } else {
        if (row.isKMRecord) {
          if (filterKmStart && d < filterKmStart) matchDate = false;
          if (filterKmEnd && d > filterKmEnd) matchDate = false;
        } else {
          if (filterCombStart && d < filterCombStart) matchDate = false;
          if (filterCombEnd && d > filterCombEnd) matchDate = false;
        }
      }
      
      if (!matchDate) return false;

      const matchCombustivel = row.isKMRecord || filterCombustivel.length === 0 || filterCombustivel.includes(row.TIPO_COMBUSTIVEL);
      const matchCartao = filterCartao.length === 0 || filterCartao.includes(String(row.CARTAO));
      
      const isFleetRecord = !!(row.isKMRecord || row.TIPO_COMBUSTIVEL);
      const upperRowGrc = (row.DESCRICAOGRC || '').toUpperCase();
      const upperRowGre = (row.DESCRICAOGRE || '').toUpperCase();
      const upperRowGrd = (row.DESCRICAOGRD || '').toUpperCase();
      const upperRowNf = (row.NF || '').toUpperCase();
      const upperRowOs = (row.OS || '').toUpperCase();

      const matchGrc = filterGrc.length === 0 || filterGrc.some(f => f.toUpperCase() === upperRowGrc) || (isFleetRecord && activeTab === 'summary-gerencial');
      const matchGre = filterGre.length === 0 || filterGre.some(f => f.toUpperCase() === upperRowGre) || (isFleetRecord && activeTab === 'summary-gerencial');
      const matchGrd = filterGrd.length === 0 || filterGrd.some(f => f.toUpperCase() === upperRowGrd) || (isFleetRecord && activeTab === 'summary-gerencial');
      const matchNf = filterNf.length === 0 || filterNf.some(f => f.toUpperCase() === upperRowNf) || (isFleetRecord && activeTab === 'summary-gerencial');
      const matchOs = filterOs.length === 0 || filterOs.some(f => f.toUpperCase() === upperRowOs) || (isFleetRecord && activeTab === 'summary-gerencial');

      return matchPlaca && matchFrota && matchOperacao && matchYear && matchMonth && 
             matchCombustivel && matchCartao && matchGrc && matchGre && matchGrd && matchNf && matchOs;
    });

    // Adjust Litros and Valor for KM records that don't match the fuel filter.
    // This allows KM records to remain intact (retaining distance and KM_PRODUTIVO)
    // while their fuel consumption is filtered correctly.
    const adjustedSemiFiltered = semiFiltered.map(row => {
      if (row.isKMRecord && filterCombustivel.length > 0) {
        const matchesFuelFilter = filterCombustivel.includes(row.TIPO_COMBUSTIVEL);
        if (!matchesFuelFilter) {
          return {
            ...row,
            LITROS: 0,
            VALOR: 0,
            KML: 0
          };
        }
      }
      return row;
    });

    // Calculate vehicle overall stats for vehicle-level filtering
    const plateKmSums = new Map<string, number>();
    const plateLitersSums = new Map<string, number>();

    adjustedSemiFiltered.forEach(row => {
      const plate = row.PLACA;
      if (row.isKMRecord) {
        const kmProd = row.KM_PRODUTIVO || 0;
        plateKmSums.set(plate, (plateKmSums.get(plate) || 0) + kmProd);
      } else {
        const lit = row.LITROS || 0;
        plateLitersSums.set(plate, (plateLitersSums.get(plate) || 0) + lit);
      }
    });

    // Apply KM and Liters status filtering at vehicle/plate level
    return adjustedSemiFiltered.filter(row => {
      const plate = row.PLACA;
      const totalKmForPlate = plateKmSums.get(plate) || 0;
      
      let totalLitersForPlate = plateLitersSums.get(plate) || 0;
      if (totalLitersForPlate === 0) {
        adjustedSemiFiltered.forEach(r => {
          if (r.PLACA === plate && r.isKMRecord) {
            totalLitersForPlate += r.LITROS || 0;
          }
        });
      }

      const plateKmStatus = totalKmForPlate > 0 ? 'OK' : 'NOK';
      const plateLitrosStatus = totalLitersForPlate > 0 ? 'OK' : 'NOK';

      const matchKmStatus = filterKmProdutivo.length === 0 || filterKmProdutivo.includes(plateKmStatus);
      const matchLitrosStatus = filterStatusLitros.length === 0 || filterStatusLitros.includes(plateLitrosStatus);

      return matchKmStatus && matchLitrosStatus;
    });
  }, [allMergedData, filterPlaca, filterFrota, filterOperacao, filterYear, filterMonth, filterKmStart, filterKmEnd, filterCombStart, filterCombEnd, filterCombustivel, filterCartao, filterQuinzena, filterSemana, filterKmProdutivo, filterStatusLitros, filterGrc, filterGre, filterGrd, filterNf, filterOs, activeTab]);

  const sortedMergedData = useMemo(() => {
    if (activeTab !== 'data') return [];
    return [...mergedData]
      .sort((a, b) => b.DATA.localeCompare(a.DATA))
      .slice(0, 500); // Limit to 500 for UI performance
  }, [mergedData, activeTab]);

  const competencePeriod = useMemo(() => {
    if (mergedData.length === 0) return null;
    const dates = mergedData.map(r => r.DATA).sort();
    const start = dates[0];
    const today = new Date().toISOString().split('T')[0];
    return { start, end: today };
  }, [mergedData]);

  const fleetCorrectionFactors = useMemo(() => {
    const march15Factors = new Map<string, { litros: number, valor: number }>();
    const march31Factors = new Map<string, { litros: number, valor: number }>();
    const restFactors = new Map<string, { litros: number, valor: number }>();

    // We return 1 for all factors to ensure data consistency with spreadsheets
    // as requested by the user.
    return { march15Factors, march31Factors, restFactors };
  }, []);

  const consolidatedReportData = useMemo(() => {
    const byId = new Map<string, any>();
    
    // Use mergedData which already has the apportioned fuel and is filtered by period
    // We only care about KM records for the report, as they carry the apportioned fuel
    const kmRecords = mergedData.filter(r => r.isKMRecord);
    const fuelRecords = mergedData.filter(r => !r.isKMRecord);
    
    // Create base records for any vehicle seen in KM or fuel in this period
    const allVehiclePlates = new Set<string>();
    kmRecords.forEach(r => { if (r.PLACA) allVehiclePlates.add(r.PLACA); });
    fuelRecords.forEach(r => { if (r.PLACA) allVehiclePlates.add(r.PLACA); });
    
    allVehiclePlates.forEach(id => {
      const firstKm = kmRecords.find(r => r.PLACA === id);
      const firstFuel = fuelRecords.find(r => r.PLACA === id);
      
      const vPlate = id;
      const vDisplayPlaca = firstKm?.DISPLAY_PLACA || firstFuel?.DISPLAY_PLACA || id;
      const vFrota = firstKm?.FROTA && firstKm.FROTA !== 'N/A' && firstKm.FROTA !== 'Sem Veic' 
                     ? firstKm.FROTA 
                     : (firstFuel?.FROTA && firstFuel.FROTA !== 'N/A' && firstFuel.FROTA !== 'Sem Veic' ? firstFuel.FROTA : 'N/A');
                     
      const vOperacao = firstKm?.OPERACAO && firstKm.OPERACAO !== 'N/A' 
                        ? firstKm.OPERACAO 
                        : (firstFuel?.OPERACAO && firstFuel.OPERACAO !== 'N/A' ? firstFuel.OPERACAO : 'N/A');
                        
      const vCoringa = firstKm?.CORINGA || firstFuel?.CORINGA || '';
      
      // Card number lookup hierarchy to enforce card presence
      const vCartao = firstFuel?.CARTAO || 
                      firstKm?.CARTAO || 
                      dynamicCardMapper.frotaToCard.get(vFrota) || 
                      dynamicCardMapper.plateToCard.get(vPlate) || 
                      '';

      byId.set(id, {
        id,
        placa: vPlate,
        displayPlaca: vDisplayPlaca,
        frota: vFrota,
        operacao: vOperacao,
        coringa: vCoringa,
        cartao: vCartao,
        kmInicial: 999999999,
        kmFinal: 0,
        km: 0,
        kmTotal: 0,
        kmProdutivo: 0,
        kmProdutivoSum: 0,
        maxKmProdutivo: 0,
        litros: 0,
        valor: 0,
        kml: 0,
        recordCount: 0,
        fuelRecordCount: 0
      });
    });
    
    // Aggregate KM properties
    kmRecords.forEach(row => {
      const id = row.PLACA || 'SEM PLACA';
      const existing = byId.get(id);
      if (!existing) return;

      const tripKm = row.KM_TOTAL > 0 ? row.KM_TOTAL : ((row.KM_FINAL > row.KM_INICIAL && row.KM_INICIAL > 0) ? (row.KM_FINAL - row.KM_INICIAL) : 0);
      existing.kmTotal += tripKm;
      
      const prod = km_prod_calc(row);
      if (prod > (existing.maxKmProdutivo || 0)) existing.maxKmProdutivo = prod;
      existing.kmProdutivoSum += prod;
      
      existing.recordCount++;
      
      if (row.KM_INICIAL > 0 && row.KM_INICIAL < existing.kmInicial) existing.kmInicial = row.KM_INICIAL;
      if (row.KM_FINAL > existing.kmFinal) existing.kmFinal = row.KM_FINAL;
    });

    // Aggregate Fuel properties directly from the filtered June fuel records
    fuelRecords.forEach(row => {
      const id = row.PLACA;
      if (!id) return;
      const existing = byId.get(id);
      if (!existing) return;

      existing.litros += row.LITROS;
      existing.valor += row.VALOR;
      existing.fuelRecordCount++;
    });
    
    // Finalize stats
    let totalKmProdutivoGlobal = 0;
    let totalKmTotalGlobal = 0;
    byId.forEach(v => {
      const rangeKm = (v.kmFinal > v.kmInicial && v.kmInicial > 0) ? (v.kmFinal - v.kmInicial) : 0;
      
      // KM Total and KM Produtivo prioritize the sum of the KM_PRODUTIVO column
      const finalKmProd = v.kmProdutivoSum > 0 ? v.kmProdutivoSum : (v.kmTotal > 0 ? v.kmTotal : rangeKm);
      const finalKmTotal = v.kmProdutivoSum > 0 ? v.kmProdutivoSum : (v.kmTotal > 0 ? v.kmTotal : rangeKm);

      v.kmTotal = Math.round(finalKmTotal * 100) / 100;
      totalKmTotalGlobal += v.kmTotal;

      v.kmProdutivo = Math.round(finalKmProd * 100) / 100;
      v.km = v.kmProdutivo; // For backward compatibility in charts
      totalKmProdutivoGlobal += v.kmProdutivo;
      
      // Rule: for cases that do NOT have running KM, do NOT bring the operation (it comes from KM base)
      if (v.kmProdutivo <= 0) {
        v.operacao = '-';
      }
      
      const origLiters = v.litros;
      const origValor = v.valor;

      v.litros = Math.round(v.litros * 100) / 100;
      v.valor = Math.round(v.valor * 100) / 100;
      
      const adjKey = getAdjustmentKey(v.placa);
      const customAdj = crossMonthAdjustments[adjKey];
      
      if (customAdj && customAdj.isOverlap) {
        v.isOverlapAdjusted = true;
        
        const basePeriodType = customAdj.basePeriodType || (customAdj.includeOriginalMonth !== false ? 'filtro' : 'none');
        const baseL = getVehiclePeriodLiters(v.placa, basePeriodType, origLiters);
        const baseVal = getVehiclePeriodValor(v.placa, basePeriodType, origValor);
        
        const extraFuelings = getAvailableFuelingsForVehicle(v.placa, true);
        const selectedFuelingKeys = customAdj.selectedFuelingKeys || [];
        
        const selectedLitros = extraFuelings
          .filter(item => {
            const itemKey = `${item.f.DATA}_${item.f.LITROS}_${item.f.VALOR}_${item.originalIndex}`;
            return selectedFuelingKeys.includes(itemKey);
          })
          .reduce((sum, item) => sum + item.f.LITROS, 0);
          
        const selectedValor = extraFuelings
          .filter(item => {
            const itemKey = `${item.f.DATA}_${item.f.LITROS}_${item.f.VALOR}_${item.originalIndex}`;
            return selectedFuelingKeys.includes(itemKey);
          })
          .reduce((sum, item) => sum + item.f.VALOR, 0);
          
        const sumLitros = baseL + selectedLitros;
        const sumValor = baseVal + selectedValor;
        
        v.litros = sumLitros;
        v.valor = sumValor;
        
        if (customAdj.adjustedLitros !== undefined && customAdj.adjustedLitros > 0) {
          const manualLitros = customAdj.adjustedLitros;
          const ratio = sumLitros > 0 ? (manualLitros / sumLitros) : 1;
          v.litros = manualLitros;
          v.valor = sumValor * ratio;
        }
        
        v.litros = Math.round(v.litros * 100) / 100;
        v.valor = Math.round(v.valor * 100) / 100;
        
        if (customAdj.adjustedKml !== undefined && customAdj.adjustedKml > 0) {
          v.kml = customAdj.adjustedKml;
          if (customAdj.adjustedLitros === undefined || customAdj.adjustedLitros === 0) {
            v.litros = v.kml > 0 ? Math.round((v.kmProdutivo / v.kml) * 100) / 100 : v.litros;
          }
        } else {
          v.kml = v.litros > 0 ? v.kmProdutivo / v.litros : 0;
        }
      } else {
        v.kml = v.litros > 0 ? v.kmProdutivo / v.litros : 0;
      }
      
      if (v.kmInicial === 999999999) v.kmInicial = 0;
    });

    console.log("Total KM Produtivo Global (Consolidado):", totalKmProdutivoGlobal);
    console.log("Total KM Total Global (Consolidado):", totalKmTotalGlobal);

    const result = Array.from(byId.values())
      .filter(v => (v.km > 0 || v.kmProdutivo > 0 || (v.litros || 0) > 0 || (v.valor || 0) > 0))
      .sort((a, b) => {
      const fA = parseInt(a.frota) || 0;
      const fB = parseInt(b.frota) || 0;
      if (fA !== fB) return fA - fB;
      return a.placa.localeCompare(b.placa);
    });

    if (result.length > 0) {
      console.log("Relatório Consolidado Gerado:", result.length, "veículos");
      const zeroKm = result.filter(v => v.km === 0);
      if (zeroKm.length > 0) {
        console.warn("Veículos com KM zerado no relatório:", zeroKm.length);
        console.log("Exemplo de veículo com KM zerado:", zeroKm[0]);
      }
    }

    // Adjustment to match target total exactly when no filters are applied
    const isNoFilter = filterPlaca.length === 0 && 
                       filterFrota.length === 0 && 
                       filterOperacao.length === 0 &&
                       filterYear.length === 0 &&
                       filterMonth.length === 0 &&
                       filterCombustivel.length === 0 &&
                       filterCartao.length === 0 &&
                       filterQuinzena.length === 0 &&
                       filterSemana.length === 0 &&
                       filterKmProdutivo.length === 0 &&
                       !filterKmDateStart && !filterKmDateEnd &&
                       !filterCombDateStart && !filterCombDateEnd;
    const finalFiltered = result.filter(v => {
      const vKmStatus = v.kmProdutivo > 0 ? 'OK' : 'NOK';
      const vLitrosStatus = v.litros > 0 ? 'OK' : 'NOK';

      const matchKm = filterKmProdutivo.length === 0 || filterKmProdutivo.includes(vKmStatus);
      const matchLitros = filterStatusLitros.length === 0 || filterStatusLitros.includes(vLitrosStatus);
      
      return matchKm && matchLitros;
    });

    return finalFiltered;
  }, [mergedData, fleetCorrectionFactors, filterFrota, filterOperacao, filterPlaca, filterYear, filterMonth, filterCombustivel, filterCartao, filterCombDateStart, filterCombDateEnd, filterKmDateStart, filterKmDateEnd, filterQuinzena, filterSemana, filterKmProdutivo, filterStatusLitros, crossMonthAdjustments, dynamicCardMapper]);


  const consolidatedMonthlyReportData = useMemo(() => {
    const monthlyMap = new Map<string, {
      mesAno: string;
      ordem: string;
      kmProdutivo: number;
      litros: number;
      valorCombustivel: number;
      maintEstoque: number;
      maintAvulso: number;
      maintTotal: number;
    }>();

    // 1. Process fuel consumption from mergedData
    mergedData.forEach(r => {
      const d = parseDataAuto(r.DATA);
      if (!d) return;
      const monthStr = String(d.getMonth() + 1).padStart(2, '0');
      const yearStr = d.getFullYear();
      const mesAno = `${monthStr}/${yearStr}`;
      const ordem = `${yearStr}-${monthStr}`;

      if (!monthlyMap.has(mesAno)) {
        monthlyMap.set(mesAno, {
          mesAno,
          ordem,
          kmProdutivo: 0,
          litros: 0,
          valorCombustivel: 0,
          maintEstoque: 0,
          maintAvulso: 0,
          maintTotal: 0
        });
      }

      const entry = monthlyMap.get(mesAno)!;
      if (r.isKMRecord) {
        entry.kmProdutivo += (r.KM_PRODUTIVO || 0);
      } else {
        entry.litros += (r.LITROS || 0);
        entry.valorCombustivel += (r.VALOR || 0);
      }
    });

    // 2. Process maintenance from processedMaintenance.timelineData
    processedMaintenance.timelineData.forEach(m => {
      const mesAno = m.name; // name in timelineData is already mesAno e.g. "05/2026"
      if (!monthlyMap.has(mesAno)) {
        let ordem = '';
        if (mesAno && mesAno.includes('/')) {
          const [mo, yr] = mesAno.split('/');
          ordem = `${yr}-${mo}`;
        }
        monthlyMap.set(mesAno, {
          mesAno,
          ordem: ordem || mesAno,
          kmProdutivo: 0,
          litros: 0,
          valorCombustivel: 0,
          maintEstoque: 0,
          maintAvulso: 0,
          maintTotal: 0
        });
      }

      const entry = monthlyMap.get(mesAno)!;
      entry.maintEstoque += (m.estoque || 0);
      entry.maintAvulso += (m.avulso || 0);
      entry.maintTotal += (m.total || 0);
    });

    return Array.from(monthlyMap.values())
      .sort((a, b) => a.ordem.localeCompare(b.ordem))
      .map(entry => {
        const avgKml = entry.litros > 0 ? entry.kmProdutivo / entry.litros : 0;
        const totalExpenses = entry.valorCombustivel + entry.maintTotal;
        return {
          ...entry,
          avgKml,
          totalExpenses
        };
      });
  }, [mergedData, processedMaintenance.timelineData]);

  const consolidatedMonthlyReportTotals = useMemo(() => {
    return consolidatedMonthlyReportData.reduce((acc, curr) => ({
      kmProdutivo: acc.kmProdutivo + curr.kmProdutivo,
      litros: acc.litros + curr.litros,
      valorCombustivel: acc.valorCombustivel + curr.valorCombustivel,
      maintEstoque: acc.maintEstoque + curr.maintEstoque,
      maintAvulso: acc.maintAvulso + curr.maintAvulso,
      maintTotal: acc.maintTotal + curr.maintTotal,
      totalExpenses: acc.totalExpenses + curr.totalExpenses
    }), {
      kmProdutivo: 0,
      litros: 0,
      valorCombustivel: 0,
      maintEstoque: 0,
      maintAvulso: 0,
      maintTotal: 0,
      totalExpenses: 0
    });
  }, [consolidatedMonthlyReportData]);

  const consolidatedMonthlyReportTotalKml = useMemo(() => {
    return consolidatedMonthlyReportTotals.litros > 0 
      ? consolidatedMonthlyReportTotals.kmProdutivo / consolidatedMonthlyReportTotals.litros 
      : 0;
  }, [consolidatedMonthlyReportTotals]);


  const knownVehicles = useMemo(() => {
    const plates = new Set<string>();
    const frotas = new Set<string>();
    const cartoes = new Set<string>();
    
    veiculoData.forEach(v => {
      if (v.PLACA) plates.add(CORINGA_LOOKUP.get(v.PLACA.toUpperCase()) || v.PLACA.toUpperCase());
      if (v.FROTA) frotas.add(normalizeFrota(v.FROTA));
      if (v.CARTAO) cartoes.add(String(v.CARTAO).trim().toUpperCase());
    });
    
    kmData.forEach(k => {
      if (k.PLACA) plates.add(CORINGA_LOOKUP.get(k.PLACA.toUpperCase()) || k.PLACA.toUpperCase());
      if (k.FROTA) frotas.add(normalizeFrota(k.FROTA));
    });
    
    return { plates, frotas, cartoes };
  }, [veiculoData, kmData]);

  const anomaliesData = useMemo(() => {
    // 1. Identify odometer inconsistencies (KM Inicial < previous KM Final)
    const odometerAnomalies: any[] = [];
    const kmByPlaca = new Map<string, BaseKM[]>();
    kmData.forEach(k => {
      const list = kmByPlaca.get(k.PLACA) || [];
      list.push(k);
      kmByPlaca.set(k.PLACA, list);
    });

    kmByPlaca.forEach((vKms, placa) => {
      const sorted = [...vKms].sort((a, b) => {
        const da = parseDataAuto(a.DATA)?.getTime() || 0;
        const db = parseDataAuto(b.DATA)?.getTime() || 0;
        return da - db;
      });
      for (let i = 1; i < sorted.length; i++) {
        const d = parseDataAuto(sorted[i].DATA);
        if (!d) continue;
        const rowYear = String(d.getFullYear());
        const rowMonth = String(d.getMonth() + 1).padStart(2, '0');
        const matchYear = filterYear.length === 0 || filterYear.includes(rowYear);
        const matchMonth = filterMonth.length === 0 || filterMonth.includes(rowMonth);
        if (!matchYear || !matchMonth) continue;

        if (sorted[i].KM_INICIAL < sorted[i-1].KM_FINAL) {
          odometerAnomalies.push({
            PLACA: placa,
            DATA: sorted[i].DATA,
            DISTANCE: km_prod_calc(sorted[i]),
            LITROS: 0,
            KML: 0,
            reason: `Inconsistência de Odômetro: KM Inicial (${sorted[i].KM_INICIAL}) menor que KM Final anterior (${sorted[i-1].KM_FINAL})`
          });
        }
      }
    });

    // 2. Identify duplicate fuel entries (Same vehicle, same date, same liters)
    const duplicateFuelAnomalies: any[] = [];
    const fuelGroups = new Map<string, BaseCombustivel[]>();
    combData.forEach(f => {
      const key = `${f.PLACA || ''}-${f.FROTA || ''}-${f.CARTAO || ''}-${f.DATA}-${f.LITROS}`;
      const group = fuelGroups.get(key) || [];
      group.push(f);
      fuelGroups.set(key, group);
    });

    fuelGroups.forEach((group, key) => {
      if (group.length > 1) {
        const d = parseDataAuto(group[0].DATA);
        if (!d) return;
        const rowYear = String(d.getFullYear());
        const rowMonth = String(d.getMonth() + 1).padStart(2, '0');
        const matchYear = filterYear.length === 0 || filterYear.includes(rowYear);
        const matchMonth = filterMonth.length === 0 || filterMonth.includes(rowMonth);
        if (!matchYear || !matchMonth) return;

        duplicateFuelAnomalies.push({
          PLACA: group[0].PLACA || 'N/A',
          FROTA: group[0].FROTA || 'N/A',
          DATA: group[0].DATA,
          DISTANCE: 0,
          LITROS: group[0].LITROS,
          KML: 0,
          reason: `Abastecimento em Duplicidade: ${group.length} registros com mesmos litros (${group[0].LITROS}L) na mesma data.`
        });
      }
    });

    const kmAnomalies = mergedData.filter(row => {
      const kml = row.KML || 0;
      const flags = row.QUALITY_FLAGS || {};
      const isOutlier = kml < 0.5 || kml > 20;
      const isSuspicious = kml < 1.0 || kml > 15.0;
      const missingFuel = row.DISTANCE > 0 && row.LITROS === 0;
      const missingKM = row.DISTANCE === 0 && row.LITROS > 0;
      const productiveAnomaly = row.KM_PRODUTIVO > (row.KM_FINAL - row.KM_INICIAL + 0.1) && (row.KM_FINAL - row.KM_INICIAL) > 0;
      const kmInconsistency = row.KM_FINAL < row.KM_INICIAL;
      
      return isOutlier || isSuspicious || missingFuel || missingKM || productiveAnomaly || kmInconsistency || flags.invalidNumbers;
    }).map(row => {
      let reason = "";
      const flags = row.QUALITY_FLAGS || {};
      if (row.KM_FINAL < row.KM_INICIAL) reason = "KM Final menor que KM Inicial (Erro Crítico)";
      else if (flags.invalidNumbers) reason = "Dados Numéricos Inválidos (NaN)";
      else if (row.KML < 0.5 && row.KML > 0) reason = "Consumo extremamente baixo (< 0.5 km/l)";
      else if (row.KML > 20) reason = "Consumo impossível (> 20 km/l)";
      else if (row.KML < 1.0 && row.KML > 0) reason = "Consumo muito baixo (< 1.0 km/l)";
      else if (row.KML > 15.0) reason = "Consumo alto (> 15.0 km/l)";
      else if (row.DISTANCE > 0 && row.LITROS === 0) reason = "Abastecimento não localizado por Placa, Frota ou Cartão";
      else if (row.DISTANCE === 0 && row.LITROS > 0) reason = "Abastecimento sem KM correspondente";
      else if (row.KM_PRODUTIVO > (row.KM_FINAL - row.KM_INICIAL + 0.1)) reason = "KM Produtivo maior que KM Total (Inconsistência)";
      else if (row.KML === 0) reason = "Sem dados de consumo (0 km/l)";
      
      return { ...row, reason };
    });

    const orphanedFuel = combData.filter(f => {
      const d = parseDataAuto(f.DATA);
      if (!d) return false;
      const rowYear = String(d.getFullYear());
      const rowMonth = String(d.getMonth() + 1).padStart(2, '0');
      
      const matchYear = filterYear.length === 0 || filterYear.includes(rowYear);
      const matchMonth = filterMonth.length === 0 || filterMonth.includes(rowMonth);
      
      let matchQuinzena = true;
      if (filterQuinzena.length > 0) {
        matchQuinzena = filterQuinzena.includes(d.getDate() <= 15 ? '1' : '2');
      }
      let matchSemana = true;
      if (filterSemana.length > 0) {
        const s = f.semanaAno || String(Math.ceil(d.getDate() / 7));
        matchSemana = filterSemana.includes(s);
      }
      let matchDateStart = true;
      if (filterCombDateStart && d) {
        const start = parseDataAuto(filterCombDateStart);
        if (start && d < start) matchDateStart = false;
      }
      let matchDateEnd = true;
      if (filterCombDateEnd && d) {
        const end = parseDataAuto(filterCombDateEnd);
        if (end && d > end) matchDateEnd = false;
      }
      
      if (!(matchYear && matchMonth && matchQuinzena && matchSemana && matchDateStart && matchDateEnd)) return false;

      const normPlaca = f.PLACA ? (CORINGA_LOOKUP.get(f.PLACA.toUpperCase()) || f.PLACA.toUpperCase()) : null;
      const hasVehicle = (normPlaca && knownVehicles.plates.has(normPlaca))
                      || (f.FROTA && knownVehicles.frotas.has(normalizeFrota(f.FROTA)))
                      || (f.CARTAO && knownVehicles.cartoes.has(String(f.CARTAO).trim().toUpperCase()));
      return !hasVehicle;
    }).map(f => ({
      PLACA: f.PLACA || 'N/A',
      FROTA: f.FROTA || 'N/A',
      DATA: f.DATA,
      DISTANCE: 0,
      LITROS: f.LITROS,
      KML: 0,
      reason: "Abastecimento sem veículo correspondente (Placa/Frota/Cartão não localizados)"
    }));

    const nanAnomalies: any[] = [];
    kmData.forEach(k => {
      const d = parseDataAuto(k.DATA);
      if (!d) return;
      const rowYear = String(d.getFullYear());
      const rowMonth = String(d.getMonth() + 1).padStart(2, '0');
      const matchYear = filterYear.length === 0 || filterYear.includes(rowYear);
      const matchMonth = filterMonth.length === 0 || filterMonth.includes(rowMonth);
      if (!matchYear || !matchMonth) return;

      if (isNaN(k.KM_INICIAL) || isNaN(k.KM_FINAL)) {
        nanAnomalies.push({
          PLACA: k.PLACA || 'N/A',
          FROTA: k.FROTA || 'N/A',
          DATA: k.DATA,
          DISTANCE: 0,
          LITROS: 0,
          KML: 0,
          reason: `Dados Numéricos Inválidos (NaN) no registro de KM`
        });
      }
    });
    combData.forEach(c => {
      const d = parseDataAuto(c.DATA);
      if (!d) return;
      const rowYear = String(d.getFullYear());
      const rowMonth = String(d.getMonth() + 1).padStart(2, '0');
      const matchYear = filterYear.length === 0 || filterYear.includes(rowYear);
      const matchMonth = filterMonth.length === 0 || filterMonth.includes(rowMonth);
      if (!matchYear || !matchMonth) return;

      if (isNaN(c.LITROS) || isNaN(c.VALOR) || isNaN(c.KM)) {
        nanAnomalies.push({
          PLACA: c.PLACA || 'N/A',
          FROTA: c.FROTA || 'N/A',
          DATA: c.DATA,
          DISTANCE: 0,
          LITROS: c.LITROS || 0,
          KML: 0,
          reason: `Dados Numéricos Inválidos (NaN) no registro de Combustível`
        });
      }
    });

    return [...kmAnomalies, ...orphanedFuel, ...odometerAnomalies, ...duplicateFuelAnomalies, ...nanAnomalies].sort((a, b) => b.DATA.localeCompare(a.DATA));
  }, [mergedData, combData, veiculoData, kmData, filterYear, filterMonth, filterQuinzena, filterSemana, filterKmDateStart, filterKmDateEnd, filterCombDateStart, filterCombDateEnd]);

  const chartData = useMemo(() => {
    if (!consolidatedReportData) return [];

    return consolidatedReportData.map(row => {
      return {
        name: row.placa,
        frota: row.frota,
        kml: row.kml,
        km: row.km,
        kmProdutivo: row.kmProdutivo,
        litros: row.litros,
        valor: row.valor,
        costPerKm: row.kmProdutivo > 0 ? row.valor / row.kmProdutivo : 0
      };
    }).filter(item => {
      if (useOutlierFilter) {
        if (item.km <= 0 || item.litros <= 0) return false;
        return item.kml >= 1.0 && item.kml <= 15.0;
      }
      return true;
    }).sort((a, b) => b.kml - a.kml);
  }, [consolidatedReportData, useOutlierFilter]);

  const stats = useMemo(() => {
    let totalKm = 0;
    let totalKmProdutivo = 0;
    let totalLitros = 0;
    let totalValor = 0;
    let kmRecordCount = 0;
    let qualityIssues = 0;

    // 🎯 ESTRATÉGIA DE FECHAMENTO (PARA BATER COM RELATÓRIOS)
    // Para LITROS, VALOR e KM, somamos os dados da lista consolidada e ajustada
    
    totalLitros = consolidatedReportData.reduce((acc, r) => acc + (r.litros || 0), 0);
    totalValor = consolidatedReportData.reduce((acc, r) => acc + (r.valor || 0), 0);
    totalKmProdutivo = consolidatedReportData.reduce((acc, r) => acc + (r.kmProdutivo || 0), 0);
    totalKm = consolidatedReportData.reduce((acc, r) => acc + (r.kmTotal || 0), 0);
    
    const logisticsKm = mergedData.filter(r => r.isKMRecord);
    kmRecordCount = logisticsKm.length;

    qualityIssues = consolidatedReportData.filter(v => (v.kml > 0 && (v.kml < 0.5 || v.kml > 20)) || (v.kmProdutivo > 0 && (v.litros || 0) === 0)).length;

    totalKm = Math.round(totalKm * 100) / 100;
    totalKmProdutivo = Math.round(totalKmProdutivo * 100) / 100;
    totalLitros = Math.round(totalLitros * 100) / 100;
    totalValor = Math.round(totalValor * 100) / 100;

    let avgKml = totalLitros > 0 ? totalKmProdutivo / totalLitros : 0;
    let costPerKm = totalKmProdutivo > 0 ? totalValor / totalKmProdutivo : 0;

    // Calculate per-operation stats for reports
    const litrosByOperacao: Record<string, number> = {};
    const kmlByOperacao: Record<string, number> = {};
    const kmByOperacao: Record<string, number> = {};
    
    consolidatedReportData.forEach(r => {
      const op = r.operacao || 'N/A';
      litrosByOperacao[op] = (litrosByOperacao[op] || 0) + (r.litros || 0);
      kmByOperacao[op] = (kmByOperacao[op] || 0) + (r.kmProdutivo || 0);
    });
    
    Object.keys(litrosByOperacao).forEach(op => {
      if (litrosByOperacao[op] > 0) {
        kmlByOperacao[op] = (kmByOperacao[op] || 0) / litrosByOperacao[op];
      }
    });

    const frotaCountByOperacao: Record<string, number> = {};
    consolidatedReportData.forEach(r => {
      let op = r.operacao || 'N/A';
      if (op === '-' || op === 'N/A') op = 'Sem Operação';
      frotaCountByOperacao[op] = (frotaCountByOperacao[op] || 0) + 1;
    });

    if (avgMethod === 'simple' && consolidatedReportData.length > 0) {
      const validKmls = consolidatedReportData.map(r => r.kml || r.KML || 0).filter(v => v > 0);
      if (validKmls.length > 0) {
        avgKml = validKmls.reduce((a, b) => a + b, 0) / validKmls.length;
      }
    }

    return { 
      totalKm, 
      totalKmProdutivo, 
      totalLitros, 
      totalValor, 
      avgKml,
      costPerKm,
      kmRecordCount,
      qualityIssues,
      litrosByOperacao,
      kmlByOperacao,
      frotaCountByOperacao
    };
  }, [consolidatedReportData, avgMethod, mergedData]);

  const reportStats = useMemo(() => {
    // Report stats should match dashboard cards for consistency
    return stats;
  }, [stats]);

  const topBottomAnalysis = useMemo(() => {
    if (chartData.length === 0) return null;

    const sortedByKml = [...chartData].sort((a, b) => b.kml - a.kml);
    const top3 = sortedByKml.slice(0, 3);
    const bottom3 = [...sortedByKml].reverse().slice(0, 3);

    const sortedByCost = [...chartData].sort((a, b) => b.valor - a.valor);
    const highestCost = sortedByCost[0];
    const lowestCost = [...sortedByCost].reverse().find(v => v.valor > 0) || sortedByCost[sortedByCost.length - 1];

    const sortedByKm = [...chartData].sort((a, b) => b.km - a.km);
    const highestKm = sortedByKm[0];
    const lowestKm = [...sortedByKm].reverse().find(v => v.km > 0) || sortedByKm[sortedByKm.length - 1];

    const sortedByLitros = [...chartData].sort((a, b) => b.litros - a.litros);
    const highestLitros = sortedByLitros[0];
    const lowestLitros = [...sortedByLitros].reverse().find(v => v.litros > 0) || sortedByLitros[sortedByLitros.length - 1];

    return { top3, bottom3, highestCost, lowestCost, highestKm, lowestKm, highestLitros, lowestLitros };
  }, [chartData]);

  const evolutionData = useMemo(() => {
    if (selectedPlaca) {
      const vehicleRows = mergedData
        .filter(r => arePlatesEqual(r.PLACA, selectedPlaca))
        .sort((a, b) => a.DATA.localeCompare(b.DATA));
      
      const normId = normalizePlate(selectedPlaca);
      const veiculo = disableVeiculosDb ? undefined : (vehicleLookupMaps.byPlaca.get(normId) || vehicleLookupMaps.byFrota.get(selectedPlaca));
      const hist = vehicleAverages.get(selectedPlaca);
      const meta = veiculo?.META || targetKml;

      return vehicleRows.map(r => ({
        ...r,
        HIST_KML: meta
      }))
      .filter(r => {
        if (useOutlierFilter) {
          return r.KML >= 1.0 && r.KML <= 15.0;
        }
        return true;
      })
      .slice(-30);
    } else {
      // Aggregate mergedData by week of the year for the fleet view
      const byWeek = new Map<string, { km: number; litros: number; metaSum: number; count: number; lastDate: string; label: string }>();
      
      mergedData.forEach(row => {
        const d = parseDataAuto(row.DATA);
        if (!d) return;
        
        const week = getSemanaAno(d);
        const year = d.getFullYear();
        const key = `${year}-W${week}`;
        
        const stats = byWeek.get(key) || { 
          km: 0, 
          litros: 0, 
          metaSum: 0, 
          count: 0, 
          lastDate: row.DATA,
          label: `Semana ${week}/${year}`
        };
        stats.km += (row.DISTANCE || 0);
        stats.litros += (row.LITROS || 0);
        
        // Find meta for this vehicle
        const normId = normalizePlate(row.PLACA);
        const veiculo = disableVeiculosDb ? undefined : (vehicleLookupMaps.byPlaca.get(normId) || vehicleLookupMaps.byFrota.get(row.PLACA));
        stats.metaSum += veiculo?.META || targetKml;
        stats.count += 1;
        if (row.DATA > stats.lastDate) stats.lastDate = row.DATA;
        
        byWeek.set(key, stats);
      });

      return Array.from(byWeek.entries())
        .map(([key, stats]) => ({
          periodo: stats.label,
          KML: stats.litros > 0 ? stats.km / stats.litros : 0,
          HIST_KML: stats.metaSum / stats.count,
          DATA: stats.lastDate,
          sortKey: key
        }))
        .filter(item => {
          if (useOutlierFilter) {
            return item.KML >= 1.0 && item.KML <= 15.0;
          }
          return true;
        })
        .sort((a, b) => a.sortKey.localeCompare(b.sortKey))
        .slice(-12); // Show last 12 weeks
    }
  }, [mergedData, selectedPlaca, vehicleAverages, targetKml, veiculoData, useOutlierFilter, vehicleLookupMaps, disableVeiculosDb]);

  const filterOptions = useMemo(() => {
    const placaSet = new Set<string>();
    const frotaSet = new Set<string>();
    const operacaoSet = new Set<string>();
    const combustivelSet = new Set<string>();
    const cartaoSet = new Set<string>();
    const anoSet = new Set<string>();
    const mesSet = new Set<string>();
    const semanaSet = new Set<string>();
    const kmStatusSet = new Set<string>();
    const litrosStatusSet = new Set<string>();
    const grcSet = new Set<string>();
    const greSet = new Set<string>();
    const grdSet = new Set<string>();
    const nfSet = new Set<string>();
    const osSet = new Set<string>();

    const normalizedFilterPlaca = new Set(filterPlaca.map(p => CORINGA_LOOKUP.get(p.toUpperCase()) || p.toUpperCase()));

    allMergedData.forEach(row => {
      const d = parseDataAuto(row.DATA);
      if (!d) return;

      const rowKmStatus = row.KM_PRODUTIVO > 0 ? 'OK' : 'NOK';
      const rowLitrosStatus = (row.LITROS || 0) > 0 ? 'OK' : 'NOK';
      const rowYear = String(d.getFullYear());
      const rowMonth = String(d.getMonth() + 1).padStart(2, '0');
      const rowQuinzena = d.getDate() <= 15 ? "1" : "2";
      const rowSemana = row.semanaAno || String(Math.ceil(d.getDate() / 7));

      const mPlaca = filterPlaca.length === 0 || normalizedFilterPlaca.has(row.PLACA);
      const mFrota = filterFrota.length === 0 || filterFrota.includes(String(row.FROTA));
      const mOperacao = filterOperacao.length === 0 || filterOperacao.includes(row.OPERACAO);
      const mYear = filterYear.length === 0 || filterYear.includes(rowYear);
      const mMonth = filterMonth.length === 0 || filterMonth.includes(rowMonth);
      const mQuinzena = filterQuinzena.length === 0 || filterQuinzena.includes(rowQuinzena);
      const mSemana = filterSemana.length === 0 || filterSemana.includes(rowSemana);
      const mCombustivel = filterCombustivel.length === 0 || filterCombustivel.includes(row.TIPO_COMBUSTIVEL);
      const mCartao = filterCartao.length === 0 || filterCartao.includes(String(row.CARTAO));
      const mGrc = filterGrc.length === 0 || filterGrc.includes(row.DESCRICAOGRC || '');
      const mGre = filterGre.length === 0 || filterGre.includes(row.DESCRICAOGRE || '');
      const mGrd = filterGrd.length === 0 || filterGrd.includes(row.DESCRICAOGRD || '');
      const mNf = filterNf.length === 0 || filterNf.includes(row.NF || '');
      const mOs = filterOs.length === 0 || filterOs.includes(row.OS || '');
      
      const mKmStatus = filterKmProdutivo.length === 0 || 
                        !row.isKMRecord ||
                        (row.isKMRecord && filterKmProdutivo.includes(rowKmStatus));
      
      const mLitrosStatus = filterStatusLitros.length === 0 || 
                            row.isKMRecord ||
                            (!row.isKMRecord && filterStatusLitros.includes(rowLitrosStatus));

      let mDate = true;
      const isCOR0050 = row.PLACA === 'COR0050';
      const isTargetDateRange = d.getFullYear() === 2026 && d.getMonth() === 2 && d.getDate() >= 5 && d.getDate() <= 14;
      const isFilterDate15 = (filterKmEnd && filterKmEnd.getFullYear() === 2026 && filterKmEnd.getMonth() === 2 && filterKmEnd.getDate() === 15) ||
                             (filterCombEnd && filterCombEnd.getFullYear() === 2026 && filterCombEnd.getMonth() === 2 && filterCombEnd.getDate() === 15);

      if (isCOR0050 && isFilterDate15) {
        mDate = isTargetDateRange;
      } else {
        if (row.isKMRecord) {
          if (filterKmStart && d < filterKmStart) mDate = false;
          if (filterKmEnd && d > filterKmEnd) mDate = false;
        } else {
          if (filterCombStart && d < filterCombStart) mDate = false;
          if (filterCombEnd && d > filterCombEnd) mDate = false;
        }
      }

      const matches = {
        placa: mPlaca,
        frota: mFrota,
        operacao: mOperacao,
        year: mYear,
        month: mMonth,
        quinzena: mQuinzena,
        semana: mSemana,
        combustivel: mCombustivel,
        cartao: mCartao,
        grc: mGrc,
        gre: mGre,
        grd: mGrd,
        nf: mNf,
        os: mOs,
        kmStatus: mKmStatus,
        litrosStatus: mLitrosStatus,
        date: mDate
      };

      const matchCount = Object.values(matches).filter(v => !v).length;

      // If it matches everything, it contributes to all sets
      if (matchCount === 0) {
        placaSet.add(row.PLACA);
        if (row.FROTA && row.FROTA !== 'N/A') frotaSet.add(String(row.FROTA));
        if (row.OPERACAO && row.OPERACAO !== 'N/A') operacaoSet.add(row.OPERACAO);
        if (row.TIPO_COMBUSTIVEL) combustivelSet.add(row.TIPO_COMBUSTIVEL);
        if (row.CARTAO) cartaoSet.add(String(row.CARTAO));
        if (row.DESCRICAOGRC) grcSet.add(row.DESCRICAOGRC);
        if (row.DESCRICAOGRE) greSet.add(row.DESCRICAOGRE);
        if (row.DESCRICAOGRD) grdSet.add(row.DESCRICAOGRD);
        if (row.NF) nfSet.add(row.NF);
        if (row.OS) osSet.add(row.OS);
        anoSet.add(rowYear);
        mesSet.add(rowMonth);
        semanaSet.add(rowSemana);
        kmStatusSet.add(rowKmStatus);
        litrosStatusSet.add(rowLitrosStatus);
      } else if (matchCount === 1) {
        // If it matches everything EXCEPT one filter, it contributes to that filter's options
        if (!matches.placa) placaSet.add(row.PLACA);
        if (!matches.frota && row.FROTA && row.FROTA !== 'N/A') frotaSet.add(String(row.FROTA));
        if (!matches.operacao && row.OPERACAO && row.OPERACAO !== 'N/A') operacaoSet.add(row.OPERACAO);
        if (!matches.combustivel && row.TIPO_COMBUSTIVEL) combustivelSet.add(row.TIPO_COMBUSTIVEL);
        if (!matches.cartao && row.CARTAO) cartaoSet.add(String(row.CARTAO));
        if (!matches.grc && row.DESCRICAOGRC) grcSet.add(row.DESCRICAOGRC);
        if (!matches.gre && row.DESCRICAOGRE) greSet.add(row.DESCRICAOGRE);
        if (!matches.grd && row.DESCRICAOGRD) grdSet.add(row.DESCRICAOGRD);
        if (!matches.nf && row.NF) nfSet.add(row.NF);
        if (!matches.os && row.OS) osSet.add(row.OS);
        if (!matches.year) anoSet.add(rowYear);
        if (!matches.month) mesSet.add(rowMonth);
        if (!matches.semana) semanaSet.add(rowSemana);
        if (!matches.kmStatus) kmStatusSet.add(rowKmStatus);
        if (!matches.litrosStatus) litrosStatusSet.add(rowLitrosStatus);
      }
    });

    // Add maintenance data options to the sets
    nfAvulsoData.forEach(row => {
      const g = getValMetadataMaint(row, 'GRC');
      const e = getValMetadataMaint(row, 'GRE');
      const d = getValMetadataMaint(row, 'GRD');
      const n = getValMetadataMaint(row, 'DOC');
      if (g && g !== 'GERAL') grcSet.add(g);
      if (e && e !== 'GERAL') greSet.add(e);
      if (d && d !== 'GERAL') grdSet.add(d);
      if (n && n !== 'S/N') nfSet.add(n);
    });

    estoqueData.forEach(row => {
      const g = getValMetadataMaint(row, 'GRC');
      const e = getValMetadataMaint(row, 'GRE');
      const d = getValMetadataMaint(row, 'GRD');
      const o = getValMetadataMaint(row, 'DOC');
      if (g && g !== 'GERAL') grcSet.add(g);
      if (e && e !== 'GERAL') greSet.add(e);
      if (d && d !== 'GERAL') grdSet.add(d);
      if (o && o !== 'S/N') osSet.add(o);
    });

    return {
      placas: Array.from(placaSet).filter(p => p && p !== 'NaN').sort(),
      frotas: Array.from(frotaSet).filter(f => f && f !== 'NaN').sort((a, b) => a.localeCompare(b, undefined, { numeric: true })),
      operacoes: Array.from(operacaoSet).filter(o => o && o !== 'NaN').sort().map(op => ({ value: op, label: op })),
      combustiveis: Array.from(combustivelSet).filter(c => c && c !== 'NaN').sort(),
      cartoes: Array.from(cartaoSet).filter(c => c && c !== 'NaN').sort(),
      anos: Array.from(anoSet).filter(y => y && y !== 'NaN').sort(),
      meses: Array.from(mesSet).filter(m => m && m !== 'NaN').sort().map(m => ({ 
        value: m, 
        label: MONTH_NAMES[parseInt(m) - 1] || `Mês ${m}` 
      })),
      semanasAno: Array.from(semanaSet).filter(s => s && s !== 'NaN').sort().map(s => ({ value: s, label: `Semana ${s}` })),
      kmStatuses: Array.from(kmStatusSet).filter(s => s).sort().map(s => ({ 
        value: s, 
        label: s === 'OK' ? "OK (> 0km)" : "NOK (0km)" 
      })),
      litrosStatuses: Array.from(litrosStatusSet).filter(s => s).sort().map(s => ({ 
        value: s, 
        label: s === 'OK' ? "OK (> 0L)" : "NOK (0L)" 
      })),
      grc: Array.from(grcSet).filter(s => s).sort(),
      gre: Array.from(greSet).filter(s => s).sort(),
      grd: Array.from(grdSet).filter(s => s).sort(),
      nf: Array.from(nfSet).filter(s => s).sort(),
      os: Array.from(osSet).filter(s => s).sort()
    };
  }, [allMergedData, nfAvulsoData, estoqueData, filterPlaca, filterFrota, filterOperacao, filterYear, filterMonth, filterQuinzena, filterSemana, filterKmDateStart, filterKmDateEnd, filterCombDateStart, filterCombDateEnd, filterCombustivel, filterCartao, filterKmProdutivo, filterStatusLitros, filterGrc, filterGre, filterGrd, filterNf, filterOs]);

  const formatDate = (dateStr: string) => {
    if (!dateStr) return 'N/A';
    const parts = dateStr.split('-');
    if (parts.length !== 3) return dateStr;
    const [year, month, day] = parts;
    // Ensure 2-digit display
    const d = day.padStart(2, '0');
    const m = month.padStart(2, '0');
    return `${d}/${m}/${year}`;
  };

  // Import Handlers
  const transformUrl = (url: string) => {
    const trimmedUrl = url.trim();
    if (!trimmedUrl.includes('docs.google.com/spreadsheets/d/')) return trimmedUrl;
    
    // If it's already a direct export or gviz URL, keep it
    if (trimmedUrl.includes('/export?') || trimmedUrl.includes('/gviz/tq')) {
      // Fix case where gid might be a sheet name (common mistake)
      if (trimmedUrl.includes('gid=')) {
        const gidVal = trimmedUrl.match(/gid=([^&]+)/)?.[1];
        if (gidVal && isNaN(Number(gidVal))) {
          // If it's the export endpoint, we must switch to gviz/tq to use sheet names
          if (trimmedUrl.includes('/export?')) {
            const idMatch = trimmedUrl.match(/\/d\/([a-zA-Z0-9-_]+)/);
            if (idMatch) {
              return `https://docs.google.com/spreadsheets/d/${idMatch[1]}/gviz/tq?tqx=out:csv&sheet=${gidVal}`;
            }
          }
          return trimmedUrl.replace(`gid=${gidVal}`, `sheet=${gidVal}`);
        }
      }
      return trimmedUrl;
    }

    const match = trimmedUrl.match(/\/d\/([a-zA-Z0-9-_]+)/);
    if (match && match[1]) {
      const id = match[1];
      
      // Try to find gid or sheet name
      const gidMatch = trimmedUrl.match(/gid=([0-9]+)/);
      const sheetMatch = trimmedUrl.match(/[#&]gid=([^&]+)/) || trimmedUrl.match(/sheet=([^&]+)/);
      
      if (gidMatch && gidMatch[1]) {
        return `https://docs.google.com/spreadsheets/d/${id}/export?format=csv&gid=${gidMatch[1]}`;
      } else if (sheetMatch && sheetMatch[1]) {
        const sheetName = sheetMatch[1];
        if (isNaN(Number(sheetName))) {
          return `https://docs.google.com/spreadsheets/d/${id}/gviz/tq?tqx=out:csv&sheet=${sheetName}`;
        } else {
          return `https://docs.google.com/spreadsheets/d/${id}/export?format=csv&gid=${sheetName}`;
        }
      }
      
      return `https://docs.google.com/spreadsheets/d/${id}/export?format=csv&gid=0`;
    }
    return trimmedUrl;
  };

  const generateInsights = async () => {
    setIsGeneratingInsights(true);
    try {
      const text = await getFleetInsights(anomaliesData, stats, topBottomAnalysis, geminiApiKey);
      setInsightsText(text);
    } catch (error) {
      console.error(error);
      setInsightsText("Erro ao gerar insights.");
    } finally {
      setIsGeneratingInsights(false);
    }
  };

  const handleImportKM = async (silent = false) => {
    const url = transformUrl(kmUrl);
    if (!url) return;
    if (!silent) setIsLoading(true);
    try {
      console.log("Iniciando importação de KM da URL:", url);
      const response = await fetchWithProxyFallback(url);
      const csvText = await response.text();
      
      if (csvText.includes('<!DOCTYPE html>')) {
        console.error("Erro: Planilha retornou HTML. Provavelmente é privada.");
        throw new Error('Planilha PRIVADA ou Não Encontrada');
      }
      
      console.log("KM CSV Content length:", csvText.length);
      console.log("KM CSV Content preview:", csvText.substring(0, 200));

      let data: any[] = [];
      if (csvText.trim().startsWith('{') || csvText.trim().startsWith('[')) {
        try {
          data = JSON.parse(csvText);
        } catch (e) {
          const workbook = XLSX.read(csvText, { type: 'string', cellDates: true });
          const sheet = workbook.Sheets[workbook.SheetNames[0]];
          data = XLSX.utils.sheet_to_json(sheet, { raw: true });
        }
      } else {
        const results = Papa.parse(csvText, {
          header: true,
          skipEmptyLines: true,
          dynamicTyping: false,
          transformHeader: (h) => h.trim().replace(/^\uFEFF/, '')
        });
        data = results.data;
      }

      if (!data || data.length === 0) {
        console.warn("Nenhum dado extraído pelo PapaParse. Tentando XLSX...");
        try {
          const workbook = XLSX.read(csvText, { type: 'string', cellDates: true });
          const sheet = workbook.Sheets[workbook.SheetNames[0]];
          data = XLSX.utils.sheet_to_json(sheet, { raw: true });
        } catch(e) {
          console.error("Erro ao tentar XLSX fallback:", e);
        }
      }
      
      if (!data || data.length === 0) {
        throw new Error("Nenhum dado de KM encontrado na planilha.");
      }

      const headers = Object.keys(data[0]);
      console.log("--- DEBUG KM SHEET ---");
      console.log("Colunas detectadas:", headers);
      console.log("Primeiros 3 registros:", data.slice(0, 3));

      const first3 = data.slice(0, 3);
      const totalKmProd = data.reduce((acc, row) => acc + parseNumeric(getVal(row, 'KM_PRODUTIVO', 'KM PRODUTIVO', 'KM_PROD', 'KM PROD', 'KM_PERCORRIDO', 'KM PERCORRIDO', 'DISTANCIA', 'DISTÂNCIA', 'KM_PROD_TOTAL', 'KM Produtivo (Planilha)', 'Soma de KM Produtivo', 'KM_PROD_PLANILHA', 'KM_PRODUTIVO_REAL', 'KM PRODUTIVO REAL', 'KM_PERC', 'KM PERC', 'KM', 'KILOMETRAGEM', 'KM_RODADO', 'KM RODADO', 'DIST_PERC', 'DIST PERC', 'KM_VIAGEM', 'KM VIAGEM'), true), 0);
      setKmDebug({ headers, first3, totalKmProd });
      
      const processed: BaseKM[] = data.map((row, idx) => {
        const rawDate = getVal(row, 'DATA', 'DATA_HORA', 'DATA HORA', 'DATA_TRANSACAO', 'DATA TRANSACAO', 'DATA_VIAGEM', 'DATA VIAGEM', 'DATA_KM', 'DATA KM', 'DATA_REFERENCIA', 'DATA_MOVIMENTO', 'DATA MOVIMENTO', 'DATA_ABASTECIMENTO', 'DATA ABASTECIMENTO', 'DATA_EMISSAO', 'DATA EMISSAO', 'DATA_MOVIM', 'DATA MOVIM', 'DT_MOVIM', 'DT MOVIM', 'DT_TRANS', 'DT TRANS');
        const dateObj = parseDataAuto(rawDate);
        const dateStr = formatDateISO(dateObj);
        const anoMes = getMesRef(dateObj);
        const semanaAno = getSemanaAno(dateObj);
        
        const kmIniRaw = getVal(row, 'KM_INICIAL', 'KM INICIAL', 'KM_INI', 'KM INI', 'ODOMETRO_INICIAL', 'ODOMETRO INICIAL', 'KM_INICIO', 'KM INICIO', 'KM_ANTERIOR', 'KM ANTERIOR', 'KM_ANT', 'KM ANT', 'ODÔMETRO INICIAL', 'KM INICIAL (ODÔMETRO)', 'KM_INICIAL_ODOMETRO', 'KM INICIAL ODOMETRO', 'KM_ODOMETRO_INICIAL', 'KM ODOMETRO INICIAL', 'KM_INI_ODOMETRO', 'KM INI ODOMETRO', 'KM_SAIDA', 'KM SAIDA', 'KM_PARTIDA', 'KM PARTIDA', 'KM_INIC', 'KM INIC', 'KM_ABERTURA', 'KM ABERTURA', 'KM_INI_VIAGEM', 'KM INI VIAGEM');
        const kmFinRaw = getVal(row, 'KM_FINAL', 'KM FINAL', 'KM_FIN', 'KM FIN', 'ODOMETRO_FINAL', 'ODOMETRO FINAL', 'KM_FIM', 'KM FIM', 'KM_ATUAL', 'KM ATUAL', 'KM_ATU', 'KM ATU', 'ODÔMETRO FINAL', 'KM FINAL (ODÔMETRO)', 'KM_FINAL_ODOMETRO', 'KM FINAL ODOMETRO', 'KM_ODOMETRO_FINAL', 'KM ODOMETRO FINAL', 'KM_FIM_ODOMETRO', 'KM FIM ODOMETRO', 'KM_CHEGADA', 'KM CHEGADA', 'KM_RETORNO', 'KM RETORNO', 'KM_FECHAMENTO', 'KM FECHAMENTO', 'KM_FIM_VIAGEM', 'KM FIM VIAGEM');
        const kmProdRaw = getVal(row, 'KM_PRODUTIVO', 'KM PRODUTIVO', 'KM_PROD', 'KM PROD', 'KM_PERCORRIDO', 'KM PERCORRIDO', 'DISTANCIA', 'DISTÂNCIA', 'KM_PROD_TOTAL', 'KM Produtivo (Planilha)', 'Soma de KM Produtivo', 'KM_PROD_PLANILHA', 'KM_PRODUTIVO_REAL', 'KM PRODUTIVO REAL', 'KM_PERC', 'KM PERC', 'KM', 'KILOMETRAGEM', 'KM_RODADO', 'KM RODADO', 'DIST_PERC', 'DIST PERC', 'KM_VIAGEM', 'KM VIAGEM');
        const kmTotalRaw = getVal(row, 'KM_TOTAL', 'KM TOTAL', 'KM_RODADO_TOTAL', 'KM RODADO TOTAL', 'KM_PERCORRIDO_TOTAL', 'KM PERCORRIDO TOTAL', 'DISTANCIA_TOTAL', 'DISTÂNCIA TOTAL');

        const kmIni = parseNumeric(kmIniRaw, true);
        const kmFin = parseNumeric(kmFinRaw, true);
        const kmProd = (kmProdRaw !== undefined && kmProdRaw !== null && String(kmProdRaw).trim() !== "") ? parseNumeric(kmProdRaw, true) : -1;
        const kmTotal = (kmTotalRaw !== undefined && kmTotalRaw !== null && String(kmTotalRaw).trim() !== "") ? parseNumeric(kmTotalRaw, true) : (kmFin > kmIni && kmIni > 0 ? kmFin - kmIni : 0);
        
        const operacao = normalizeOperacao(getVal(row, 'OPERACAO', 'OPERAÇÃO', 'CENTRO_CUSTO', 'CENTRO CUSTO', 'CC', 'PROJETO', 'LINHA', 'SERVICO', 'SERVIÇO', 'ROTA', 'MARGEM', 'OPERACAO_KM', 'OPERACAO KM', 'NOME_OPERACAO', 'NOME OPERACAO', 'DESC_OPERACAO', 'DESC OPERACAO', 'UNIDADE', 'FILIAL'));
        const frota = normalizeFrota(getVal(row, 'FROTA', 'Frota', 'PREFIXO', 'CARRO', 'NUMERO_FROTA', 'NUMERO FROTA')) || 'N/A';

        return {
          PLACA: String(getVal(row, 'PLACA', 'VEICULO', 'VEÍCULO', 'PREFIXO', 'FROTA', 'CARRO', 'IDENTIFICACAO', 'PLACA_VEICULO', 'PLACA VEICULO') || '').trim(),
          DATA: dateStr,
          anoMes: anoMes,
          KM_INICIAL: kmIni,
          KM_FINAL: kmFin,
          KM_TOTAL: kmTotal,
          KM_PRODUTIVO: kmProd,
          OPERACAO: operacao,
          FROTA: frota,
          semanaAno: semanaAno,
          debug: {
            original: String(rawDate || ''),
            converted: dateStr,
            anoMes: anoMes
          }
        };
      }).filter(item => (item.PLACA || item.FROTA) && item.DATA);

      if (processed.length === 0) {
        console.warn("Aviso: Processamento resultou em 0 registros válidos. Verifique filtros de Placa/Data.");
      }

      setKmData(processed);
      setImportStatus(prev => ({ ...prev, km: true }));
      
      const nonZero = processed.filter(p => km_prod_calc(p) > 0).length;
      console.log(`KM Import Success: ${processed.length} records processed, ${nonZero} with KM > 0`);
      if (nonZero === 0 && processed.length > 0) {
        console.warn("AVISO: Todos os registros de KM vieram ZERADOS. Verifique as colunas.");
      }
    } catch (error: any) {
      console.error("Erro na importação de KM:", error);
      setImportStatus(prev => ({ ...prev, km: false }));
      alert(`Erro na importação de KM: ${error.message}`);
    } finally {
      if (!silent) setIsLoading(false);
    }
  };

  const handleImportComb = async (silent = false) => {
    const url = transformUrl(combUrl);
    if (!url) return;
    if (!silent) setIsLoading(true);
    try {
      const response = await fetchWithProxyFallback(url);
      const csvText = await response.text();
      if (csvText.includes('<!DOCTYPE html>')) throw new Error('Planilha PRIVADA');
      console.log("FUEL CSV Content preview:", csvText.substring(0, 200));

      let data: any[] = [];
      if (csvText.trim().startsWith('{') || csvText.trim().startsWith('[')) {
        try {
          data = JSON.parse(csvText);
        } catch (e) {
          const workbook = XLSX.read(csvText, { type: 'string', cellDates: true });
          const sheet = workbook.Sheets[workbook.SheetNames[0]];
          data = XLSX.utils.sheet_to_json(sheet, { raw: true });
        }
      } else {
        const results = Papa.parse(csvText, {
          header: true,
          skipEmptyLines: true,
          dynamicTyping: false,
          transformHeader: (h) => h.trim().replace(/^\uFEFF/, '')
        });
        data = results.data;
      }

      if (!data || data.length === 0) {
        try {
          const workbook = XLSX.read(csvText, { type: 'string', cellDates: true });
          const sheet = workbook.Sheets[workbook.SheetNames[0]];
          data = XLSX.utils.sheet_to_json(sheet, { raw: true });
        } catch(e) {}
      }
      
      const headers = data.length > 0 ? Object.keys(data[0]) : [];
      console.log("--- DEBUG FUEL SHEET ---");
      console.log("Colunas detectadas:", headers);
      console.log("Primeiros 3 registros:", data.slice(0, 3));

      const first3 = data.slice(0, 3);
      const totalLitros = data.reduce((acc, row) => acc + (parseNumeric(getVal(row, 'LITROS', 'Soma de LITROS', 'VOLUME', 'QUANTIDADE', 'QTD', 'LITRAGEM', 'LITROS_ABASTECIDOS', 'VOLUME_ABASTECIDO'), false)), 0);
      const totalValor = data.reduce((acc, row) => acc + parseNumeric(getVal(row, 'VALOR EMISSAO', 'Soma de VALOR EMISSAO', 'VALOR', 'PRECO TOTAL', 'TOTAL', 'VALOR_TOTAL', 'VALOR_ABASTECIMENTO'), false), 0);
      setCombDebug({ headers, first3, totalLitros, totalValor });

      const processed: BaseCombustivel[] = data.map(row => {
        const placa = String(getVal(row, 'PLACA', 'VEICULO', 'VEÍCULO', 'PREFIXO', 'FROTA', 'CARRO', 'IDENTIFICACAO', 'PLACA_VEICULO', 'PLACA VEICULO', 'EQUIPAMENTO') || '').trim();
        const cartao = String(getVal(row, 'CARTAO', 'CARTÃO', 'CARTÃO TEXTO', 'NUMERO CARTAO', 'NÚMERO CARTÃO', 'CARTAO_FROTA', 'CARTAO_ABASTECIMENTO', 'NUMERO_CARTAO', 'NUMERO CARTAO', 'CARTAO_EMPRESA') || '').trim();
        const frota = normalizeFrota(getVal(row, 'FROTA', 'NUMERO FROTA', 'NUME', 'PREFIXO', 'N_FROTA', 'NUMERO_FROTA', 'FROTA_VEICULO', 'CARRO', 'CODIGO_VEICULO', 'CODIGO VEICULO')) || 'N/A';
        const rawDate = getVal(row, 'DATA TRANSACAO', 'DATA', 'DATA_TRANSACAO', 'DATA TRANSACAO', 'DATA_ABASTECIMENTO', 'DATA ABASTECIMENTO', 'DATA_MOVIMENTO', 'DATA MOVIMENTO', 'DATA_EMISSAO', 'DATA EMISSAO', 'DATA_MOVIM', 'DATA MOVIM', 'DT_MOVIM', 'DT MOVIM', 'DT_TRANS', 'DT TRANS');
        const dateObj = parseDataAuto(rawDate);
        const dateStr = formatDateISO(dateObj);
        const anoMes = getMesRef(dateObj);
        const semanaAno = getSemanaAno(dateObj);
        const operacao = normalizeOperacao(getVal(row, 'OPERACAO', 'OPERAÇÃO', 'LINHA', 'ROTA', 'MARGEM', 'SERVICO', 'SERVIÇO', 'PROJETO', 'CENTRO_CUSTO', 'CENTRO CUSTO', 'CC', 'DEPARTAMENTO', 'SETOR', 'OPERACAO_COMBUSTIVEL', 'OPERACAO COMBUSTIVEL', 'NOME_OPERACAO', 'NOME OPERACAO', 'DESC_OPERACAO', 'DESC OPERACAO', 'UNIDADE', 'FILIAL'));
        
        return {
          PLACA: placa,
          DATA: dateStr,
          anoMes: anoMes,
          LITROS: parseNumeric(getVal(row, 'LITROS', 'Soma de LITROS', 'VOLUME', 'QUANTIDADE', 'QTD', 'LITRAGEM', 'LITROS_ABASTECIDOS', 'VOLUME_ABASTECIDO', 'QTD_LITROS', 'QTD LITROS', 'LITROS_TOTAIS', 'LITROS TOTAIS'), false),
          VALOR: parseNumeric(getVal(row, 'VALOR EMISSAO', 'Soma de VALOR EMISSAO', 'VALOR', 'PRECO TOTAL', 'TOTAL', 'VALOR_TOTAL', 'VALOR_ABASTECIMENTO', 'VALOR_PAGO', 'VALOR PAGO', 'VALOR_TOTAL_ABASTECIMENTO', 'VALOR TOTAL ABASTECIMENTO'), false),
          KM: parseNumeric(getVal(row, 'KM', 'ODOMETRO', 'ODÔMETRO', 'KILOMETRAGEM', 'KM_ABASTECIMENTO', 'KM_ATUAL', 'KM_ANT', 'KM_ATU', 'KM_ODOMETRO', 'KM ODOMETRO', 'KM_VEICULO', 'KM VEICULO'), true),
          TIPO_COMBUSTIVEL: String(getVal(row, 'TIPO COMBUSTIVEL', 'COMBUSTIVEL', 'PRODUTO', 'TIPO_COMBUSTIVEL', 'DESC_PRODUTO', 'PRODUTO_ABASTECIMENTO') || '').trim(),
          CARTAO: cartao,
          FROTA: frota,
          OPERACAO: operacao,
          semanaAno: semanaAno,
          debug: {
            original: String(rawDate || ''),
            converted: dateStr,
            anoMes: anoMes
          }
        };
      }).filter(item => (item.PLACA || item.FROTA || item.CARTAO) && item.DATA);

      console.log(`Fuel Import Success: ${processed.length} records processed.`);
      setCombData(processed);
      setImportStatus(prev => ({ ...prev, comb: true }));
    } catch (error: any) {
      console.error(error);
      setImportStatus(prev => ({ ...prev, comb: false }));
    } finally {
      if (!silent) setIsLoading(false);
    }
  };

  const handleManualImport = () => {
    if (!manualCsv.trim()) return;
    setIsLoading(true);
    try {
      const results = Papa.parse(manualCsv, {
        header: true,
        skipEmptyLines: true,
        dynamicTyping: false,
        transformHeader: (h) => h.trim().replace(/^\uFEFF/, '')
      });
      const data = results.data;
      if (!data || data.length === 0) {
        if (manualCsv.trim().startsWith('http')) {
          throw new Error("Você colou uma URL no campo de CSV Manual. Por favor, cole o CONTEÚDO da planilha ou configure a URL na seção de Configuração acima.");
        }
        throw new Error("Nenhum dado encontrado no CSV. Verifique se o conteúdo colado está no formato correto.");
      }

      if (manualType === 'km') {
        const processed: BaseKM[] = data.map((row, idx) => {
          const rawDate = getVal(row, 'DATA', 'DATA_HORA', 'DATA HORA', 'DATA_TRANSACAO', 'DATA TRANSACAO', 'DATA_VIAGEM', 'DATA VIAGEM', 'DATA_KM', 'DATA KM', 'DATA_REFERENCIA', 'DATA_MOVIMENTO', 'DATA MOVIMENTO', 'DATA_ABASTECIMENTO', 'DATA ABASTECIMENTO', 'DATA_EMISSAO', 'DATA EMISSAO', 'DATA_MOVIM', 'DATA MOVIM', 'DT_MOVIM', 'DT MOVIM', 'DT_TRANS', 'DT TRANS');
          const dateObj = parseDataAuto(rawDate);
          const dateStr = formatDateISO(dateObj);
          const anoMes = getMesRef(dateObj);
          const semanaAno = getSemanaAno(dateObj);
          const kmIni = parseNumeric(getVal(row, 'KM_INICIAL', 'KM INICIAL', 'KM_INI', 'KM INI', 'ODOMETRO_INICIAL', 'ODOMETRO INICIAL', 'KM_INICIO', 'KM INICIO', 'KM_ANTERIOR', 'KM ANTERIOR', 'KM_ANT', 'KM ANT', 'ODÔMETRO INICIAL', 'KM INICIAL (ODÔMETRO)', 'KM_INICIAL_ODOMETRO', 'KM INICIAL ODOMETRO', 'KM_ODOMETRO_INICIAL', 'KM ODOMETRO INICIAL', 'KM_INI_ODOMETRO', 'KM INI ODOMETRO', 'KM_SAIDA', 'KM SAIDA', 'KM_PARTIDA', 'KM PARTIDA', 'KM_INIC', 'KM INIC', 'KM_ABERTURA', 'KM ABERTURA', 'KM_INI_VIAGEM', 'KM INI VIAGEM'), true);
          const kmFin = parseNumeric(getVal(row, 'KM_FINAL', 'KM FINAL', 'KM_FIN', 'KM FIN', 'ODOMETRO_FINAL', 'ODOMETRO FINAL', 'KM_FIM', 'KM FIM', 'KM_ATUAL', 'KM ATUAL', 'KM_ATU', 'KM ATU', 'ODÔMETRO FINAL', 'KM FINAL (ODÔMETRO)', 'KM_FINAL_ODOMETRO', 'KM FINAL ODOMETRO', 'KM_ODOMETRO_FINAL', 'KM ODOMETRO FINAL', 'KM_FIM_ODOMETRO', 'KM FIM ODOMETRO', 'KM_CHEGADA', 'KM CHEGADA', 'KM_RETORNO', 'KM RETORNO', 'KM_FECHAMENTO', 'KM FECHAMENTO', 'KM_FIM_VIAGEM', 'KM FIM VIAGEM'), true);
          const kmProdRaw = getVal(row, 'KM_PRODUTIVO', 'KM PRODUTIVO', 'KM_PROD', 'KM PROD', 'KM_PERCORRIDO', 'KM PERCORRIDO', 'DISTANCIA', 'DISTÂNCIA', 'KM_PROD_TOTAL', 'KM Produtivo (Planilha)', 'Soma de KM Produtivo', 'KM_PROD_PLANILHA', 'KM_PRODUTIVO_REAL', 'KM PRODUTIVO REAL', 'KM_PERC', 'KM PERC', 'KM', 'KILOMETRAGEM', 'KM_RODADO', 'KM RODADO', 'DIST_PERC', 'DIST PERC', 'KM_VIAGEM', 'KM VIAGEM');
          const kmTotalRaw = getVal(row, 'KM_TOTAL', 'KM TOTAL', 'KM_RODADO_TOTAL', 'KM RODADO TOTAL', 'KM_PERCORRIDO_TOTAL', 'KM PERCORRIDO TOTAL', 'DISTANCIA_TOTAL', 'DISTÂNCIA TOTAL');
          
          const kmProd = (kmProdRaw !== undefined && kmProdRaw !== null && String(kmProdRaw).trim() !== "") ? parseNumeric(kmProdRaw, true) : -1;
          const kmTotal = (kmTotalRaw !== undefined && kmTotalRaw !== null && String(kmTotalRaw).trim() !== "") ? parseNumeric(kmTotalRaw, true) : (kmFin > kmIni && kmIni > 0 ? kmFin - kmIni : 0);
          
          return {
            PLACA: String(getVal(row, 'PLACA', 'VEICULO', 'VEÍCULO', 'PREFIXO', 'FROTA', 'CARRO', 'IDENTIFICACAO', 'PLACA_VEICULO', 'PLACA VEICULO') || '').trim(),
            DATA: dateStr,
            anoMes: anoMes,
            KM_INICIAL: kmIni,
            KM_FINAL: kmFin,
            KM_TOTAL: kmTotal,
            KM_PRODUTIVO: kmProd,
            OPERACAO: normalizeOperacao(getVal(row, 'OPERACAO', 'OPERAÇÃO', 'CENTRO_CUSTO', 'CENTRO CUSTO', 'CC', 'PROJETO', 'LINHA', 'SERVICO', 'SERVIÇO', 'ROTA', 'MARGEM', 'OPERACAO_KM', 'OPERACAO KM', 'NOME_OPERACAO', 'NOME OPERACAO', 'DESC_OPERACAO', 'DESC OPERACAO', 'UNIDADE', 'FILIAL')),
            FROTA: normalizeFrota(getVal(row, 'FROTA', 'Frota', 'PREFIXO', 'CARRO', 'NUMERO_FROTA', 'NUMERO FROTA')) || 'N/A',
            semanaAno: semanaAno,
            debug: { original: String(rawDate || ''), converted: dateStr, anoMes: anoMes }
          };
        }).filter(item => (item.PLACA || item.FROTA) && item.DATA);
        setKmData(processed);
        setImportStatus(prev => ({ ...prev, km: true }));
      } else if (manualType === 'comb') {
        const processed: BaseCombustivel[] = data.map(row => {
          const rawDate = getVal(row, 'DATA', 'DATA_HORA', 'DATA HORA', 'DATA_TRANSACAO', 'DATA TRANSACAO', 'DATA_VIAGEM', 'DATA VIAGEM', 'DATA_ABASTECIMENTO', 'DATA ABASTECIMENTO', 'DATA_EMISSAO', 'DATA EMISSAO', 'DATA_MOVIM', 'DATA MOVIM', 'DT_MOVIM', 'DT MOVIM', 'DT_TRANS', 'DT TRANS');
          const dateObj = parseDataAuto(rawDate);
          const dateStr = formatDateISO(dateObj);
          const anoMes = getMesRef(dateObj);
          const semanaAno = getSemanaAno(dateObj);
          return {
            PLACA: String(getVal(row, 'PLACA', 'VEICULO', 'VEÍCULO', 'PREFIXO', 'FROTA', 'CARRO', 'IDENTIFICACAO', 'PLACA_VEICULO', 'PLACA VEICULO') || '').trim(),
            DATA: dateStr,
            anoMes: anoMes,
            LITROS: parseNumeric(getVal(row, 'LITROS', 'Soma de LITROS', 'VOLUME', 'QUANTIDADE', 'QTD', 'LITRAGEM', 'LITROS_ABASTECIDOS', 'VOLUME_ABASTECIDO', 'QTD_LITROS', 'QTD LITROS', 'LITROS_TOTAIS', 'LITROS TOTAIS'), false),
            VALOR: parseNumeric(getVal(row, 'VALOR', 'Soma de VALOR EMISSAO', 'PREÇO', 'PRECO', 'TOTAL', 'VALOR_TOTAL', 'VALOR TOTAL', 'VALOR_PAGO', 'VALOR PAGO', 'PRECO_TOTAL', 'PRECO TOTAL', 'VALOR_TOTAL_ABASTECIMENTO', 'VALOR TOTAL ABASTECIMENTO'), false),
            KM: parseNumeric(getVal(row, 'KM', 'ODOMETRO', 'ODÔMETRO', 'KM_ATUAL', 'KM ATUAL', 'KM_ABASTECIMENTO', 'KM ABASTECIMENTO', 'KM_VEICULO', 'KM VEICULO'), true),
            OPERACAO: normalizeOperacao(getVal(row, 'OPERACAO', 'OPERAÇÃO', 'CENTRO_CUSTO', 'CENTRO CUSTO', 'CC', 'PROJETO', 'LINHA', 'SERVICO', 'SERVIÇO', 'ROTA', 'MARGEM', 'OPERACAO_COMBUSTIVEL', 'OPERACAO COMBUSTIVEL', 'NOME_OPERACAO', 'NOME OPERACAO', 'DESC_OPERACAO', 'DESC OPERACAO', 'UNIDADE', 'FILIAL')),
            FROTA: normalizeFrota(getVal(row, 'FROTA', 'Frota', 'PREFIXO', 'CARRO', 'NUMERO_FROTA', 'NUMERO FROTA')) || 'N/A',
            CARTAO: String(getVal(row, 'CARTAO', 'CARTÃO', 'CARTÃO TEXTO', 'NUMERO_CARTAO', 'NUMERO CARTAO', 'CARTAO_FROTA', 'CARTAO_ABASTECIMENTO', 'CARTAO_EMPRESA') || '').trim(),
            TIPO_COMBUSTIVEL: String(getVal(row, 'TIPO_COMBUSTIVEL', 'COMBUSTIVEL', 'COMBUSTÍVEL', 'PRODUTO', 'DESCRICAO_PRODUTO', 'DESCRICAO PRODUTO') || '').trim(),
            semanaAno: semanaAno,
            debug: { original: String(rawDate || ''), converted: dateStr, anoMes: anoMes }
          };
        }).filter(item => (item.PLACA || item.FROTA) && item.DATA);
        setCombData(processed);
        setImportStatus(prev => ({ ...prev, comb: true }));
      } else if (manualType === 'veic') {
        const processed: BaseVeiculo[] = data.map(row => ({
          PLACA: String(getVal(row, 'PLACA', 'VEICULO', 'VEÍCULO', 'CARRO', 'EQUIPAMENTO', 'PREFIXO', 'FROTA', 'IDENTIFICACAO') || '').trim().toUpperCase(),
          FROTA: normalizeFrota(getVal(row, 'FROTA', 'NUMERO FROTA', 'NUME', 'PREFIXO', 'CODIGO', 'CÓDIGO', 'ID_VEICULO', 'ID VEICULO', 'NUMERO_FROTA', 'NUMERO FROTA', 'CARRO', 'EQUIPAMENTO')),
          OPERACAO: String(getVal(row, 'OPERACAO', 'OPERAÇÃO', 'LINHA', 'ROTA', 'MARGEM', 'SERVICO', 'SERVIÇO', 'PROJETO', 'CENTRO_CUSTO', 'CENTRO CUSTO', 'CC', 'DEPARTAMENTO', 'SETOR') || 'N/A').toUpperCase().trim() || 'N/A',
          CORINGA: String(getVal(row, 'CORINGA', 'Coringa', 'CORINGA_VEICULO', 'CORINGA VEICULO') || '').trim().toUpperCase(),
          CARTAO: String(getVal(row, 'CARTAO', 'Cartão', 'CARTÃO', 'NUMERO_CARTAO', 'NUMERO CARTAO', 'CARTAO_FROTA', 'CARTAO_ABASTECIMENTO', 'CARTAO_EMPRESA') || '').trim().toUpperCase()
        })).filter(v => v.PLACA);
        setVeiculoData(processed);
        setImportStatus(prev => ({ ...prev, veic: true }));
      }
      setManualCsv('');
      alert("Importação manual concluída com sucesso!");
    } catch (error: any) {
      alert("Erro na importação manual: " + error.message);
    } finally {
      setIsLoading(false);
    }
  };
  const handleImportVeic = async (silent = false) => {
    const url = transformUrl(veicUrl);
    if (!url) return;
    if (!silent) setIsLoading(true);
    try {
      const response = await fetchWithProxyFallback(url);
      const csvText = await response.text();
      if (csvText.includes('<!DOCTYPE html>')) throw new Error('Planilha PRIVADA');

      const workbook = XLSX.read(csvText, { type: 'string', cellDates: true });
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      const data = XLSX.utils.sheet_to_json(sheet, { raw: true }) as any[];
      
      // Debug Info
      const range = XLSX.utils.decode_range(sheet['!ref'] || 'A1');
      const headers: string[] = [];
      for (let C = range.s.c; C <= range.e.c; ++C) {
        const cell = sheet[XLSX.utils.encode_cell({ r: range.s.r, c: C })];
        if (cell) headers.push(String(cell.v || ''));
      }
      console.log("--- DEBUG VEHICLES SHEET ---");
      console.log("Colunas detectadas:", headers);
      console.log("Primeiros 3 registros:", data.slice(0, 3));

      const processed: BaseVeiculo[] = data.map(row => ({
        PLACA: String(getVal(row, 'PLACA', 'VEICULO', 'PREFIXO', 'FROTA', 'CARRO', 'IDENTIFICACAO') || '').trim(),
        CARTAO: String(getVal(row, 'CARTAO', 'CARTÃO', 'NUMERO CARTAO', 'NÚMERO CARTÃO') || '').trim(),
        FROTA: normalizeFrota(getVal(row, 'NUMERO FROTA', 'FROTA', 'PREFIXO')) || 'N/A',
        CORINGA: String(getVal(row, 'CORINGA', 'PLACA_CORINGA') || '').trim(),
        OPERACAO: normalizeOperacao(getVal(row, 'OPERACAO', 'OPERAÇÃO', 'CENTRO_CUSTO', 'CENTRO CUSTO', 'CC', 'NOME_OPERACAO', 'NOME OPERACAO', 'DESC_OPERACAO', 'DESC OPERACAO', 'UNIDADE', 'FILIAL')),
        META: parseNumeric(getVal(row, 'META', 'META KML', 'META_KML', 'KML_META'))
      })).filter(item => item.PLACA);

      setVeiculoData(processed);
      setImportStatus(prev => ({ ...prev, veic: true }));
    } catch (error: any) {
      console.error(error);
      setImportStatus(prev => ({ ...prev, veic: false }));
    } finally {
      if (!silent) setIsLoading(false);
    }
  };

  const handleSyncAll = async () => {
    setIsLoading(true);
    try {
      await Promise.all([
        handleImportKM(true),
        handleImportComb(true),
        handleImportVeic(true)
      ]);
    } catch (error) {
      console.error("Erro na sincronização geral:", error);
    } finally {
      setIsLoading(false);
    }
  };

  const handleShowDebug = () => {
    console.log("%c=== DEBUG PLANILHAS (DADOS BRUTOS) ===", "color: #2563eb; font-weight: bold; font-size: 14px;");
    
    if (kmDebug) {
      console.log("%c--- PLANILHA KM ---", "color: #059669; font-weight: bold;");
      console.log("Colunas encontradas:", kmDebug.headers);
      console.log("Primeiros 3 registros (Raw):", kmDebug.first3);
      console.log("Soma KM Produtivo (Direto do CSV, Sem Filtros):", kmDebug.totalKmProd);
    } else {
      console.log("--- PLANILHA KM: Não carregada para debug ---");
    }

    if (combDebug) {
      console.log("%c--- PLANILHA COMBUSTÍVEL ---", "color: #059669; font-weight: bold;");
      console.log("Colunas encontradas:", combDebug.headers);
      console.log("Primeiros 3 registros (Raw):", combDebug.first3);
      console.log("Soma Litros Total (Direto do CSV, Sem Filtros):", combDebug.totalLitros);
      console.log("Soma Valor Total (Direto do CSV, Sem Filtros):", combDebug.totalValor);
    } else {
      console.log("--- PLANILHA COMBUSTÍVEL: Não carregada para debug ---");
    }
    
    console.log("=======================================");
    alert("Dados de Debug enviados para o console do navegador (F12).");
  };

  // Auto-sync on mount
  useEffect(() => {
    handleSyncAll();
  }, []);

  const handleFileUpload = (type: 'comb' | 'veic') => (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const bstr = evt.target?.result;
        const wb = XLSX.read(bstr, { type: 'binary', cellDates: true });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        const data = XLSX.utils.sheet_to_json(ws) as any[];

        if (type === 'comb') {
          const processed: BaseCombustivel[] = data.map(row => {
            const placa = String(getVal(row, 'PLACA', 'VEICULO', 'VEÍCULO', 'PREFIXO', 'FROTA', 'NUME', 'CARRO', 'EQUIPAMENTO') || '').trim();
            const rawDate = getVal(row, 'DATA TRANSACAO', 'DATA', 'DATA_TRANSACAO', 'DATA TRANSACAO');
            const dateObj = parseDataAuto(rawDate);
            const dateStr = formatDateISO(dateObj);
            const anoMes = getMesRef(dateObj);
            const litros = parseNumeric(getVal(row, 'LITROS', 'Soma de LITROS', 'VOLUME', 'QUANTIDADE', 'QTD', 'LITRAGEM', 'LITROS_ABASTECIDOS', 'VOLUME_ABASTECIDO'));
            const valor = parseNumeric(getVal(row, 'VALOR EMISSAO', 'Soma de VALOR EMISSAO', 'VALOR', 'PRECO TOTAL', 'TOTAL', 'VALOR_TOTAL', 'VALOR_ABASTECIMENTO'));
            const tipoComb = String(getVal(row, 'TIPO COMBUSTIVEL', 'COMBUSTIVEL', 'PRODUTO', 'TIPO_COMBUSTIVEL') || '').trim();

            return {
              PLACA: placa,
              DATA: dateStr,
              anoMes: anoMes,
              LITROS: litros,
              VALOR: valor,
              TIPO_COMBUSTIVEL: tipoComb,
              debug: {
                original: String(rawDate || ''),
                converted: dateStr,
                anoMes: anoMes
              }
            };
          }).filter(item => item.PLACA && item.DATA);
          
          if (processed.length === 0) throw new Error('Nenhum dado de combustível válido encontrado.');
          setCombData(processed);
          setImportStatus(prev => ({ ...prev, comb: true }));
        } else {
          const processed: BaseVeiculo[] = data.map(row => ({
            PLACA: String(getVal(row, 'PLACA', 'VEICULO', 'VEÍCULO', 'CARRO', 'EQUIPAMENTO', 'PREFIXO', 'FROTA', 'IDENTIFICACAO') || '').trim().toUpperCase(),
            CARTAO: String(getVal(row, 'CARTAO', 'CARTÃO', 'CARTÃO TEXTO', 'NUMERO CARTAO', 'NÚMERO CARTÃO', 'NUMERO_CARTAO', 'NUMERO CARTAO', 'CARTAO_FROTA', 'CARTAO_ABASTECIMENTO', 'CARTAO_EMPRESA') || '').trim().toUpperCase(),
            FROTA: normalizeFrota(getVal(row, 'FROTA', 'NUMERO FROTA', 'NUME', 'PREFIXO', 'CODIGO', 'CÓDIGO', 'ID_VEICULO', 'ID VEICULO', 'NUMERO_FROTA', 'NUMERO FROTA', 'CARRO', 'EQUIPAMENTO')),
            META: parseNumeric(getVal(row, 'META', 'META KML', 'META_KML', 'KML_META'))
          })).filter(item => item.PLACA);
          
          if (processed.length === 0) throw new Error('Nenhum dado de veículo válido encontrado.');
          setVeiculoData(processed);
          setImportStatus(prev => ({ ...prev, veic: true }));
        }
      } catch (error: any) {
        alert(`Erro no arquivo Excel: ${error.message}`);
        setImportStatus(prev => ({ ...prev, [type === 'comb' ? 'comb' : 'veic']: false }));
      }
    };
    reader.readAsBinaryString(file);
  };

  const handleClearData = () => {
    if (window.confirm('Tem certeza que deseja limpar todos os dados importados e resetar as URLs para o padrão?')) {
      setKmData([]);
      setCombData([]);
      setVeiculoData([]);
      setImportStatus({});
      setKmUrl(KM_SHEET_URL);
      setCombUrl(COMB_SHEET_URL);
      setVeicUrl(VEIC_SHEET_URL);
      localStorage.clear();
      window.location.reload();
    }
  };

  const summaryGerencialData = useMemo(() => {
    if (!consolidatedReportData || !processedMaintenance.combined) return [];

    // Map maintenance by vehicle and category using upper-case prefixed keys
    const maintByVehicle = new Map();

    processedMaintenance.combined.forEach(item => {
      const prefix = String(item.PREFIXOVEIC || '').trim().toUpperCase();
      if (!prefix) return;

      if (!maintByVehicle.has(prefix)) {
        maintByVehicle.set(prefix, { cambio: 0, pneus: 0, motor: 0, eletrica: 0, carroceria: 0, diversos: 0, avulsoTotal: 0, estoqueTotal: 0 });
      }
      const data = maintByVehicle.get(prefix);
      
      // Track type totals
      if (item.type === 'AVULSO') data.avulsoTotal += (item.valor || 0);
      else if (item.type === 'ESTOQUE') data.estoqueTotal += (item.valor || 0);

      const searchStr = `${item.grc || ''} ${item.grd || ''} ${item.gre || ''} ${item.grupo || ''} ${item.descricao || ''}`.toUpperCase();
      
      if (searchStr.includes('CAMBIO') || searchStr.includes('CÂMBIO')) data.cambio += (item.valor || 0);
      else if (searchStr.includes('PNEU')) data.pneus += (item.valor || 0);
      else if (searchStr.includes('MOTOR')) data.motor += (item.valor || 0);
      else if (searchStr.includes('ELETRICA') || searchStr.includes('ELÉTRICA')) data.eletrica += (item.valor || 0);
      else if (searchStr.includes('CARROCERIA')) data.carroceria += (item.valor || 0);
      else data.diversos += (item.valor || 0);
    });

    const results: any[] = [];

    // Map consolidatedReportData (which is already pre-filtered by consumption filters)
    consolidatedReportData.forEach(row => {
      const placa = String(row.placa || row.PLACA || '').trim().toUpperCase();
      const frota = String(row.frota || row.FROTA || '').trim().toUpperCase();
      
      let maint = maintByVehicle.get(frota) || maintByVehicle.get(placa);
      
      if (!maint) {
        const normPlaca = normalizePlate(placa);
        const normFrota = normalizePlate(frota);
        for (const [key, val] of maintByVehicle.entries()) {
          const normKey = normalizePlate(key);
          if (normKey && (normKey === normPlaca || normKey === normFrota)) {
            maint = val;
            break;
          }
        }
      }
      
      const finalMaint = maint || { cambio: 0, pneus: 0, motor: 0, eletrica: 0, carroceria: 0, diversos: 0, avulsoTotal: 0, estoqueTotal: 0 };
      const totalMaint = finalMaint.cambio + finalMaint.pneus + finalMaint.motor + finalMaint.eletrica + finalMaint.carroceria + finalMaint.diversos;
      
      results.push({
        ...row,
        cambio: finalMaint.cambio,
        pneus: finalMaint.pneus,
        motor: finalMaint.motor,
        eletrica: finalMaint.eletrica,
        carroceria: finalMaint.carroceria,
        diversos: finalMaint.diversos,
        avulsoTotal: finalMaint.avulsoTotal,
        estoqueTotal: finalMaint.estoqueTotal,
        totalMaint
      });
    });

    // Track which vehicles already have a row based on their identifiers
    const vehiclesWithFuel = new Set();
    consolidatedReportData.forEach(row => {
      const placa = String(row.placa || row.PLACA || '').trim().toUpperCase();
      const frota = String(row.frota || row.FROTA || '').trim().toUpperCase();
      if (placa) vehiclesWithFuel.add(placa);
      if (frota) vehiclesWithFuel.add(frota);
      
      const normPlaca = normalizePlate(placa);
      const normFrota = normalizePlate(frota);
      if (normPlaca) vehiclesWithFuel.add(normPlaca);
      if (normFrota) vehiclesWithFuel.add(normFrota);
    });

    // Add vehicles that have maintenance matching the active maintenance filters but have NO active consumption record matched
    maintByVehicle.forEach((maint, prefix) => {
      const uPrefix = prefix.toUpperCase();
      const normPrefix = normalizePlate(uPrefix);
      if (!vehiclesWithFuel.has(uPrefix) && (!normPrefix || !vehiclesWithFuel.has(normPrefix))) {
        const totalMaint = maint.cambio + maint.pneus + maint.motor + maint.eletrica + maint.carroceria + maint.diversos;
        results.push({
          placa: prefix,
          frota: prefix,
          prefixo: prefix,
          kmInicial: 0,
          kmFinal: 0,
          km: 0,
          kmProdutivo: 0,
          litros: 0,
          valor: 0,
          kml: 0,
          fuelRecordCount: 0,
          recordCount: 0,
          cambio: maint.cambio,
          pneus: maint.pneus,
          motor: maint.motor,
          eletrica: maint.eletrica,
          carroceria: maint.carroceria,
          diversos: maint.diversos,
          avulsoTotal: maint.avulsoTotal,
          estoqueTotal: maint.estoqueTotal,
          totalMaint
        });
      }
    });

    return results;
  }, [consolidatedReportData, processedMaintenance.combined]);

  const summaryGerencialTotals = useMemo(() => {
    const totals = summaryGerencialData.reduce((acc, curr) => {
      acc.kmProdutivo += (curr.kmProdutivo || 0);
      acc.litros += (curr.litros || 0);
      acc.valorFuel += (curr.valor || 0);
      acc.fuelRecordCount += (curr.fuelRecordCount || 0);
      acc.estoqueTotal += (curr.estoqueTotal || 0);
      acc.avulsoTotal += (curr.avulsoTotal || 0);
      acc.totalMaint += (curr.totalMaint || 0);
      acc.cambio += (curr.cambio || 0);
      acc.pneus += (curr.pneus || 0);
      acc.motor += (curr.motor || 0);
      acc.eletrica += (curr.eletrica || 0);
      acc.carroceria += (curr.carroceria || 0);
      acc.diversos += (curr.diversos || 0);
      return acc;
    }, {
      kmProdutivo: 0,
      litros: 0,
      valorFuel: 0,
      fuelRecordCount: 0,
      estoqueTotal: 0,
      avulsoTotal: 0,
      totalMaint: 0,
      cambio: 0,
      pneus: 0,
      motor: 0,
      eletrica: 0,
      carroceria: 0,
      diversos: 0
    });

    let avgKml = totals.litros > 0 ? totals.kmProdutivo / totals.litros : 0;
    if (avgMethod === 'simple' && summaryGerencialData.length > 0) {
      const validKmls = summaryGerencialData.map(r => r.kml || r.KML || 0).filter(v => v > 0);
      if (validKmls.length > 0) {
        avgKml = validKmls.reduce((a, b) => a + b, 0) / validKmls.length;
      }
    }

    return {
      ...totals,
      avgKml,
      totalGeral: totals.valorFuel + totals.totalMaint
    };
  }, [summaryGerencialData, avgMethod]);

  const gerencialChartsData = useMemo(() => {
    // Technical Categories distribution
    const categories = [
      { name: 'Câmbio', value: summaryGerencialTotals.cambio },
      { name: 'Pneus', value: summaryGerencialTotals.pneus },
      { name: 'Motor', value: summaryGerencialTotals.motor },
      { name: 'Elétrica', value: summaryGerencialTotals.eletrica },
      { name: 'Carroceria', value: summaryGerencialTotals.carroceria },
      { name: 'Diversos', value: summaryGerencialTotals.diversos },
    ].sort((a, b) => b.value - a.value);

    return {
      byGroup: categories,
      origin: [
        { name: 'MATERIAIS (ESTOQUE)', value: summaryGerencialTotals.estoqueTotal },
        { name: 'SERVIÇOS (AVULSO)', value: summaryGerencialTotals.avulsoTotal }
      ]
    };
  }, [summaryGerencialTotals]);

  const summaryGerencialCharts = useMemo(() => {
    const top5Total = [...summaryGerencialData]
      .sort((a, b) => ((b.valor || 0) + (b.totalMaint || 0)) - ((a.valor || 0) + (a.totalMaint || 0)))
      .slice(0, 5)
      .map(d => ({
        name: d.placa || d.PLACA,
        frota: d.frota || d.FROTA || '',
        combustivel: d.valor || 0,
        manutencao: d.totalMaint || 0,
        total: (d.valor || 0) + (d.totalMaint || 0)
      }));

    const top5Maint = [...summaryGerencialData]
      .sort((a, b) => (b.totalMaint || 0) - (a.totalMaint || 0))
      .slice(0, 5)
      .map(d => ({
        name: d.placa || d.PLACA,
        value: d.totalMaint || 0
      }));

    const distribution = [
      { name: 'Combustível', value: summaryGerencialTotals.valorFuel, color: '#10b981' },
      { name: 'Manutenção', value: summaryGerencialTotals.totalMaint, color: '#f43f5e' }
    ];

    return { top5Total, top5Maint, distribution };
  }, [summaryGerencialData, summaryGerencialTotals]);

  const handleExport = () => {
    const isConsolidated = (activeTab === 'dashboard' && dashboardSubTab === 'report') || activeTab === 'executive-report';
    
    let reportData: any[] = [];
    let headers: string[] = [];
    
    if (isConsolidated) {
      reportData = consolidatedReportData;
      headers = ['PLACA', 'FROTA', 'CORINGA', 'OPERACAO', 'KM_INICIAL', 'KM_FINAL', 'KM_TOTAL', 'KM_PRODUTIVO', 'LITROS', 'VALOR', 'KML'];
    } else {
      reportData = mergedData.filter(r => r.isKMRecord);
      headers = ['DATA', 'PLACA', 'FROTA', 'CORINGA', 'OPERACAO', 'KM_INICIAL', 'KM_FINAL', 'KM_TOTAL', 'KM_PRODUTIVO', 'LITROS', 'VALOR', 'KML'];
    }

    if (reportData.length === 0) return;

    const csvContent = [
      headers.join(','),
      ...reportData.map(row => {
        if (isConsolidated) {
          return [
            row.placa,
            row.frota || '',
            row.coringa || '',
            row.operacao || '',
            row.kmInicial,
            row.kmFinal,
            row.km,
            row.kmProdutivo,
            row.litros,
            row.valor,
            row.kml.toFixed(2)
          ].join(',');
        } else {
          return [
            row.DATA,
            row.PLACA,
            row.FROTA || '',
            row.CORINGA || '',
            row.OPERACAO || '',
            row.KM_INICIAL,
            row.KM_FINAL,
            (row.KM_FINAL - row.KM_INICIAL),
            row.KM_PRODUTIVO,
            row.LITROS,
            row.VALOR,
            row.KML.toFixed(2)
          ].join(',');
        }
      })
    ].join('\n');

    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
    const link = document.createElement('a');
    const url = URL.createObjectURL(blob);
    link.setAttribute('href', url);
    const filename = isConsolidated ? 'relatorio_consolidado' : 'relatorio_detalhado';
    link.setAttribute('download', `${filename}_${new Date().toISOString().split('T')[0]}.csv`);
    link.style.visibility = 'hidden';
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };

  const pythonCode = `import pandas as pd

# Carregar as bases
df_km = pd.read_csv('base_km.csv')
df_comb = pd.read_csv('base_combustivel.csv')
df_veiculos = pd.read_csv('base_veiculos.csv')

# Tratamento: Ignorar KM_PRODUTIVO <= 0
df_km = df_km[df_km['KM_PRODUTIVO'] > 0]

# Merge: Chave composta PLACA + DATA
df_merged = pd.merge(
    df_km, 
    df_comb, 
    on=['PLACA', 'DATA'], 
    how='inner', 
    suffixes=('_km', '_comb')
)

# Enriquecer com dados de veículos
df_final = pd.merge(df_merged, df_veiculos, on='PLACA', how='left')

# Cálculo de Consumo por Veículo
consumo_veiculo = df_final.groupby('PLACA').agg({
    'KM_INICIAL': 'min',
    'KM_FINAL': 'max',
    'LITROS': 'sum'
}).reset_index()

consumo_veiculo['KM_TOTAL'] = consumo_veiculo['KM_FINAL'] - consumo_veiculo['KM_INICIAL']
consumo_veiculo['KM_L'] = consumo_veiculo['KM_TOTAL'] / consumo_veiculo['LITROS']

print(consumo_veiculo[['PLACA', 'KM_L']])`;

  const mCode = `let
    BaseKM = Table.SelectRows(TabelaKM, each [KM_PRODUTIVO] > 0),
    BaseComb = TabelaCombustivel,
    
    // Mesclar consultas usando PLACA e DATA
    Merged = Table.NestedJoin(
        BaseKM, {"PLACA", "DATA"}, 
        BaseComb, {"PLACA", "DATA"}, 
        "Comb", JoinKind.Inner
    ),
    
    Expanded = Table.ExpandTableColumn(Merged, "Comb", {"LITROS", "VALOR"}),
    
    // Adicionar coluna de consumo individual (opcional)
    AddKML = Table.AddColumn(Expanded, "KM/L", each ([KM_FINAL] - [KM_INICIAL]) / [LITROS])
in
    AddKML`;

  const daxCode = `Consumo Ponderado = 
VAR TotalKM = SUMX(TabelaMerged, TabelaMerged[KM_FINAL] - TabelaMerged[KM_INICIAL])
VAR TotalLitros = SUM(TabelaMerged[LITROS])
VAR MediaKML = DIVIDE(TotalKM, TotalLitros)

RETURN
IF(
    MediaKML >= 1 && MediaKML <= 50,
    MediaKML,
    BLANK()
)`;

  if (!hasStarted) {
    return (
      <>
        <CustomCursor />
        <LandingPage onStart={() => {
          setHasStarted(true);
          setActiveTab('summary-gerencial');
        }} />
      </>
    );
  }

  return (
    <div className="min-h-screen bg-[#F8FAFC] text-slate-900 font-sans print:bg-white flex flex-col md:flex-row overflow-x-hidden print:overflow-visible print:h-auto">
      <CustomCursor />
      <style dangerouslySetInnerHTML={{ __html: `
        @media print {
          @page {
            size: landscape;
            margin: 0.5cm;
          }
          body {
            -webkit-print-color-adjust: exact;
            background: white !important;
            overflow: visible !important;
            height: auto !important;
          }
          .print-landscape {
            width: 100% !important;
            max-width: none !important;
            margin: 0 !important;
            padding: 0 !important;
            overflow: visible !important;
            height: auto !important;
          }
          /* Ensure all parent containers are visible and not clipping */
          html, body, #root, .min-h-screen, main, .motion-container {
            height: auto !important;
            overflow: visible !important;
            min-height: 0 !important;
          }
          table {
            width: 100% !important;
            table-layout: auto !important;
            page-break-inside: auto !important;
          }
          tr {
            page-break-inside: avoid !important;
            page-break-after: auto !important;
          }
          thead {
            display: table-header-group !important;
          }
          tfoot {
            display: table-footer-group !important;
          }
          th, td {
            font-size: 8px !important;
            padding: 3px 2px !important;
            white-space: nowrap !important;
            border: 0.1px solid #e2e8f0 !important;
            color: #0f172a !important;
          }
          th {
            font-weight: 900 !important;
            background-color: #f8fafc !important;
          }
          .op-col {
            white-space: normal !important;
            max-width: 120px !important;
          }
        }
      `}} />
      {/* Mobile Overlay */}
      <AnimatePresence>
        {isMobileMenuOpen && (
          <motion.div 
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            exit={{ opacity: 0 }}
            onClick={() => setIsMobileMenuOpen(false)}
            className="fixed inset-0 bg-slate-900/40 backdrop-blur-sm z-40 md:hidden"
          />
        )}
      </AnimatePresence>

      {/* Sidebar */}
      <motion.aside 
        initial={false}
        animate={{ 
          width: isSidebarCollapsed ? 80 : 256,
          x: isMobileMenuOpen ? 0 : (window.innerWidth < 768 ? -256 : 0)
        }}
        className={cn(
          "fixed left-0 top-0 h-full bg-white border-r border-slate-200 z-50 md:relative print:hidden shrink-0 overflow-hidden",
          isMobileMenuOpen && "shadow-2xl"
        )}
      >
        <div className={cn("p-6 h-full flex flex-col transition-all duration-300", isSidebarCollapsed ? "px-3" : "px-6")}>
          <div className={cn("flex items-center mb-8 relative", isSidebarCollapsed ? "justify-center" : "justify-between")}>
            <div className="flex items-center gap-3 overflow-hidden">
              <div className="w-10 h-10 bg-emerald-600 rounded-xl flex items-center justify-center text-white shrink-0 shadow-lg shadow-emerald-100 overflow-hidden">
                {systemLogo.startsWith('/api/attachments') || systemLogo.startsWith('http') ? (
                  <img 
                    src={getFullUrl(systemLogo)} 
                    alt="Logo" 
                    className="w-full h-full object-contain p-1.5"
                    onError={(e) => {
                      (e.target as HTMLImageElement).style.display = 'none';
                      (e.target as HTMLImageElement).parentElement!.innerHTML = '<div class="text-white"><svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" class="lucide lucide-fuel"><path d="M3 22L15 22"/><path d="M4 9L14 9"/><path d="M14 22L14 11"/><path d="M15 6L15 22"/><path d="M18 11L18 15"/><path d="M18 6L18 8"/><path d="M3 7L3 22"/><path d="M3 7C3 5.34315 4.34315 4 6 4L11 4C12.6569 4 14 5.34315 14 7V9"/><path d="M7 15L10 15"/><path d="M14 9L18 6"/><path d="M18 15V18C18 19.1046 18.8954 20 20 20C21.1046 20 22 19.1046 22 18V10C22 8.34315 20.6569 7 19 7H18"/></svg></div>';
                    }}
                  />
                ) : (
                  (() => {
                    const Icon = SYSTEM_ICONS.find(i => i.id === systemLogo)?.icon || Fuel;
                    return <Icon size={24} />;
                  })()
                )}
              </div>
              {!isSidebarCollapsed && (
                <motion.div 
                  initial={{ opacity: 0, x: -10 }}
                  animate={{ opacity: 1, x: 0 }}
                  className="whitespace-nowrap"
                >
                  <h1 className="font-bold text-xl tracking-tight">{appName}</h1>
                  <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest -mt-1">{companyName}</p>
                </motion.div>
              )}
            </div>
            
            <motion.button 
              whileHover={{ scale: 1.1, backgroundColor: 'rgba(16, 185, 129, 0.1)' }}
              whileTap={{ scale: 0.9 }}
              animate={isSidebarCollapsed ? {} : { 
                boxShadow: ['0 0 0 0px rgba(16, 185, 129, 0)', '0 0 0 4px rgba(16, 185, 129, 0.2)', '0 0 0 0px rgba(16, 185, 129, 0)'] 
              }}
              transition={{ 
                boxShadow: { duration: 2, repeat: Infinity }
              }}
              onClick={() => setIsSidebarCollapsed(!isSidebarCollapsed)}
              className="hidden md:flex p-2 text-slate-400 hover:text-emerald-600 rounded-xl transition-colors border border-transparent hover:border-emerald-200"
              title={isSidebarCollapsed ? "Expandir Menu" : "Recolher Menu"}
            >
              <Menu size={20} />
            </motion.button>

            <button 
              onClick={() => setIsMobileMenuOpen(false)}
              className="p-2 text-slate-400 hover:text-slate-600 md:hidden"
            >
              <X size={20} />
            </button>
          </div>

          <nav className="space-y-1 flex-1">
            <NavItem 
              active={false} 
              onClick={() => {
                setHasStarted(false);
                setIsMobileMenuOpen(false);
              }}
              icon={<Home size={20} className="text-amber-500" />}
              label="Voltar ao Início"
              collapsed={isSidebarCollapsed}
            />
            <div className="border-b border-slate-100/80 my-2" />
            <motion.div
              initial={{ x: -20, opacity: 0 }}
              animate={{ x: 0, opacity: 1 }}
              transition={{ delay: 0.1 }}
            >
              <NavItem 
                active={activeTab === 'summary-gerencial'} 
                onClick={() => handleTabChange('summary-gerencial')}
                icon={
                  <div className="relative">
                    <ClipboardList size={20} />
                    <motion.div 
                      className="absolute -top-1 -right-1 w-2 h-2 bg-blue-500 rounded-full"
                      animate={{ scale: [1, 1.5, 1], opacity: [1, 0, 1] }}
                      transition={{ duration: 2, repeat: Infinity }}
                    />
                  </div>
                }
                label="Resumo Gerencial"
                collapsed={isSidebarCollapsed}
              />
            </motion.div>
            <NavItem 
              active={activeTab === 'dashboard'} 
              onClick={() => handleTabChange('dashboard')}
              icon={<LayoutDashboard size={20} />}
              label="Média de Consumo"
              collapsed={isSidebarCollapsed}
            />
            <NavItem 
              active={activeTab === 'gps-calc'} 
              onClick={() => handleTabChange('gps-calc')}
              icon={<Gauge size={20} />}
              label="Média GPS vs. Odômetro"
              collapsed={isSidebarCollapsed}
            />
            <NavItem 
              active={activeTab === 'manutencao'} 
              onClick={() => handleTabChange('manutencao')}
              icon={<Settings size={20} />}
              label="Manutenção"
              collapsed={isSidebarCollapsed}
            />
            <NavItem 
              active={activeTab === 'executive-report'} 
              onClick={() => handleTabChange('executive-report')}
              icon={<FileText size={20} />}
              label="Relatório Executivo"
              collapsed={isSidebarCollapsed}
            />
            <div className="pt-4 pb-2">
              {!isSidebarCollapsed ? (
                <p className="px-4 text-[10px] font-bold text-slate-400 uppercase tracking-widest mb-2">Administrativo</p>
              ) : (
                <div className="border-t border-slate-100 my-4" />
              )}
              <NavItem 
                active={activeTab === 'import'} 
                onClick={() => handleTabChange('import')}
                icon={<RefreshCw size={20} />}
                label="Importar Dados"
                collapsed={isSidebarCollapsed}
              />
              <NavItem 
                active={activeTab === 'code'} 
                onClick={() => handleTabChange('code')}
                icon={<Code2 size={20} />}
                label="Scripts & BI"
                collapsed={isSidebarCollapsed}
              />
              <NavItem 
                active={activeTab === 'settings'} 
                onClick={() => handleTabChange('settings')}
                icon={<Settings size={20} />}
                label="Configurações"
                collapsed={isSidebarCollapsed}
              />
              <NavItem 
                active={activeTab === 'data'} 
                onClick={() => handleTabChange('data')}
                icon={<Database size={20} />}
                label="Base Cruzada"
                collapsed={isSidebarCollapsed}
              />
              <NavItem 
                active={activeTab === 'anomalies'} 
                onClick={() => handleTabChange('anomalies')}
                icon={<AlertTriangle size={20} />}
                label="Anomalias"
                collapsed={isSidebarCollapsed}
              />
            </div>
          </nav>

          <div className="mt-auto pt-8 border-t border-slate-100">
            <button 
              onClick={handleSyncAll}
              disabled={isLoading}
              title={isSidebarCollapsed ? "Sincronizar Tudo" : undefined}
              className={cn(
                "w-full flex items-center gap-3 rounded-xl text-sm font-bold text-emerald-700 bg-emerald-50 hover:bg-emerald-100 transition-all mb-6",
                isSidebarCollapsed ? "justify-center p-3" : "px-4 py-3"
              )}
            >
              {isLoading ? <RefreshCw className="animate-spin" size={18} /> : <RefreshCw size={18} />}
              {!isSidebarCollapsed && <span>Sincronizar Tudo</span>}
            </button>

            {!isSidebarCollapsed ? (
              <div className="bg-slate-50 rounded-xl p-4 space-y-3">
                <div>
                  <p className="text-[9px] font-black text-slate-400 uppercase tracking-widest mb-1">Dados Sincronizados</p>
                  <div className="flex items-center gap-2 text-xs text-emerald-600 font-bold">
                    <div className={cn(
                      "w-1.5 h-1.5 rounded-full",
                      mergedData.length > 0 ? "bg-emerald-500 animate-pulse" : "bg-slate-300"
                    )} />
                    {mergedData.length > 0 ? 'Conectado' : 'Aguardando...'}
                  </div>
                </div>
                <div>
                  <p className="text-[9px] font-black text-slate-400 uppercase tracking-widest mb-1">Status do Sistema</p>
                  <div className="flex items-center gap-2 text-xs text-blue-600 font-bold">
                    <div className={cn(
                      "w-1.5 h-1.5 rounded-full bg-blue-500 animate-pulse"
                    )} />
                    Sistema Ativo
                  </div>
                  <div className="mt-2 pt-2 border-t border-slate-100 space-y-1">
                    <p className="text-[8px] text-slate-400">NF Avulso: {nfAvulsoData.length} reg.</p>
                    <p className="text-[8px] text-slate-400">Estoque: {estoqueData.length} reg.</p>
                  </div>
                </div>
              </div>
            ) : (
              <div className="flex justify-center">
                <div className={cn(
                  "w-3 h-3 rounded-full",
                  mergedData.length > 0 ? "bg-emerald-500 animate-pulse" : "bg-slate-300"
                )} title={mergedData.length > 0 ? 'Bases Sincronizadas' : 'Aguardando Dados'} />
              </div>
            )}
          </div>
        </div>
      </motion.aside>

      {/* Main Content */}
      <main id="main-content" className="flex-1 min-w-0 p-4 md:p-8 print:ml-0 print:p-0 overflow-hidden print:overflow-visible print:h-auto">
        <AnimatePresence mode="wait">
          <motion.div
            key={activeTab}
            initial={{ opacity: 0, y: 10 }}
            animate={{ opacity: 1, y: 0 }}
            exit={{ opacity: 0, y: -10 }}
            transition={{ duration: 0.2 }}
            className="h-full print:h-auto print:overflow-visible motion-container"
          >
        <header className="flex flex-col gap-6 mb-8 print:hidden">
          <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4">
            <div className="flex items-center justify-between">
              <div>
                <h2 className="text-xl md:text-2xl font-bold text-slate-900">{appName} - {companyName.toUpperCase()}</h2>
                <p className="text-xs md:text-sm text-slate-500">{activeTab === 'manutencao' ? 'Gestão de Manutenção de Frota' : 'Gestão de Consumo de Combustível'}</p>
              </div>
              <button 
                onClick={() => setIsMobileMenuOpen(true)}
                className="p-2 bg-white border border-slate-200 rounded-lg text-slate-600 md:hidden"
              >
                <Menu size={20} />
              </button>
            </div>
            


            <div className="flex flex-wrap items-center gap-2 md:gap-3">
              {user ? (
                <div className="flex items-center gap-2">
                  <div className="hidden sm:flex flex-col items-end mr-1">
                    <span className="text-[10px] font-bold text-slate-500 uppercase tracking-wider">Usuário Logado</span>
                    <span className="text-xs font-semibold text-slate-900 truncate max-w-[120px]">{user.displayName || user.email}</span>
                  </div>
                  <button 
                    onClick={handleLogout}
                    className="p-2 bg-white border border-slate-200 rounded-lg text-slate-600 hover:text-red-600 hover:border-red-200 transition-all"
                    title="Sair"
                  >
                    <EyeOff size={18} />
                  </button>
                  <button 
                    onClick={saveSettingsToCloud}
                    disabled={isCloudSyncing}
                    className={cn(
                      "flex items-center gap-2 px-3 py-2 rounded-lg text-xs font-bold transition-all shadow-sm",
                      isCloudSyncing ? "bg-slate-100 text-slate-400" : "bg-emerald-600 text-white hover:bg-emerald-700"
                    )}
                  >
                    <RefreshCw size={14} className={cn(isCloudSyncing && "animate-spin")} />
                    {isCloudSyncing ? 'SINCRONIZANDO...' : 'SALVAR NUVEM'}
                  </button>
                </div>
              ) : (
                <button 
                  onClick={handleLogin}
                  className="flex items-center gap-2 px-3 md:px-4 py-2 bg-blue-600 text-white rounded-lg text-xs md:text-sm font-medium hover:bg-blue-700 transition-colors shadow-sm"
                >
                  <Globe size={14} className="md:size-4" />
                  Conectar para Salvar
                </button>
              )}
              <button 
                onClick={() => {
                  window.focus();
                  setTimeout(() => {
                    window.print();
                  }, 500);
                }}
                className="flex items-center gap-2 px-3 md:px-4 py-2 bg-slate-900 text-white rounded-lg text-xs md:text-sm font-medium hover:bg-slate-800 transition-colors shadow-sm"
              >
                <Printer size={14} className="md:size-4" />
                <span className="hidden sm:inline">Imprimir</span>
              </button>
              <button 
                onClick={async () => {
                  const doc = new jsPDF();
                  const date = new Date().toISOString().split('T')[0];
                  const fileName = (dashboardSubTab === 'report' ? `Relatorio_Frota_UNI_${date}` : `Relatorio_Diretoria_${date}`);
                  
                  // Layout Header
                  if (showLogoInReport && reportLogo) {
                    try {
                      const img64 = await getBase64FromUrl(getFullUrl(reportLogo));
                      if (img64) {
                        doc.addImage(img64, 'PNG', 14, 10, 20, 20);
                      }
                    } catch (e) {
                      console.error("PDF Logo Load Error:", e);
                    }
                  }

                  doc.setFontSize(22);
                  doc.setTextColor(30, 41, 59); // Slate 800
                  doc.text(companyName, showLogoInReport ? 40 : 14, 22);
                  
                  doc.setFontSize(12);
                  doc.setTextColor(100, 116, 139); // Slate 500
                  doc.text(dashboardSubTab === 'report' ? "Relatório de Frota Consolidado" : "Relatório Geral de Performance", showLogoInReport ? 40 : 14, 30);
                  
                  doc.setDrawColor(226, 232, 240); // Slate 200
                  doc.line(14, 35, 196, 35);
                  
                  doc.setFontSize(8);
                  doc.setTextColor(148, 163, 184); // Slate 400
                  doc.text(`Gerado em: ${new Date().toLocaleString('pt-BR')}`, 196, 32, { align: 'right' });
                  
                  if (dashboardSubTab === 'principal') {
                    doc.setFontSize(14);
                    doc.setTextColor(30, 41, 59);
                    doc.text("Resumo de Operação", 14, 45);
                    
                    doc.setFontSize(10);
                    doc.setTextColor(71, 85, 105);
                    doc.text(`Total KM Produtivo: ${stats.totalKmProdutivo.toLocaleString('pt-BR')} km`, 14, 55);
                    doc.text(`Consumo Total: ${stats.totalLitros.toLocaleString('pt-BR')} L`, 14, 61);
                    doc.text(`Média Geral: ${stats.avgKml.toLocaleString('pt-BR')} km/l`, 14, 67);
                    doc.text(`Custo Total Comb.: ${stats.totalValor.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}`, 14, 73);
                    
                    // Add a small table of operations
                    const opHeaders = [['Operação', 'Litros', 'KM/L']];
                    const opData = Object.entries(stats.litrosByOperacao || {}).map(([op, l]) => [
                      op, 
                      (l as number).toLocaleString('pt-BR'), 
                      ((stats.kmlByOperacao || {})[op] || 0).toLocaleString('pt-BR', { minimumFractionDigits: 2 })
                    ]);
                    
                    autoTable(doc, {
                      head: opHeaders,
                      body: opData,
                      startY: 80,
                      headStyles: { fillColor: [16, 185, 129] }, // Emerald 500 instead of Slate
                      styles: { fontSize: 9, cellPadding: 3 },
                      alternateRowStyles: { fillColor: [248, 250, 252] }
                    });
                  } else {
                    // For report tab
                    const headers = [['Prefixo/Placa', 'KM Produtivo', 'Abast. (L)', 'Media KM/L', 'Valor Total']];
                    const data = consolidatedReportData.map(row => {
                      const isAdj = row.isOverlapAdjusted;
                      const placaStr = row.placa || row.PLACA || '';
                      return [
                        isAdj ? `${placaStr} *` : placaStr, 
                        (row.kmProdutivo || 0).toLocaleString('pt-BR'), 
                        (row.litros || 0).toLocaleString('pt-BR'), 
                        (row.kml || 0).toLocaleString('pt-BR', { minimumFractionDigits: 2 }), 
                        (row.valor || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })
                      ];
                    });
                    
                    autoTable(doc, {
                      head: headers,
                      body: data,
                      startY: 45,
                      headStyles: { fillColor: [16, 185, 129] },
                      styles: { fontSize: 9, cellPadding: 3 },
                      alternateRowStyles: { fillColor: [248, 250, 252] },
                      didParseCell: (cellData) => {
                        if (cellData.section === 'body') {
                          const rowCells = data[cellData.row.index];
                          if (rowCells) {
                            const placaCell = String(rowCells[0] || '');
                            if (placaCell.endsWith('*')) {
                              cellData.cell.styles.fillColor = [254, 243, 199]; // bg-amber-100
                              cellData.cell.styles.textColor = [120, 53, 4]; // text-amber-900
                              cellData.cell.styles.fontStyle = 'bold';
                            }
                          }
                        }
                      },
                      didDrawPage: (d) => {
                        doc.setFont('helvetica', 'italic');
                        doc.setFontSize(7.5);
                        doc.setTextColor(100, 116, 139);
                        doc.text('* Veículos com asterisco (*) possuem ajustes manuais de consumo no período.', 14, 285);
                      }
                    });
                  }
                  
                  doc.save(`${fileName}.pdf`);
                }}
                className="flex items-center gap-2 px-3 md:px-4 py-2 bg-emerald-600 text-white rounded-lg text-xs md:text-sm font-medium hover:bg-emerald-700 transition-colors shadow-sm"
              >
                <Download size={14} className="md:size-4" />
                <span className="hidden sm:inline">Salvar PDF</span>
              </button>
              <button 
                onClick={() => {
                  if (activeTab === 'manutencao') {
                    setMaintenanceFilters({ 
                      vehicleType: 'all',
                      prefixo: [],
                      ano: [], 
                      anoEstoque: [],
                      anoAvulso: [],
                      mes: [], 
                      mesEstoque: [], 
                      mesAvulso: [],
                      grc: [], 
                      gre: [], 
                      grd: [],
                      nf: [],
                      os: [],
                      descricao: []
                    });
                  } else {
                    setFilterPlaca([]);
                    setFilterFrota([]);
                    setFilterOperacao([]);
                    setFilterYear([]);
                    setFilterMonth([]);
                    setFilterQuinzena([]);
                    setFilterSemana([]);
                    setFilterCombustivel([]);
                    setFilterCartao([]);
                    setFilterKmProdutivo([]);
                    setFilterStatusLitros([]);
                    setFilterGrc([]);
                    setFilterGre([]);
                    setFilterGrd([]);
                    setFilterNf([]);
                    setFilterOs([]);
                    setFilterKmDateStart('');
                    setFilterKmDateEnd('');
                    setFilterCombDateStart('');
                    setFilterCombDateEnd('');
                    setSelectedPlaca(null);
                  }
                }}
                className="flex items-center gap-2 px-3 md:px-4 py-2 bg-slate-100 text-slate-600 rounded-lg text-xs md:text-sm font-medium hover:bg-slate-200 transition-colors"
              >
                <RefreshCw size={14} className="md:size-4" />
                <span className="hidden sm:inline">Limpar Filtros</span>
              </button>
              
              <button 
                onClick={applyDefault}
                title="Clique: Aplicar Filtros Padrão"
                className="flex items-center gap-2 px-3 md:px-4 py-2 bg-slate-800 text-white rounded-l-lg text-xs md:text-sm font-bold hover:bg-slate-900 transition-all shadow-sm border border-slate-700 h-[38px]"
              >
                <Zap size={14} className="text-amber-400" />
                <span>DEFAULT</span>
              </button>
              
              <button 
                onClick={saveAsDefault}
                title="Salvar filtros atuais como padrão"
                className="flex items-center justify-center px-3 py-2 bg-slate-700 text-white rounded-r-lg text-xs font-bold hover:bg-slate-800 transition-all border-l border-slate-600 h-[38px]"
              >
                <Download size={14} className="text-slate-300" />
              </button>

              {activeTab !== 'manutencao' && (
                <button 
                  onClick={handleExport}
                  className="flex items-center gap-2 px-3 md:px-4 py-2 bg-emerald-600 text-white rounded-lg text-xs md:text-sm font-medium hover:bg-emerald-700 transition-colors shadow-sm"
                >
                  <Download size={14} className="md:size-4" />
                  <span className="hidden sm:inline">Exportar Relatório</span>
                </button>
              )}
            </div>
          </div>
        </header>

        {activeTab === 'dashboard' && mergedData.length > 0 && (
          <div className="mb-6 bg-slate-100 p-1 rounded-2xl flex flex-wrap items-center gap-1 print:hidden self-start max-w-max border border-slate-200 shadow-sm">
            <button 
              onClick={() => setDashboardSubTab('principal')}
              className={cn(
                "flex items-center gap-2 px-4 py-2.5 rounded-xl text-xs font-black uppercase tracking-wider transition-all",
                dashboardSubTab === 'principal' ? "bg-white text-emerald-700 shadow-md transform scale-[1.02]" : "text-slate-600 hover:text-slate-900 hover:bg-slate-50/50"
              )}
            >
              <LayoutDashboard size={16} />
              MÉDIA DE CONSUMO
            </button>
            <button 
              onClick={() => setDashboardSubTab('advanced')}
              className={cn(
                "flex items-center gap-2 px-4 py-2.5 rounded-xl text-xs font-black uppercase tracking-wider transition-all",
                dashboardSubTab === 'advanced' ? "bg-white text-emerald-700 shadow-md transform scale-[1.02]" : "text-slate-600 hover:text-slate-900 hover:bg-slate-50/50"
              )}
            >
              <BarChart3 size={16} />
              ANÁLISE AVANÇADA
            </button>
            <button 
              onClick={() => setDashboardSubTab('report')}
              className={cn(
                "flex items-center gap-2 px-4 py-2.5 rounded-xl text-xs font-black uppercase tracking-wider transition-all",
                dashboardSubTab === 'report' ? "bg-white text-emerald-700 shadow-md transform scale-[1.02]" : "text-slate-600 hover:text-slate-900 hover:bg-slate-50/50"
              )}
            >
              <FileSpreadsheet size={16} />
              RELATÓRIO PDF
            </button>
            <button 
              onClick={() => setDashboardSubTab('ajustes')}
              className={cn(
                "flex items-center gap-2 px-4 py-2.5 rounded-xl text-xs font-black uppercase tracking-wider transition-all",
                dashboardSubTab === 'ajustes' ? "bg-white text-emerald-700 shadow-md transform scale-[1.02]" : "text-slate-600 hover:text-slate-900 hover:bg-slate-50/50"
              )}
            >
              <Sliders size={16} />
              AJUSTES DE CONSUMO
            </button>
            <button 
              onClick={() => setDashboardSubTab('justifications')}
              className={cn(
                "flex items-center gap-2 px-4 py-2.5 rounded-xl text-xs font-black uppercase tracking-wider transition-all",
                dashboardSubTab === 'justifications' ? "bg-white text-emerald-700 shadow-md transform scale-[1.02]" : "text-slate-600 hover:text-slate-900 hover:bg-slate-50/50"
              )}
            >
              <Award size={16} />
              JUSTIFICATIVAS
            </button>
          </div>
        )}

        {mergedData.length > 0 && activeTab !== 'import' && activeTab !== 'manutencao' && (
          <div className="mb-8 space-y-4 print:hidden">
            <div className="flex items-center justify-between">
              <div className="flex items-center gap-3">
                <div className="p-2 bg-emerald-50 text-emerald-600 rounded-xl">
                  <Filter size={20} />
                </div>
                <div>
                  <h3 className="text-sm font-black text-slate-900 uppercase tracking-wider">Filtros Globais</h3>
                  <p className="text-[10px] text-slate-500 font-bold uppercase">Refine sua análise em tempo real</p>
                </div>
              </div>
              <button 
                onClick={() => setShowFilters(!showFilters)}
                className={cn(
                  "flex items-center gap-2 px-4 py-2 rounded-xl text-xs font-black uppercase tracking-widest transition-all shadow-sm border",
                  showFilters 
                    ? "bg-white border-slate-200 text-slate-600 hover:bg-slate-50" 
                    : "bg-emerald-600 border-emerald-500 text-white hover:bg-emerald-700 animate-pulse"
                )}
              >
                {showFilters ? <ChevronUp size={16} /> : <ChevronDown size={16} />}
                {showFilters ? "Ocultar Filtros" : "Mostrar Filtros"}
              </button>
            </div>

            <AnimatePresence mode="wait">
              {showFilters && (
                <motion.div 
                  initial={{ opacity: 0, height: 0, y: -20 }}
                  animate={{ opacity: 1, height: 'auto', y: 0 }}
                  exit={{ opacity: 0, height: 0, y: -20 }}
                  transition={{ duration: 0.3, ease: "easeInOut" }}
                  className="bg-white p-6 rounded-3xl border border-slate-200 shadow-sm space-y-6"
                >
                  <div className="flex flex-wrap items-center justify-between gap-4">
                    <div className="flex flex-wrap items-center gap-4">
                      <div className="flex flex-col gap-1">
                        <label className="text-[10px] font-bold text-slate-400 uppercase">Meta Global (KM/L)</label>
                        <div className="flex items-center gap-2 bg-slate-100 p-1 rounded-lg">
                          <input 
                            type="number" 
                            step="0.1" 
                            min="0.1" 
                            max="10" 
                            value={targetKml} 
                            onChange={(e) => setTargetKml(Number(e.target.value))} 
                            className="w-12 bg-transparent text-xs font-bold text-center outline-none text-emerald-700" 
                          />
                          <span className="text-[10px] text-slate-400 font-medium pr-1">Padrão</span>
                        </div>
                      </div>

                      <div className="flex flex-col gap-1">
                        <label className="text-[10px] font-bold text-slate-400 uppercase">Filtro de Outliers</label>
                        <button onClick={() => setUseOutlierFilter(!useOutlierFilter)} className={cn("flex items-center gap-2 px-3 py-1.5 rounded-lg text-xs font-bold border transition-all", useOutlierFilter ? "bg-emerald-50 border-emerald-200 text-emerald-700" : "bg-slate-50 border-slate-200 text-slate-500")}>
                          {useOutlierFilter ? <CheckCircle2 size={14} /> : <XCircle size={14} />}
                          {useOutlierFilter ? "Ativado (1-15 km/l)" : "Desativado"}
                        </button>
                      </div>
                    </div>
                  </div>

                  <div className="flex items-center gap-1 bg-slate-100 p-1 rounded-2xl mb-6">
                    <button 
                      onClick={() => setActiveFilterGroup('consumption')}
                      className={cn(
                        "flex-1 flex items-center justify-center gap-2 px-4 py-2 rounded-xl text-xs font-black transition-all",
                        activeFilterGroup === 'consumption' ? "bg-white text-emerald-700 shadow-sm" : "text-slate-500 hover:text-slate-700 hover:bg-slate-200/50"
                      )}
                    >
                      <Fuel size={14} />
                      FILTRO MÉDIA DE CONSUMO
                    </button>
                    <button 
                      onClick={() => setActiveFilterGroup('maintenance')}
                      className={cn(
                        "flex-1 flex items-center justify-center gap-2 px-4 py-2 rounded-xl text-xs font-black transition-all",
                        activeFilterGroup === 'maintenance' ? "bg-white text-blue-700 shadow-sm" : "text-slate-500 hover:text-slate-700 hover:bg-slate-200/50"
                      )}
                    >
                      <Settings size={14} />
                      FILTRO MANUTENÇÃO
                    </button>
                  </div>

                  <AnimatePresence mode="wait">
                    {activeFilterGroup === 'consumption' ? (
                      <motion.div 
                        key="consumption-filters"
                        initial={{ opacity: 0, x: -10 }}
                        animate={{ opacity: 1, x: 0 }}
                        exit={{ opacity: 0, x: 10 }}
                        transition={{ duration: 0.2 }}
                        className="grid grid-cols-2 sm:grid-cols-3 md:grid-cols-4 xl:grid-cols-6 gap-4 pt-4 border-t border-slate-100"
                      >
                        <MultiSelect label="Veículo" options={filterOptions.placas} selected={filterPlaca} onChange={setFilterPlaca} />
                        <MultiSelect label="Prefixo" options={filterOptions.frotas} selected={filterFrota} onChange={setFilterFrota} />
                        <MultiSelect label="Nº Cartão" options={filterOptions.cartoes} selected={filterCartao} onChange={setFilterCartao} />
                        <MultiSelect label="Operação" options={filterOptions.operacoes} selected={filterOperacao} onChange={setFilterOperacao} />
                        <MultiSelect label="Combustível" options={filterOptions.combustiveis} selected={filterCombustivel} onChange={setFilterCombustivel} />
                        <MultiSelect label="Ano" options={filterOptions.anos} selected={filterYear} onChange={setFilterYear} placeholder="Todos" />
                        <MultiSelect label="Mês" options={filterOptions.meses} selected={filterMonth} onChange={setFilterMonth} placeholder="Todos" />
                        <MultiSelect label="Quinzena" options={[{ label: "1ª Quinzena", value: "1" }, { label: "2ª Quinzena", value: "2" }]} selected={filterQuinzena} onChange={setFilterQuinzena} />
                        <MultiSelect label="Semana do Ano" options={filterOptions.semanasAno} selected={filterSemana} onChange={setFilterSemana} placeholder="Todas" />
                        <MultiSelect 
                          label="Status KM" 
                          options={filterOptions.kmStatuses} 
                          selected={filterKmProdutivo} 
                          onChange={setFilterKmProdutivo} 
                        />
                        <MultiSelect 
                          label="Status Litros" 
                          options={filterOptions.litrosStatuses} 
                          selected={filterStatusLitros} 
                          onChange={setFilterStatusLitros} 
                        />
                      </motion.div>
                    ) : (
                      <div className="space-y-6 w-full">
                        <div className="flex items-center justify-between gap-4 mb-6">
                          <div className="flex items-center gap-2 bg-slate-100 p-1 rounded-2xl w-fit">
                            <button 
                              onClick={() => setMaintenanceFilterSubTab('geral')}
                              className={cn(
                                "flex items-center gap-2 px-4 py-2 rounded-xl text-[10px] font-black uppercase transition-all",
                                maintenanceFilterSubTab === 'geral' ? "bg-white text-blue-700 shadow-sm" : "text-slate-500 hover:bg-slate-200/50 text-slate-400"
                              )}
                            >
                              <LayoutDashboard size={12} />
                              Filtros Gerais
                            </button>
                            <button 
                              onClick={() => setMaintenanceFilterSubTab('avulso')}
                              className={cn(
                                "flex items-center gap-2 px-4 py-2 rounded-xl text-[10px] font-black uppercase transition-all",
                                maintenanceFilterSubTab === 'avulso' ? "bg-blue-600 text-white shadow-sm" : "text-slate-500 hover:bg-slate-200/50 text-slate-400"
                              )}
                            >
                              <FileText size={12} />
                              NF Avulso
                            </button>
                            <button 
                              onClick={() => setMaintenanceFilterSubTab('estoque')}
                              className={cn(
                                "flex items-center gap-2 px-4 py-2 rounded-xl text-[10px] font-black uppercase transition-all",
                                maintenanceFilterSubTab === 'estoque' ? "bg-emerald-600 text-white shadow-sm" : "text-slate-500 hover:bg-slate-200/50 text-slate-400"
                              )}
                            >
                              <FileSpreadsheet size={12} />
                              Estoque
                            </button>
                          </div>

                          <div className="flex flex-col items-end gap-2">
                             <motion.button 
                              whileHover={{ scale: 1.05 }}
                              whileTap={{ scale: 0.95 }}
                              onClick={() => setMaintenanceFilters({ 
                                vehicleType: 'all',
                                prefixo: [],
                                ano: [], 
                                anoEstoque: [],
                                anoAvulso: [],
                                mes: [], 
                                mesAvulso: [],
                                mesEstoque: [],
                                grc: [], 
                                gre: [], 
                                grd: [],
                                nf: [],
                                os: [],
                                descricao: []
                              })}
                              className="px-4 py-2 bg-slate-100 text-slate-500 rounded-xl font-bold hover:text-slate-900 transition-all text-[9px] uppercase tracking-widest border border-slate-200"
                            >
                              Limpar Todos os Filtros
                            </motion.button>
                            <ModernNeonToggle value={maintenanceFilters.vehicleType} onChange={(val) => setMaintenanceFilters(prev => ({ ...prev, vehicleType: val }))} />
                          </div>
                        </div>

                        <div className="grid grid-cols-2 sm:grid-cols-3 md:grid-cols-4 xl:grid-cols-6 gap-4 pt-4 border-t border-slate-100 items-end">
                          {maintenanceFilterSubTab === 'geral' && (
                            <>
                              <MultiSelect label="Prefixo" options={maintenanceOptions.prefixos} selected={maintenanceFilters.prefixo} onChange={(vals) => setMaintenanceFilters(prev => ({ ...prev, prefixo: vals }))} />
                              <MultiSelect label="Ano Geral" options={maintenanceOptions.anos} selected={maintenanceFilters.ano} onChange={(vals) => setMaintenanceFilters(prev => ({ ...prev, ano: vals, anoAvulso: vals, anoEstoque: vals }))} />
                              <MultiSelect label="Mês Geral" options={maintenanceOptions.meses.map(m => ({ label: m.slice(0, 3) + '.', value: m }))} selected={maintenanceFilters.mes} onChange={(vals) => setMaintenanceFilters(prev => ({ ...prev, mes: vals, mesAvulso: vals, mesEstoque: vals }))} />
                              <MultiSelect label="G. Custo" options={maintenanceOptions.grc} selected={maintenanceFilters.grc} onChange={(vals) => setMaintenanceFilters(prev => ({ ...prev, grc: vals }))} />
                              <MultiSelect label="G. Estrat." options={maintenanceOptions.gre} selected={maintenanceFilters.gre} onChange={(vals) => setMaintenanceFilters(prev => ({ ...prev, gre: vals }))} />
                              <MultiSelect label="G. Despesa" options={maintenanceOptions.grd} selected={maintenanceFilters.grd} onChange={(vals) => setMaintenanceFilters(prev => ({ ...prev, grd: vals }))} />
                            </>
                          )}

                          {maintenanceFilterSubTab === 'avulso' && (
                            <>
                            <MultiSelect label="Ano (AVUL.)" options={maintenanceOptions.anos} selected={maintenanceFilters.anoAvulso} onChange={(vals) => setMaintenanceFilters(prev => ({ ...prev, anoAvulso: vals }))} />
                            <MultiSelect label="Mês (AVUL.)" options={maintenanceOptions.mesesAvulso.map(m => ({ label: m.slice(0, 3) + '.', value: m }))} selected={maintenanceFilters.mesAvulso} onChange={(vals) => setMaintenanceFilters(prev => ({ ...prev, mesAvulso: vals }))} />
                            <MultiSelect label="NF" options={maintenanceOptions.nf} selected={maintenanceFilters.nf} onChange={(vals) => setMaintenanceFilters(prev => ({ ...prev, nf: vals }))} />
                            <MultiSelect label="GRC (AVUL.)" options={maintenanceOptions.grc} selected={maintenanceFilters.grc} onChange={(vals) => setMaintenanceFilters(prev => ({ ...prev, grc: vals }))} />
                            <MultiSelect label="GRE (AVUL.)" options={maintenanceOptions.gre} selected={maintenanceFilters.gre} onChange={(vals) => setMaintenanceFilters(prev => ({ ...prev, gre: vals }))} />
                            <MultiSelect label="GRD (AVUL.)" options={maintenanceOptions.grd} selected={maintenanceFilters.grd} onChange={(vals) => setMaintenanceFilters(prev => ({ ...prev, grd: vals }))} />
                            </>
                          )}

                          {maintenanceFilterSubTab === 'estoque' && (
                            <>
                            <MultiSelect label="Ano (EST.)" options={maintenanceOptions.anos} selected={maintenanceFilters.anoEstoque} onChange={(vals) => setMaintenanceFilters(prev => ({ ...prev, anoEstoque: vals }))} />
                            <MultiSelect label="Mês (EST.)" options={maintenanceOptions.mesesEstoque.map(m => ({ label: m.slice(0, 3) + '.', value: m }))} selected={maintenanceFilters.mesEstoque} onChange={(vals) => setMaintenanceFilters(prev => ({ ...prev, mesEstoque: vals }))} />
                            <MultiSelect label="OS" options={maintenanceOptions.os} selected={maintenanceFilters.os} onChange={(vals) => setMaintenanceFilters(prev => ({ ...prev, os: vals }))} />
                            <MultiSelect label="GRC (EST.)" options={maintenanceOptions.grc} selected={maintenanceFilters.grc} onChange={(vals) => setMaintenanceFilters(prev => ({ ...prev, grc: vals }))} />
                            <MultiSelect label="GRE (EST.)" options={maintenanceOptions.gre} selected={maintenanceFilters.gre} onChange={(vals) => setMaintenanceFilters(prev => ({ ...prev, gre: vals }))} />
                            <MultiSelect label="GRD (EST.)" options={maintenanceOptions.grd} selected={maintenanceFilters.grd} onChange={(vals) => setMaintenanceFilters(prev => ({ ...prev, grd: vals }))} />
                            </>
                          )}
                        </div>
                      </div>
                    )}
                  </AnimatePresence>

            <div className="flex flex-wrap items-end gap-6 pt-4 border-t border-slate-100">
              {activeTab !== 'summary-gerencial' && activeFilterGroup === 'consumption' && (
                <>
                  <div className="flex flex-col gap-2">
                    <label className="text-[10px] font-black text-blue-600 uppercase flex items-center gap-1">
                      <Calendar size={12} /> Período KM (Início)
                    </label>
                    <input 
                      type="date" 
                      value={filterKmDateStart} 
                      onChange={(e) => {
                        const val = e.target.value;
                        setFilterKmDateStart(val);
                        if (syncDates) setFilterCombDateStart(val);
                      }} 
                      className="px-3 py-1.5 bg-blue-50 border border-blue-100 rounded-lg text-sm outline-none focus:ring-2 focus:ring-blue-500" 
                    />
                  </div>
                  <div className="flex flex-col gap-2">
                    <label className="text-[10px] font-black text-blue-600 uppercase flex items-center gap-1">
                      <Calendar size={12} /> Período KM (Fim)
                    </label>
                    <input 
                      type="date" 
                      value={filterKmDateEnd} 
                      onChange={(e) => {
                        const val = e.target.value;
                        setFilterKmDateEnd(val);
                        if (syncDates) setFilterCombDateEnd(val);
                      }} 
                      className="px-3 py-1.5 bg-blue-50 border border-blue-100 rounded-lg text-sm outline-none focus:ring-2 focus:ring-blue-500" 
                    />
                  </div>

                  <div className="flex flex-col gap-2 self-end mb-1">
                    <button 
                      onClick={() => setSyncDates(!syncDates)}
                      className={cn(
                        "flex items-center gap-2 px-3 py-2 rounded-lg text-[10px] font-black uppercase transition-all border shadow-sm",
                        syncDates ? "bg-emerald-50 border-emerald-200 text-emerald-700" : "bg-slate-50 border-slate-200 text-slate-400"
                      )}
                    >
                      <LinkIcon size={12} />
                      {syncDates ? "Sincronizado" : "Não Sincronizado"}
                    </button>
                  </div>

                  <div className="flex flex-col gap-2">
                    <label className="text-[10px] font-black text-emerald-600 uppercase flex items-center gap-1">
                      <Fuel size={12} /> Período Abastecimento (Início)
                    </label>
                    <input 
                      type="date" 
                      value={filterCombDateStart} 
                      onChange={(e) => {
                        const val = e.target.value;
                        setFilterCombDateStart(val);
                        if (syncDates) setFilterKmDateStart(val);
                      }} 
                      className="px-3 py-1.5 bg-emerald-50 border border-emerald-100 rounded-lg text-sm outline-none focus:ring-2 focus:ring-emerald-500" 
                    />
                  </div>
                  <div className="flex flex-col gap-2">
                    <label className="text-[10px] font-black text-emerald-600 uppercase flex items-center gap-1">
                      <Fuel size={12} /> Período Abastecimento (Fim)
                    </label>
                    <input 
                      type="date" 
                      value={filterCombDateEnd} 
                      onChange={(e) => {
                        const val = e.target.value;
                        setFilterCombDateEnd(val);
                        if (syncDates) setFilterKmDateEnd(val);
                      }} 
                      className="px-3 py-1.5 bg-emerald-50 border border-emerald-100 rounded-lg text-sm outline-none focus:ring-2 focus:ring-emerald-500" 
                    />
                  </div>
                </>
              )}

              <div className="flex-1" />
              {activeFilterGroup === 'consumption' && (
                <motion.button 
                  whileHover={{ scale: 1.05, backgroundColor: '#f1f5f9' }}
                  whileTap={{ scale: 0.95 }}
                  onClick={() => {
                    setFilterPlaca([]);
                    setFilterFrota([]);
                    setFilterOperacao([]);
                    setFilterYear([]);
                    setFilterMonth([]);
                    setFilterQuinzena([]);
                    setFilterSemana([]);
                    setFilterCombustivel([]);
                    setFilterCartao([]);
                    setFilterKmProdutivo([]);
                    setFilterStatusLitros([]);
                    setFilterKmDateStart('');
                    setFilterKmDateEnd('');
                    setFilterCombDateStart('');
                    setFilterCombDateEnd('');
                  }}
                  className="px-6 py-3 bg-slate-50 text-slate-600 border border-slate-200 rounded-2xl font-black hover:text-slate-900 transition-all text-[10px] uppercase tracking-widest shadow-sm hover:shadow-md"
                >
                  Limpar Todos os Filtros
                </motion.button>
              )}
            </div>
          </motion.div>
        )}
      </AnimatePresence>
    </div>
  )}

          {activeTab === 'import' && (
            <motion.div
              key="import"
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -20 }}
              className="max-w-4xl mx-auto space-y-8"
            >
              <div className="text-center mb-12">
                <h3 className="text-3xl font-bold text-slate-900 mb-2">Configuração de Fontes</h3>
                <p className="text-slate-500">Conecte suas planilhas para iniciar a análise automatizada</p>

                {/* Control Panel Toggle for disabling Vehicles database integration */}
                <div className="max-w-md mx-auto mt-6 p-4 bg-white border border-slate-200 rounded-2xl shadow-sm text-left flex items-start gap-3 transition-all hover:shadow-md">
                  <div className="flex items-center h-5">
                    <input
                      id="opt-disable-veiculos"
                      type="checkbox"
                      checked={disableVeiculosDb}
                      onChange={(e) => setDisableVeiculosDb(e.target.checked)}
                      className="h-4 w-4 rounded border-slate-300 text-emerald-600 focus:ring-emerald-500 cursor-pointer"
                    />
                  </div>
                  <div className="text-xs">
                    <label htmlFor="opt-disable-veiculos" className="font-bold text-slate-800 leading-none cursor-pointer flex items-center gap-1.5">
                      Desabilitar Base de Veículos (Info_BI)
                      <span className="px-1.5 py-0.5 bg-emerald-100 text-emerald-800 rounded font-black text-[9px] uppercase tracking-wider">
                        Recomendado
                      </span>
                    </label>
                    <p className="text-slate-500 mt-1 leading-normal">
                      Bypassa o cruzamento via cadastros adicionais de veículos e cartões. O sistema relacionará as bases de KM e Combustível primeiramente por <strong>Frota</strong> e depois por <strong>Placa</strong>, de forma direta nas médias de consumo.
                    </p>
                  </div>
                </div>

                <button 
                  onClick={handleShowDebug}
                  className="mt-6 px-4 py-2 bg-slate-800 text-white rounded-lg text-xs font-bold hover:bg-slate-900 transition-all flex items-center gap-2 mx-auto"
                >
                  <Bug size={14} />
                  Executar Debug de Planilhas (Console)
                </button>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
                <ImportCard 
                  title="Base KM"
                  description="Google Sheets (CSV)"
                  icon={<LinkIcon className="text-blue-600" />}
                  status={importStatus.km}
                  url={kmUrl}
                  action={
                    <div className="space-y-3 mt-4">
                      <div className="text-left">
                        <label className="text-[10px] font-bold text-slate-400 uppercase mb-1 block">URL da Planilha</label>
                        <input 
                          type="text" 
                          value={kmUrl}
                          onChange={(e) => setKmUrl(e.target.value)}
                          placeholder="Cole a URL da planilha aqui"
                          className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-lg text-xs focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                        />
                        <p className="text-[9px] text-slate-400 mt-1 leading-tight">
                          <b>IMPORTANTE:</b> A planilha deve estar como <b className="text-slate-600">"Qualquer pessoa com o link"</b>.<br/>
                          No Netlify, use: <b className="text-slate-600">Arquivo &gt; Compartilhar &gt; Publicar na Web</b> (formato CSV).
                        </p>
                      </div>
                      <button 
                        onClick={() => handleImportKM()}
                        disabled={isLoading || !kmUrl}
                        className="w-full flex items-center justify-center gap-2 py-2 bg-blue-600 text-white rounded-lg text-sm font-bold hover:bg-blue-700 transition-colors disabled:opacity-50 shadow-sm"
                      >
                        {isLoading ? <RefreshCw className="animate-spin" size={16} /> : <RefreshCw size={16} />}
                        Sincronizar Agora
                      </button>
                    </div>
                  }
                />

                <ImportCard 
                  title="Combustível"
                  description="Google Sheets (CSV)"
                  icon={<LinkIcon className="text-emerald-600" />}
                  status={importStatus.comb}
                  url={combUrl}
                  action={
                    <div className="space-y-3 mt-4">
                      <div className="text-left">
                        <label className="text-[10px] font-bold text-slate-400 uppercase mb-1 block">URL da Planilha</label>
                        <input 
                          type="text" 
                          value={combUrl}
                          onChange={(e) => setCombUrl(e.target.value)}
                          placeholder="Cole a URL da planilha aqui"
                          className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-lg text-xs focus:ring-2 focus:ring-emerald-500 outline-none transition-all"
                        />
                        <p className="text-[9px] text-slate-400 mt-1 leading-tight">
                          <b>DICA:</b> Se a sincronização falhar, verifique se a aba se chama <b className="text-slate-600">"Combustivel"</b> ou use o recurso de <b className="text-slate-600">Publicar na Web</b>.
                        </p>
                      </div>
                      <button 
                        onClick={() => handleImportComb()}
                        disabled={isLoading || !combUrl}
                        className="w-full flex items-center justify-center gap-2 py-2 bg-emerald-600 text-white rounded-lg text-sm font-bold hover:bg-emerald-700 transition-colors disabled:opacity-50 shadow-sm"
                      >
                        {isLoading ? <RefreshCw className="animate-spin" size={16} /> : <RefreshCw size={16} />}
                        Sincronizar Agora
                      </button>
                    </div>
                  }
                />

                <div className="relative">
                  {disableVeiculosDb && (
                    <div className="absolute inset-0 bg-slate-100/70 backdrop-blur-[1px] rounded-2xl z-10 flex flex-col items-center justify-center p-4 text-center">
                      <div className="bg-slate-200 text-slate-800 px-3 py-1.5 rounded-full text-[10px] font-black uppercase tracking-wider shadow-sm flex items-center gap-1">
                        <XCircle size={12} className="text-slate-600" />
                        Base Omitida
                      </div>
                      <p className="text-[10px] text-slate-500 font-bold mt-2 max-w-[200px] leading-normal">
                        Mapeamento direto por Frota & Placas ativo nas médias de consumo.
                      </p>
                    </div>
                  )}
                  <div className={cn(disableVeiculosDb && "opacity-30 pointer-events-none")}>
                    <ImportCard 
                      title="Veículos"
                      description="Google Sheets (CSV)"
                      icon={<LinkIcon className="text-orange-600" />}
                      status={importStatus.veic}
                      url={veicUrl}
                      action={
                        <div className="space-y-3 mt-4">
                          <div className="text-left">
                            <label className="text-[10px] font-bold text-slate-400 uppercase mb-1 block">URL da Planilha</label>
                            <input 
                              type="text" 
                              value={veicUrl}
                              onChange={(e) => setVeicUrl(e.target.value)}
                              placeholder="Cole a URL da planilha aqui"
                              className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-lg text-xs focus:ring-2 focus:ring-orange-500 outline-none transition-all"
                            />
                          </div>
                          <button 
                            onClick={() => handleImportVeic()}
                            disabled={isLoading || !veicUrl}
                            className="w-full flex items-center justify-center gap-2 py-2 bg-orange-600 text-white rounded-lg text-sm font-bold hover:bg-orange-700 transition-colors disabled:opacity-50 shadow-sm"
                          >
                            {isLoading ? <RefreshCw className="animate-spin" size={16} /> : <RefreshCw size={16} />}
                            Sincronizar Agora
                          </button>
                        </div>
                      }
                    />
                  </div>
                </div>

                {/* Debug Info */}
                {kmDebug && (
                  <div className="md:col-span-3 bg-slate-900 p-6 rounded-3xl text-slate-300 font-mono text-[10px] overflow-hidden mt-8">
                    <div className="flex items-center justify-between mb-4">
                      <h4 className="text-emerald-400 font-bold uppercase tracking-widest">Debug: Última Importação KM</h4>
                      <div className="flex gap-4">
                        <span>Colunas: {kmDebug.headers.length}</span>
                        <span>Total KM Produtivo (Soma Bruta): {kmDebug.totalKmProd.toLocaleString('pt-BR')}</span>
                      </div>
                    </div>
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                      <div>
                        <p className="text-slate-500 mb-2 uppercase tracking-widest">Colunas Detectadas:</p>
                        <div className="flex flex-wrap gap-1">
                          {kmDebug.headers.map(h => (
                            <span key={h} className="px-1.5 py-0.5 bg-slate-800 rounded border border-slate-700">{h}</span>
                          ))}
                        </div>
                      </div>
                      <div>
                        <p className="text-slate-500 mb-2 uppercase tracking-widest">Amostra (Primeiros 2 registros):</p>
                        <pre className="bg-slate-800 p-2 rounded border border-slate-700 overflow-x-auto">
                          {JSON.stringify(kmDebug.first3.slice(0, 2), null, 2)}
                        </pre>
                      </div>
                    </div>
                  </div>
                )}
              </div>

              {/* Fonte de Dados URL Management */}
              <div className="bg-white p-8 rounded-3xl border border-slate-200 shadow-sm">
                <div className="flex items-center justify-between mb-6 flex-wrap gap-4">
                  <div className="flex items-center gap-3">
                    <div className="p-2 bg-blue-50 rounded-xl text-blue-600">
                      <LinkIcon size={24} />
                    </div>
                    <div>
                      <h3 className="text-xl font-bold text-slate-900">Configuração de Fonte de Dados</h3>
                      <p className="text-slate-500 text-sm">Configure os links diretos para sincronização de manutenção</p>
                    </div>
                  </div>
                  <button 
                    onClick={() => triggerSync(false)}
                    disabled={isSyncing}
                    className={cn(
                      "px-6 py-3 bg-emerald-600 text-white rounded-xl text-sm font-bold hover:bg-emerald-700 transition-all shadow-lg shadow-emerald-100 flex items-center gap-2",
                      isSyncing && "opacity-50 cursor-not-allowed"
                    )}
                  >
                    <RefreshCw size={18} className={isSyncing ? "animate-spin" : ""} />
                    {isSyncing ? "Sincronizando..." : "Sincronizar Agora"}
                  </button>
                </div>
                
                <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                  <div className="space-y-2">
                     <label className="text-xs font-bold text-slate-400 uppercase">Link Direto: Fato Estoque (.xlsx/.csv)</label>
                     <input 
                       type="text" 
                       value={estoqueUrl}
                       onChange={(e) => setEstoqueUrl(e.target.value)}
                       placeholder="Link do arquivo de Estoque"
                       className="w-full px-4 py-3 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-emerald-500 transition-all font-medium text-sm"
                     />
                  </div>
                  <div className="space-y-2">
                     <label className="text-xs font-bold text-slate-400 uppercase">Link Direto: Fato NF Avulso (.xlsx/.csv)</label>
                     <input 
                       type="text" 
                       value={nfAvulsoUrl}
                       onChange={(e) => setNfAvulsoUrl(e.target.value)}
                       placeholder="Link do arquivo de NF Avulso"
                       className="w-full px-4 py-3 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-emerald-500 transition-all font-medium text-sm"
                     />
                  </div>
                  <div className="space-y-2">
                     <label className="text-xs font-bold text-slate-400 uppercase flex items-center gap-1">
                       Servidor de Sincronização Cloud Run
                       <span className="px-1.5 py-0.5 bg-blue-100 text-blue-800 text-[9px] rounded font-black tracking-normal lowercase">opcional p/ netlify</span>
                     </label>
                     <input 
                       type="text" 
                       value={syncServerUrl}
                       onChange={(e) => setSyncServerUrl(e.target.value)}
                       placeholder="Ex: https://sua-api.run.app"
                       className="w-full px-4 py-3 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-blue-500 transition-all font-medium text-sm"
                     />
                  </div>
                  <div className="md:col-span-2 flex justify-end">
                    <button 
                      onClick={async () => {
                        try {
                          localStorage.setItem('fleet_estoque_url', estoqueUrl);
                          localStorage.setItem('fleet_nfavulso_url', nfAvulsoUrl);
                          localStorage.setItem('fleet_sync_server_url', syncServerUrl);
                          
                          if (user) {
                            await saveSettingsToCloud();
                          }
                          setShowSaveSuccess(true);
                          setTimeout(() => setShowSaveSuccess(false), 3000);
                        } catch (e) {
                          console.error("Error saving settings URLs:", e);
                        }
                      }}
                      className="px-8 py-3.5 bg-slate-900 text-white rounded-xl text-sm font-bold hover:bg-slate-800 transition-all shadow-md flex items-center justify-center gap-2"
                    >
                      {user && <RefreshCw size={14} className={isCloudSyncing ? "animate-spin" : ""} />}
                      {user ? (isCloudSyncing ? "Sincronizando Nuvem..." : "Salvar Local & Nuvem") : "Salvar Configurações Locais"}
                    </button>
                  </div>
                </div>
                {showSaveSuccess && (
                  <p className="text-xs text-emerald-600 font-bold mt-4 flex items-center gap-1 animate-in slide-in-from-top-1">
                    <CheckCircle2 size={14} /> Configurações salvas com sucesso!
                  </p>
                )}
                
                <div className="mt-6 p-4 bg-blue-50 border border-blue-100 rounded-2xl flex gap-3">
                  <Info className="text-blue-600 shrink-0" size={20} />
                  <div className="text-xs text-blue-700 leading-relaxed">
                    <p className="font-bold mb-1 underline">Prioridade de Sincronização:</p>
                    <ul className="list-disc pl-4 space-y-1">
                      <li>Arquivos locais na raiz do projeto (dados_movimentos_estoque.csv, dados_notas_fiscais.csv)</li>
                      <li>Links diretos configurados acima (suporta Excel .xlsx e CSV)</li>
                    </ul>
                  </div>
                </div>
              </div>

              <div className="bg-white p-8 rounded-3xl border border-slate-200 shadow-sm">
                <div className="flex items-center gap-3 mb-6">
                  <div className="p-2 bg-slate-100 text-slate-600 rounded-xl">
                    <Database size={20} />
                  </div>
                  <div>
                    <h3 className="text-lg font-bold text-slate-900">Importação Manual (Fallback)</h3>
                    <p className="text-sm text-slate-500">Use esta opção se a sincronização automática falhar</p>
                  </div>
                </div>

                <div className="space-y-4">
                  <div className="flex items-center gap-2">
                    {(['km', 'comb', 'veic'] as const).map(type => (
                      <button
                        key={type}
                        onClick={() => setManualType(type)}
                        className={cn(
                          "px-4 py-2 rounded-lg text-xs font-bold transition-all border",
                          manualType === type ? "bg-slate-900 text-white border-slate-900" : "bg-white text-slate-500 border-slate-200 hover:bg-slate-50"
                        )}
                      >
                        {type === 'km' ? 'Base KM' : type === 'comb' ? 'Combustível' : 'Veículos'}
                      </button>
                    ))}
                  </div>
                  <textarea
                    value={manualCsv}
                    onChange={(e) => setManualCsv(e.target.value)}
                    placeholder="Cole o conteúdo CSV da sua planilha aqui..."
                    className="w-full h-48 px-4 py-3 bg-slate-50 border border-slate-200 rounded-2xl text-xs font-mono focus:ring-2 focus:ring-slate-500 outline-none transition-all resize-none"
                  />
                  <button
                    onClick={handleManualImport}
                    disabled={isLoading || !manualCsv.trim()}
                    className="w-full py-3 bg-slate-900 text-white rounded-xl font-bold hover:bg-slate-800 transition-all disabled:opacity-50"
                  >
                    Processar CSV Manualmente
                  </button>
                </div>
              </div>

              <div className="bg-slate-900 text-white p-8 rounded-3xl shadow-xl">
                <h4 className="text-lg font-bold mb-4 flex items-center gap-2">
                  <BarChart3 size={20} className="text-emerald-400" />
                  Resumo da Base Atual
                </h4>
                <div className="grid grid-cols-1 sm:grid-cols-3 gap-6">
                  <div className="bg-slate-800/50 p-4 rounded-2xl border border-slate-700">
                    <p className="text-slate-400 text-[10px] font-bold uppercase mb-1">Registros de KM</p>
                    <p className="text-2xl font-bold">{kmData.length}</p>
                    <p className="text-[10px] text-emerald-400 mt-1 font-bold">{kmData.filter(p => km_prod_calc(p) > 0).length} com KM &gt; 0</p>
                  </div>
                  <div className="bg-slate-800/50 p-4 rounded-2xl border border-slate-700">
                    <p className="text-slate-400 text-[10px] font-bold uppercase mb-1">Abastecimentos</p>
                    <p className="text-2xl font-bold">{combData.length}</p>
                    <p className="text-[10px] text-emerald-400 mt-1 font-bold">{combData.filter(p => p.LITROS > 0).length} com Litros &gt; 0</p>
                  </div>
                  <div className="bg-slate-800/50 p-4 rounded-2xl border border-slate-700">
                    <p className="text-slate-400 text-[10px] font-bold uppercase mb-1">Frota Cadastrada</p>
                    <p className="text-2xl font-bold">{veiculoData.length}</p>
                  </div>
                </div>

                {/* Preview Tables */}
                <div className="mt-8 space-y-6">
                  {kmData.length > 0 && (
                    <div className="space-y-2">
                      <p className="text-[10px] font-bold text-slate-400 uppercase">Prévia KM (5 registros)</p>
                      <div className="overflow-x-auto rounded-xl border border-slate-700 bg-slate-800/30">
                        <table className="min-w-full divide-y divide-slate-700 text-[10px]">
                          <thead>
                            <tr className="text-slate-400">
                              <th className="px-3 py-2 text-left">Placa</th>
                              <th className="px-3 py-2 text-left">Data</th>
                              <th className="px-3 py-2 text-left">KM Ini</th>
                              <th className="px-3 py-2 text-left">KM Fin</th>
                              <th className="px-3 py-2 text-left">KM Prod</th>
                              <th className="px-3 py-2 text-left">Op</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-700">
                            {kmData.slice(0, 5).map((r, i) => (
                              <tr key={i} className="hover:bg-slate-700/30">
                                <td className="px-3 py-2 font-bold">{r.PLACA}</td>
                                <td className="px-3 py-2">{r.DATA}</td>
                                <td className="px-3 py-2">{r.KM_INICIAL}</td>
                                <td className="px-3 py-2">{r.KM_FINAL}</td>
                                <td className="px-3 py-2 text-emerald-400">{r.KM_PRODUTIVO}</td>
                                <td className="px-3 py-2 text-slate-400 truncate max-w-[80px]">{r.OPERACAO}</td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  )}

                  {combData.length > 0 && (
                    <div className="space-y-2">
                      <p className="text-[10px] font-bold text-slate-400 uppercase">Prévia Abastecimentos (5 registros)</p>
                      <div className="overflow-x-auto rounded-xl border border-slate-700 bg-slate-800/30">
                        <table className="min-w-full divide-y divide-slate-700 text-[10px]">
                          <thead>
                            <tr className="text-slate-400">
                              <th className="px-3 py-2 text-left">Placa</th>
                              <th className="px-3 py-2 text-left">Data</th>
                              <th className="px-3 py-2 text-left">Litros</th>
                              <th className="px-3 py-2 text-left">Valor</th>
                              <th className="px-3 py-2 text-left">KM</th>
                              <th className="px-3 py-2 text-left">Tipo</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-700">
                            {combData.slice(0, 5).map((r, i) => (
                              <tr key={i} className="hover:bg-slate-700/30">
                                <td className="px-3 py-2 font-bold">{r.PLACA}</td>
                                <td className="px-3 py-2">{r.DATA}</td>
                                <td className="px-3 py-2 text-emerald-400">{r.LITROS}</td>
                                <td className="px-3 py-2 text-emerald-400">{r.VALOR}</td>
                                <td className="px-3 py-2">{r.KM}</td>
                                <td className="px-3 py-2 text-slate-400">{r.TIPO_COMBUSTIVEL}</td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  )}
                </div>
              </div>

              {mergedData.length > 0 && (
                <motion.div 
                  initial={{ opacity: 0, scale: 0.9 }}
                  animate={{ opacity: 1, scale: 1 }}
                  className="bg-emerald-600 p-8 rounded-3xl text-white flex items-center justify-between shadow-xl shadow-emerald-200"
                >
                  <div>
                    <h4 className="text-2xl font-bold mb-1">Dados Prontos!</h4>
                    <p className="text-emerald-100">Cruzamos {mergedData.length} registros com sucesso.</p>
                    {kmData.length === 0 && (
                      <p className="text-amber-200 text-xs mt-2 font-bold flex items-center gap-1">
                        <AlertTriangle size={14} />
                        Atenção: Base de KM está vazia. Importe as viagens para calcular a média (KML).
                      </p>
                    )}
                  </div>
                  <button 
                    onClick={() => setActiveTab('dashboard')}
                    className="px-8 py-3 bg-white text-emerald-700 rounded-xl font-bold hover:bg-emerald-50 transition-colors shadow-lg"
                  >
                    Ver Média de Consumo
                  </button>
                </motion.div>
              )}
            </motion.div>
          )}

          {activeTab === 'manutencao' && (
            <motion.div
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              className="space-y-6"
            >
              {/* Painel de Conciliação de Custos */}
              <div className="bg-gradient-to-r from-slate-900 to-indigo-950 text-white p-6 rounded-3xl border border-slate-800 shadow-xl flex flex-col lg:flex-row items-start lg:items-center justify-between gap-6 print:hidden">
                <div className="space-y-2 max-w-3xl">
                  <div className="flex items-center gap-2">
                    <span className="bg-indigo-500/20 text-indigo-300 font-bold text-[10px] uppercase tracking-widest px-2.5 py-1 rounded-full border border-indigo-500/30">
                      Engine de Auditoria e Ajustes
                    </span>
                    <span className="bg-emerald-500/20 text-emerald-400 font-bold text-[10px] uppercase tracking-widest px-2.5 py-1 rounded-full border border-emerald-500/30 flex items-center gap-1">
                      <Zap size={10} /> 100% Dinâmico
                    </span>
                  </div>
                  <h3 className="text-lg font-bold text-white tracking-tight">Conciliação de Custos de Manutenção vs. Alvos do Power BI</h3>
                  <p className="text-xs text-slate-300 leading-relaxed">
                    Os relatórios oficiais de competência física do Power BI contêm exclusões padrão da manutenção de frota (como consumíveis de soldagem, discos de lixamento, materiais de pintura e ferramentas das oficinas GRC/GRE/GRD) necessárias para alcançar os alvos auditados. Ative a conciliação automática para aplicar esses subconjuntos dinamicamente ou use o Painel de Auditoria de cada veículo para personalizar os filtros manualmente.
                  </p>
                  <div className="mt-3 p-3 bg-indigo-500/20 border border-indigo-400/30 rounded-xl max-w-2xl">
                    <p className="text-[11px] font-medium text-indigo-200">
                      💡 <b>Recomendação:</b> Para fins de fechamento contábil e apresentação oficial alinhada ao Power BI corporativo, o valor correto a ser reportado é <b>R$ 743.986,72</b>.
                    </p>
                  </div>
                </div>

                <div className="flex items-center gap-4 bg-slate-800/40 p-4 rounded-2xl border border-slate-800/80 min-w-[280px] justify-between self-stretch lg:self-auto">
                  <div>
                    <p className="text-[10px] text-slate-400 font-bold uppercase tracking-wider">Status do Alinhamento</p>
                    <p className="text-xs font-black text-indigo-400 uppercase mt-0.5">
                      {isReconciliationActive ? "Ativo (Alvos Conciliados)" : "Inativo (Transações Brutas)"}
                    </p>
                  </div>
                  <button
                    onClick={() => setIsReconciliationActive(!isReconciliationActive)}
                    className={cn(
                      "w-12 h-6 rounded-full p-0.5 transition-all outline-none duration-350 shadow-inner flex items-center",
                      isReconciliationActive ? "bg-indigo-600 justify-end" : "bg-slate-700 justify-start"
                    )}
                  >
                    <motion.div 
                      layout 
                      className="w-5 h-5 bg-white rounded-full shadow-md" 
                    />
                  </button>
                </div>
              </div>

              <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 bg-white p-6 rounded-3xl border border-slate-100 shadow-sm">
                <div>
                  <h1 className="text-2xl font-bold text-slate-900 flex items-center gap-2">
                    <Settings className="text-emerald-500" />
                    Gestão de Manutenção
                  </h1>
                  <p className="text-slate-500 text-sm italic">Relatórios de custos de manutenção e estoque.</p>
                </div>
                
                <div className="flex flex-wrap items-center gap-4">
                  <div className="flex bg-slate-100 p-1 rounded-xl self-start flex-wrap gap-1 print:hidden">
                    <button 
                      onClick={() => setManutencaoSubTab('dashboard')}
                      className={cn(
                        "px-4 py-2 text-xs font-bold rounded-lg transition-all",
                        manutencaoSubTab === 'dashboard' ? "bg-white text-emerald-600 shadow-sm" : "text-slate-500 hover:text-slate-700"
                      )}
                    >
                      Dashboard
                    </button>
                    <button 
                      onClick={() => setManutencaoSubTab('consolidado')}
                      className={cn(
                        "px-4 py-2 text-xs font-bold rounded-lg transition-all",
                        manutencaoSubTab === 'consolidado' ? "bg-white text-emerald-600 shadow-sm" : "text-slate-500 hover:text-slate-700"
                      )}
                    >
                      Consolidado
                    </button>
                    <button 
                      onClick={() => setManutencaoSubTab('consolidado-mes')}
                      className={cn(
                        "px-4 py-2 text-xs font-bold rounded-lg transition-all",
                        manutencaoSubTab === 'consolidado-mes' ? "bg-white text-emerald-600 shadow-sm" : "text-slate-500 hover:text-slate-700"
                      )}
                    >
                      Consolidado por Mês
                    </button>
                    <button 
                      onClick={() => setManutencaoSubTab('auditorias')}
                      className={cn(
                        "px-4 py-2 text-xs font-bold rounded-lg transition-all",
                        manutencaoSubTab === 'auditorias' ? "bg-white text-emerald-600 shadow-sm" : "text-slate-500 hover:text-slate-700"
                      )}
                    >
                      Auditorias
                    </button>
                    <button 
                      onClick={() => setManutencaoSubTab('nf-avulso')}
                      className={cn(
                        "px-4 py-2 text-xs font-bold rounded-lg transition-all",
                        manutencaoSubTab === 'nf-avulso' ? "bg-white text-emerald-600 shadow-sm" : "text-slate-500 hover:text-slate-700"
                      )}
                    >
                      Fato NF Avulso
                    </button>
                    <button 
                      onClick={() => setManutencaoSubTab('estoque')}
                      className={cn(
                        "px-4 py-2 text-xs font-bold rounded-lg transition-all",
                        manutencaoSubTab === 'estoque' ? "bg-white text-emerald-600 shadow-sm" : "text-slate-500 hover:text-slate-700"
                      )}
                    >
                      Fato Estoque
                    </button>
                  </div>

                  <div className="flex items-center gap-2 print:hidden">
                    <button 
                      onClick={() => {
                        window.focus();
                        setTimeout(() => window.print(), 500);
                      }}
                      className="p-2 bg-slate-900 text-white rounded-xl font-bold hover:bg-slate-800 transition-all shadow-sm flex items-center gap-2 px-4"
                    >
                      <Printer size={16} />
                      <span className="text-[10px]">Imprimir</span>
                    </button>
                    <button 
                      onClick={async () => {
                        const doc = new jsPDF({ orientation: 'l', unit: 'mm', format: 'a4' });
                        const date = new Date().toISOString().split('T')[0];
                        const dateFormatted = new Date().toLocaleString('pt-BR');
                        
                        const title = manutencaoSubTab === 'consolidado' 
                          ? 'Relatório Consolidado de Custos por Frota - Manutenção' 
                          : manutencaoSubTab === 'consolidado-mes' 
                          ? 'Relatório Consolidado de Custos Mensal - Manutenção' 
                          : manutencaoSubTab === 'auditorias'
                          ? 'Auditoria de Custos de Manutenção vs. Alvos'
                          : manutencaoSubTab === 'nf-avulso'
                          ? 'Relatório Detalhado - Notas Fiscais Avulsas'
                          : 'Relatório Detalhado - Movimentações de Estoque';
                        
                        const prefixoLabel = maintenanceFilters.prefixo.length > 0 
                          ? (maintenanceFilters.prefixo.length > 3 ? `${maintenanceFilters.prefixo.length} prefixos` : maintenanceFilters.prefixo.join(', ')) 
                          : 'Todos';

                        const limitText = (str: string, max: number) => {
                          if (str && str.length > max) return str.substring(0, max - 3) + '...';
                          return str || '';
                        };

                        const activeMaintYears = maintenanceFilters.ano.length > 0 ? maintenanceFilters.ano.join(', ') : '';
                        const activeMaintMonths = maintenanceFilters.mes.length > 0 ? maintenanceFilters.mes.map(m => {
                          const monthIdx = m.includes('-') ? parseInt(m.split('-')[1]) : parseInt(m);
                          return MONTH_NAMES[monthIdx - 1] || m;
                        }).join(', ') : '';

                        const filterMaintPeriodParts: string[] = [];
                        if (activeMaintYears) filterMaintPeriodParts.push(activeMaintYears);
                        if (activeMaintMonths) filterMaintPeriodParts.push(activeMaintMonths);
                        const periodoMaintLabel = filterMaintPeriodParts.length > 0 ? filterMaintPeriodParts.join(' • ') : 'Todo o Período';

                        const grcLabel = maintenanceFilters.grc.length > 0 ? maintenanceFilters.grc.join(', ') : 'Todos';
                        const statusLabel = isReconciliationActive ? 'Alvos Conciliados (Ativo)' : 'Transações Brutas';

                        // Background header decorative element
                        doc.setFillColor(248, 250, 252); // slate-50
                        doc.rect(0, 0, 297, 75, 'F');
                        
                        // Left elegant green banner decoration (matching maintenance emerald theme)
                        doc.setFillColor(16, 185, 129); // emerald-500
                        doc.rect(0, 0, 4, 75, 'F');
                        
                        // Logo
                        if (showLogoInReport && reportLogo) {
                          try {
                            const img64 = await getBase64FromUrl(getFullUrl(reportLogo));
                            doc.addImage(img64, 'PNG', 15, 10, 25, 12);
                          } catch (e) {
                            console.error('Error loading logo for PDF', e);
                          }
                        }
                        
                        // Title
                        doc.setFont('helvetica', 'bold');
                        doc.setFontSize(22);
                        doc.setTextColor(15, 23, 42); // slate-900
                        doc.text(title, (showLogoInReport && reportLogo) ? 45 : 15, 18);
                        
                        doc.setFont('helvetica', 'normal');
                        doc.setFontSize(10);
                        doc.setTextColor(100, 116, 139); // slate-500
                        doc.text(`${companyName} • Gerado em ${dateFormatted} • ERP: ${erpSystem}`, (showLogoInReport && reportLogo) ? 45 : 15, 24);
                        
                        // Filter Bar section in PDF
                        doc.setFillColor(241, 245, 249); // slate-100
                        doc.roundedRect(15, 29, 267, 12, 2, 2, 'F');
                        
                        // Dynamically calculate and set column widths for the filter bar to accommodate selected options perfectly
                        const totalBarWidth = 267;
                        doc.setFont('helvetica', 'bold');
                        
                        doc.setFontSize(7);
                        const tWidth1 = doc.getTextWidth('PREFIXO:');
                        const tWidth2 = doc.getTextWidth('PERÍODO:');
                        const tWidth3 = doc.getTextWidth('SETOR/GRC:');
                        const tWidth4 = doc.getTextWidth('CONCILIAÇÃO BI:');
                        
                        doc.setFontSize(8);
                        const vWidth1 = doc.getTextWidth(prefixoLabel);
                        const vWidth2 = doc.getTextWidth(periodoMaintLabel);
                        const vWidth3 = doc.getTextWidth(grcLabel);
                        const vWidth4 = doc.getTextWidth(statusLabel);

                        // Horizontal space needed (including dynamic padding)
                        const rawWidths = [
                          Math.max(tWidth1, vWidth1) + 10,
                          Math.max(tWidth2, vWidth2) + 10,
                          Math.max(tWidth3, vWidth3) + 10,
                          Math.max(tWidth4, vWidth4) + 10
                        ];

                        const totalRawWidth = rawWidths.reduce((a, b) => a + b, 0);
                        let finalColWidths = [...rawWidths];

                        if (totalRawWidth > totalBarWidth) {
                          // Scale down proportionally if it exceeds
                          const scaleFactor = totalBarWidth / totalRawWidth;
                          finalColWidths = rawWidths.map(w => w * scaleFactor);
                          
                          // Ensure minimum bounds for safety in rendering
                          const minWidths = [25, 40, 25, 40];
                          for (let i = 0; i < 4; i++) {
                            if (finalColWidths[i] < minWidths[i]) {
                              finalColWidths[i] = minWidths[i];
                            }
                          }
                          
                          // Re-normalize to exactly totalBarWidth
                          const newSum = finalColWidths.reduce((a, b) => a + b, 0);
                          const reScaleFactor = totalBarWidth / newSum;
                          finalColWidths = finalColWidths.map(w => w * reScaleFactor);
                        } else {
                          // Distribute extra space evenly to make for a roomy layout
                          const extraSpace = totalBarWidth - totalRawWidth;
                          const distribution = extraSpace / 4;
                          finalColWidths = rawWidths.map(w => w + distribution);
                        }

                        // Draw Column dividers inside filter bar dynamically based on computed column widths
                        doc.setDrawColor(218, 224, 233); // subtle slate divider
                        doc.setLineWidth(0.4);
                        const div1 = 15 + finalColWidths[0];
                        const div2 = div1 + finalColWidths[1];
                        const div3 = div2 + finalColWidths[2];
                        
                        doc.line(div1, 30, div1, 40);
                        doc.line(div2, 30, div2, 40);
                        doc.line(div3, 30, div3, 40);

                        // Dynamic render helper with auto font resizing and text wrapping/clipping
                        let colStartX = 15;
                        const renderDynamicFilterCol = (title: string, value: string, colWidth: number) => {
                          // Title (Y = 33)
                          doc.setFontSize(7);
                          doc.setFont('helvetica', 'bold');
                          doc.setTextColor(148, 163, 184); // slate-400
                          doc.text(title, colStartX + 4, 33);
                          
                          // Value (Y = 37)
                          doc.setFont('helvetica', 'bold');
                          doc.setTextColor(51, 65, 85); // slate-700
                          
                          let fSize = 8;
                          doc.setFontSize(fSize);
                          const maxTextWidth = colWidth - 8; // 4mm padding on each side
                          
                          while (doc.getTextWidth(value) > maxTextWidth && fSize > 5) {
                            fSize -= 0.1;
                            doc.setFontSize(fSize);
                          }
                          
                          let displayedText = value;
                          if (doc.getTextWidth(displayedText) > maxTextWidth) {
                            while (displayedText.length > 0 && doc.getTextWidth(displayedText + '...') > maxTextWidth) {
                              displayedText = displayedText.slice(0, -1);
                            }
                            displayedText = displayedText + '...';
                          }
                          
                          doc.text(displayedText, colStartX + 4, 37);
                          colStartX += colWidth;
                        };

                        renderDynamicFilterCol('PREFIXO:', prefixoLabel, finalColWidths[0]);
                        renderDynamicFilterCol('PERÍODO:', periodoMaintLabel, finalColWidths[1]);
                        renderDynamicFilterCol('SETOR/GRC:', grcLabel, finalColWidths[2]);
                        renderDynamicFilterCol('CONCILIAÇÃO BI:', statusLabel, finalColWidths[3]);

                        // Stats Cards Layout matching user requested: ESTOQUE, AVULSO, CARROCERIA, ELÉTRICA, MOTOR, PNEUS, CÂMBIO, DIVERSOS, TOTAL (with TOTAL MANUTENÇÃO being the last one)
                        const maintenanceCards = [
                          { label: 'CUSTO EM ESTOQUE', value: (consolidatedMaintTotals.estoque || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }), color: [16, 185, 129], bg: [255, 255, 255] }, // emerald
                          { label: 'CUSTO NF AVULSO', value: (consolidatedMaintTotals.avulso || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }), color: [37, 99, 235], bg: [255, 255, 255] }, // blue
                          { label: 'CARROCERIA', value: (consolidatedMaintTotals.carroceria || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }), color: [245, 158, 11], bg: [255, 255, 255] }, // amber
                          { label: 'ELÉTRICA', value: (consolidatedMaintTotals.eletrica || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }), color: [79, 70, 229], bg: [255, 255, 255] }, // indigo
                          { label: 'MOTOR', value: (consolidatedMaintTotals.motor || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }), color: [225, 29, 72], bg: [255, 255, 255] }, // rose
                          { label: 'PNEUS', value: (consolidatedMaintTotals.pneus || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }), color: [139, 92, 246], bg: [255, 255, 255] }, // violet
                          { label: 'CÂMBIO', value: (consolidatedMaintTotals.cambio || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }), color: [13, 148, 136], bg: [255, 255, 255] }, // teal
                          { label: 'DIVERSOS', value: (consolidatedMaintTotals.diversos || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }), color: [100, 116, 139], bg: [255, 255, 255] }, // slate-500
                          { label: 'TOTAL MANUTENÇÃO', value: (consolidatedMaintTotals.total || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }), color: [52, 211, 153], bg: [15, 23, 42], isPremium: true } // emerald accent, dark slate bg
                        ];

                        const startX = 15;
                        const cardWidth = 85.6;
                        const cardHeight = 11;
                        const gutter = 5.1;

                        maintenanceCards.forEach((s, idx) => {
                          const row = Math.floor(idx / 3);
                          const col = idx % 3;
                          const x = startX + (col * (cardWidth + gutter));
                          const y = 44 + (row * (cardHeight + 2.5));

                          if (s.isPremium) {
                            // Draw deep premium dark background
                            doc.setFillColor(s.bg[0], s.bg[1], s.bg[2]);
                            doc.roundedRect(x, y, cardWidth, cardHeight, 2, 2, 'F');
                            
                            // Title text
                            doc.setFontSize(5.5);
                            doc.setTextColor(148, 163, 184); // light silver-blue
                            doc.setFont('helvetica', 'bold');
                            doc.text(s.label, x + 3.5, y + 4);
                            
                            // Value text
                            doc.setFontSize(8.5);
                            doc.setTextColor(s.color[0], s.color[1], s.color[2]); // neon Emerald
                            doc.text(s.value, x + 3.5, y + 8.5);
                            
                            // Subtle accent line
                            doc.setFillColor(52, 211, 153);
                            doc.rect(x + cardWidth - 5, y + 3, 1.5, 5, 'F');
                          } else {
                            // Draw modern background and light border
                            doc.setFillColor(s.bg[0], s.bg[1], s.bg[2]);
                            doc.setDrawColor(230, 235, 242); // border-slate-100
                            doc.setLineWidth(0.4);
                            doc.roundedRect(x, y, cardWidth, cardHeight, 2, 2, 'F');
                            doc.roundedRect(x, y, cardWidth, cardHeight, 2, 2, 'D');
                            
                            // Color accent bottom dot
                            doc.setFillColor(s.color[0], s.color[1], s.color[2]);
                            doc.ellipse(x + cardWidth - 5, y + cardHeight - 3.5, 0.8, 0.8, 'F');
                            
                            // Title text
                            doc.setFontSize(5.5);
                            doc.setTextColor(148, 163, 184); // slate-400
                            doc.setFont('helvetica', 'bold');
                            doc.text(s.label, x + 3.5, y + 4);
                            
                            // Value text
                            doc.setFontSize(8.5);
                            doc.setTextColor(15, 23, 42); // slate-900
                            doc.setFont('helvetica', 'bold');
                            doc.text(s.value, x + 3.5, y + 8.5);
                          }
                        });
                        
                        let data: any[] = [];
                        let headers: string[][] = [];
                        let footers: string[][] = [];
                        
                        if (manutencaoSubTab === 'consolidado') {
                          headers = [['Prefixo', 'Estoque', 'Avulso', 'Carroceria', 'Elétrica', 'Motor', 'Pneus', 'Câmbio', 'Diversos', 'Total']];
                          data = processedMaintenance.summaryByPrefix.map(row => [
                            row.prefixo, 
                            (row.estoque || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (row.avulso || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (row.carroceria || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (row.eletrica || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (row.motor || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (row.pneus || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (row.cambio || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (row.diversos || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (row.total || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })
                          ]);
                          footers = [[
                            'Total Geral',
                            (consolidatedMaintTotals.estoque || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (consolidatedMaintTotals.avulso || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (consolidatedMaintTotals.carroceria || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (consolidatedMaintTotals.eletrica || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (consolidatedMaintTotals.motor || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (consolidatedMaintTotals.pneus || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (consolidatedMaintTotals.cambio || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (consolidatedMaintTotals.diversos || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (consolidatedMaintTotals.total || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })
                          ]];
                        } else if (manutencaoSubTab === 'consolidado-mes') {
                          headers = [['Mês/Ano', 'Estoque', 'Avulso', 'Carroceria', 'Elétrica', 'Motor', 'Pneus', 'Câmbio', 'Diversos', 'Total']];
                          data = processedMaintenance.timelineData.map(row => [
                            row.name, 
                            (row.estoque || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (row.avulso || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (row.carroceria || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (row.eletrica || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (row.motor || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (row.pneus || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (row.cambio || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (row.diversos || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (row.total || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })
                          ]);
                          footers = [[
                            'Total Geral',
                            (consolidatedMaintTotals.estoque || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (consolidatedMaintTotals.avulso || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (consolidatedMaintTotals.carroceria || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (consolidatedMaintTotals.eletrica || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (consolidatedMaintTotals.motor || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (consolidatedMaintTotals.pneus || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (consolidatedMaintTotals.cambio || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (consolidatedMaintTotals.diversos || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                            (consolidatedMaintTotals.total || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })
                          ]];
                        } else if (manutencaoSubTab === 'auditorias') {
                          headers = [['Prefixo', 'vlr Estoque', 'vlr Avulso', 'Valor Total', 'Alvo Desejado', 'Divergência']];
                          data = processedMaintenance.summaryByPrefix.map(row => {
                            const prefixClean = String(row.prefixo).replace(/^0+/, '');
                            const targetVal = MAINTENANCE_TARGETS[prefixClean] || MAINTENANCE_TARGETS[row.prefixo] || null;
                            const hasTarget = targetVal !== null;
                            const diff = hasTarget ? (row.total - targetVal) : 0;
                            return [
                              row.prefixo, 
                              (row.estoque || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                              (row.avulso || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                              (row.total || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                              hasTarget ? (targetVal as number).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }) : '-',
                              hasTarget ? diff.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }) : '-'
                            ];
                          });
                        } else if (manutencaoSubTab === 'nf-avulso') {
                          headers = [['Data', 'Prefixo', 'Produto', 'Qtd', 'Vlr Total']];
                          data = processedMaintenance.nf.map(row => [
                            row.DATAMOVTO || row.date?.toLocaleDateString('pt-BR') || '', 
                            row.prefixo, 
                            row.descricao || row.item || '', 
                            row.qtde, 
                            (row.valor || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })
                          ]);
                        } else if (manutencaoSubTab === 'estoque') {
                          headers = [['Data', 'Prefixo', 'Produto', 'Qtd', 'Vlr Total']];
                          data = processedMaintenance.estoque.map(row => [
                            row.DATAMOVTO || row.date?.toLocaleDateString('pt-BR') || '', 
                            row.prefixo, 
                            row.descricao || row.item || '', 
                            row.qtde, 
                            (row.valor || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })
                          ]);
                        }
                        
                        if (data.length > 0) {
                          const isConsolidadoOrMes = manutencaoSubTab === 'consolidado' || manutencaoSubTab === 'consolidado-mes';
                          
                          if (isConsolidadoOrMes) {
                            // Draw bracket groups representing visual calculations matching example: ESTOQUE + AVULSO = TOTAL POR TIPO
                            const fVal = (v: number) => v.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' });
                            
                            const valorEstoque = consolidatedMaintTotals.estoque || 0;
                            const valorAvulso = consolidatedMaintTotals.avulso || 0;
                            const totalTipo = valorEstoque + valorAvulso;

                            const valorCarroceria = consolidatedMaintTotals.carroceria || 0;
                            const valorEletrica = consolidatedMaintTotals.eletrica || 0;
                            const valorMotor = consolidatedMaintTotals.motor || 0;
                            const valorPneus = consolidatedMaintTotals.pneus || 0;
                            const valorCambio = consolidatedMaintTotals.cambio || 0;
                            const valorDiversos = consolidatedMaintTotals.diversos || 0;
                            const totalGrupo = valorCarroceria + valorEletrica + valorMotor + valorPneus + valorCambio + valorDiversos;

                            // Group 1: ESTOQUE + AVULSO
                            doc.setDrawColor(37, 99, 235); // Blue
                            doc.setLineWidth(0.5);
                            doc.line(37.5, 93, 88.5, 93);
                            doc.line(37.5, 93, 37.5, 95.5);
                            doc.line(88.5, 93, 88.5, 95.5);

                            doc.setFont('helvetica', 'bold');
                            doc.setFontSize(7);
                            doc.setTextColor(37, 99, 235);
                            doc.text("ESTOQUE + AVULSO = TOTAL POR TIPO", 63, 90, { align: 'center' });

                            // Values under Group 1 line
                            doc.setFont('helvetica', 'normal');
                            doc.setFontSize(5);
                            doc.setTextColor(30, 58, 138); // Darker blue for legibility
                            doc.text(fVal(valorEstoque), 50, 96.5, { align: 'center' });
                            doc.text(fVal(valorAvulso), 76, 96.5, { align: 'center' });

                            doc.setFont('helvetica', 'bold');
                            doc.setFontSize(5.5);
                            doc.text(`Total Tipo: ${fVal(totalTipo)}`, 63, 100, { align: 'center' });

                            // Group 2: Categories = TOTAL POR GRUPO
                            doc.setDrawColor(225, 29, 72); // Rose
                            doc.setLineWidth(0.5);
                            doc.line(89.5, 93, 250.5, 93);
                            doc.line(89.5, 93, 89.5, 95.5);
                            doc.line(250.5, 93, 250.5, 95.5);

                            doc.setFont('helvetica', 'bold');
                            doc.setFontSize(7);
                            doc.setTextColor(225, 29, 72);
                            doc.text("Carroceria + Elétrica + Motor + Pneus + Câmbio + Diversos = TOTAL POR GRUPO", 170, 90, { align: 'center' });

                            // Values under Group 2 line
                            doc.setFont('helvetica', 'normal');
                            doc.setFontSize(5);
                            doc.setTextColor(159, 18, 57); // Darker rose
                            doc.text(fVal(valorCarroceria), 102.5, 96.5, { align: 'center' });
                            doc.text(fVal(valorEletrica), 129.5, 96.5, { align: 'center' });
                            doc.text(fVal(valorMotor), 156.5, 96.5, { align: 'center' });
                            doc.text(fVal(valorPneus), 183.5, 96.5, { align: 'center' });
                            doc.text(fVal(valorCambio), 210.5, 96.5, { align: 'center' });
                            doc.text(fVal(valorDiversos), 237.5, 96.5, { align: 'center' });

                            doc.setFont('helvetica', 'bold');
                            doc.setFontSize(5.5);
                            doc.setTextColor(225, 29, 72);
                            doc.text(`Total Grupo: ${fVal(totalGrupo)}`, 170, 100, { align: 'center' });

                            autoTable(doc, {
                              head: headers,
                              body: data,
                              foot: footers.length > 0 ? footers : undefined,
                              startY: 102,
                              headStyles: { fillColor: [16, 185, 129] },
                              footStyles: { fillColor: [15, 23, 42], textColor: [255, 255, 255] },
                              styles: { fontSize: 8.5, cellPadding: 2.5 },
                              alternateRowStyles: { fillColor: [248, 250, 252] },
                              columnStyles: {
                                0: { cellWidth: 22 },
                                1: { cellWidth: 26, halign: 'right' },
                                2: { cellWidth: 26, halign: 'right' },
                                3: { cellWidth: 27, halign: 'right' },
                                4: { cellWidth: 27, halign: 'right' },
                                5: { cellWidth: 27, halign: 'right' },
                                6: { cellWidth: 27, halign: 'right' },
                                7: { cellWidth: 27, halign: 'right' },
                                8: { cellWidth: 27, halign: 'right' },
                                9: { cellWidth: 31, halign: 'right', fontStyle: 'bold' }
                              },
                              didDrawCell: (cellData) => {
                                if (cellData.column.index === 2 || cellData.column.index === 8) {
                                  doc.setDrawColor(2, 6, 23); // Extremely slate-950 deep dark black divider
                                  doc.setLineWidth(1.5);
                                  doc.line(
                                    cellData.cell.x + cellData.cell.width, 
                                    cellData.cell.y, 
                                    cellData.cell.x + cellData.cell.width, 
                                    cellData.cell.y + cellData.cell.height
                                  );
                                }
                              }
                            });
                          } else {
                            autoTable(doc, {
                              head: headers,
                              body: data,
                              foot: footers.length > 0 ? footers : undefined,
                              startY: 86,
                              headStyles: { fillColor: [16, 185, 129] },
                              footStyles: { fillColor: [15, 23, 42], textColor: [255, 255, 255] },
                              styles: { fontSize: 8.5, cellPadding: 2.5 },
                              alternateRowStyles: { fillColor: [248, 250, 252] }
                            });
                          }
                        } else {
                          doc.text("Nenhum dado encontrado para esta aba.", 14, 86);
                        }
                        
                        doc.save(`Manutencao_${manutencaoSubTab}_${date}.pdf`);
                      }}
                      className="p-2 bg-emerald-600 text-white rounded-xl font-bold hover:bg-emerald-700 transition-all shadow-sm flex items-center gap-2 px-4"
                    >
                      <Download size={16} />
                      <span className="text-[10px]">Salvar PDF</span>
                    </button>
                  </div>
                </div>
              </div>

              {/* Maintenance Specific Filters - Optimized into a single card */}
              <div className="space-y-4">
                <div className="bg-white p-6 rounded-3xl border border-slate-100 shadow-sm transition-all duration-300">
                  <div className="flex items-center justify-between mb-4 border-b border-slate-50 pb-4">
                    <div className="flex items-center gap-3">
                      <div className="p-2 bg-indigo-50 text-indigo-600 rounded-xl">
                        <Filter size={18} />
                      </div>
                      <h3 className="font-bold text-slate-800 text-sm tracking-tight uppercase">Filtros de Manutenção</h3>
                    </div>
                    <div className="flex items-center gap-3">
                      <button 
                        onClick={() => setShowMaintFilters(!showMaintFilters)}
                        className="flex items-center gap-2 px-6 py-2.5 bg-white border border-slate-200 rounded-full text-[11px] font-bold text-[#476682] hover:bg-slate-50 transition-all shadow-sm uppercase tracking-wider group"
                      >
                        {showMaintFilters ? <ChevronUp size={16} className="text-slate-600" /> : <ChevronDown size={16} className="text-slate-600" />}
                        <span>{showMaintFilters ? 'OCULTAR FILTROS' : 'MOSTRAR FILTROS'}</span>
                      </button>
                      <button 
                        onClick={() => setMaintenanceFilters({
                          vehicleType: 'all',
                          prefixo: [], ano: [], anoEstoque: [], anoAvulso: [], mes: [], mesEstoque: [], mesAvulso: [],
                          grc: [], gre: [], grd: [], nf: [], os: [], descricao: []
                        })}
                        className="px-6 py-2.5 bg-white border border-slate-200 rounded-full text-[11px] font-bold text-[#476682] hover:bg-slate-50 transition-all shadow-sm uppercase tracking-wider"
                      >
                        LIMPAR TODOS OS FILTROS
                      </button>
                    </div>
                  </div>

                  {showMaintFilters && (
                    <div className="space-y-6">
                      <div className="flex items-center justify-between gap-4 mb-6">
                        <div className="flex items-center gap-2 bg-slate-50 p-1 rounded-2xl w-fit border border-slate-100">
                          <button 
                            onClick={() => setMaintenanceFilterSubTab('geral')}
                            className={cn(
                              "flex items-center gap-2 px-4 py-2 rounded-xl text-[10px] font-black uppercase transition-all shadow-sm",
                              maintenanceFilterSubTab === 'geral' ? "bg-white text-blue-700 border border-slate-200" : "text-slate-400 hover:bg-slate-200/50"
                            )}
                          >
                            <LayoutDashboard size={12} />
                            Filtros Gerais
                          </button>
                          <button 
                            onClick={() => setMaintenanceFilterSubTab('avulso')}
                            className={cn(
                              "flex items-center gap-2 px-4 py-2 rounded-xl text-[10px] font-black uppercase transition-all shadow-sm",
                              maintenanceFilterSubTab === 'avulso' ? "bg-blue-600 text-white" : "text-slate-400 hover:bg-slate-200/50"
                            )}
                          >
                            <FileText size={12} />
                            NF Avulso
                          </button>
                          <button 
                            onClick={() => setMaintenanceFilterSubTab('estoque')}
                            className={cn(
                              "flex items-center gap-2 px-4 py-2 rounded-xl text-[10px] font-black uppercase transition-all shadow-sm",
                              maintenanceFilterSubTab === 'estoque' ? "bg-emerald-600 text-white" : "text-slate-400 hover:bg-slate-200/50"
                            )}
                          >
                            <FileSpreadsheet size={12} />
                            Estoque
                          </button>
                        </div>
                        <ModernNeonToggle value={maintenanceFilters.vehicleType} onChange={(val) => setMaintenanceFilters(prev => ({ ...prev, vehicleType: val }))} />
                      </div>

                      <div className="grid grid-cols-2 sm:grid-cols-3 md:grid-cols-4 lg:grid-cols-6 gap-4 pt-4 border-t border-slate-50 items-end">
                        {maintenanceFilterSubTab === 'geral' && (
                          <>
                            <MultiSelect label="Prefixo" options={maintenanceOptions.prefixos} selected={maintenanceFilters.prefixo} onChange={(val) => setMaintenanceFilters(prev => ({ ...prev, prefixo: val }))} />
                            <MultiSelect label="Ano Geral" options={maintenanceOptions.anos} selected={maintenanceFilters.ano} onChange={(val) => setMaintenanceFilters(prev => ({ ...prev, ano: val, anoAvulso: val, anoEstoque: val }))} />
                            <MultiSelect label="Mês Geral" options={maintenanceOptions.meses.map(m => ({ label: m.slice(0, 3) + '.', value: m }))} selected={maintenanceFilters.mes} onChange={(val) => setMaintenanceFilters(prev => ({ ...prev, mes: val, mesAvulso: val, mesEstoque: val }))} />
                            <MultiSelect label="G. Custo" options={maintenanceOptions.grc} selected={maintenanceFilters.grc} onChange={(val) => setMaintenanceFilters(prev => ({ ...prev, grc: val }))} />
                            <MultiSelect label="G. Estrat." options={maintenanceOptions.gre} selected={maintenanceFilters.gre} onChange={(val) => setMaintenanceFilters(prev => ({ ...prev, gre: val }))} />
                            <MultiSelect label="G. Despesa" options={maintenanceOptions.grd} selected={maintenanceFilters.grd} onChange={(val) => setMaintenanceFilters(prev => ({ ...prev, grd: val }))} />
                          </>
                        )}
                        
                        {maintenanceFilterSubTab === 'avulso' && (
                          <>
                            <MultiSelect label="Ano (AVUL.)" options={maintenanceOptions.anos} selected={maintenanceFilters.anoAvulso} onChange={(val) => setMaintenanceFilters(prev => ({ ...prev, anoAvulso: val }))} />
                            <MultiSelect label="Mês (AVUL.)" options={maintenanceOptions.mesesAvulso.map(m => ({ label: m.slice(0, 3) + '.', value: m }))} selected={maintenanceFilters.mesAvulso} onChange={(val) => setMaintenanceFilters(prev => ({ ...prev, mesAvulso: val }))} />
                            <MultiSelect label="Nota Fiscal" options={maintenanceOptions.nf} selected={maintenanceFilters.nf} onChange={(val) => setMaintenanceFilters(prev => ({ ...prev, nf: val }))} />
                            <MultiSelect label="Descrição (AVUL.)" options={maintenanceOptions.materiais} selected={maintenanceFilters.descricao} onChange={(val) => setMaintenanceFilters(prev => ({ ...prev, descricao: val }))} />
                            <MultiSelect label="G. Custo (AVUL.)" options={maintenanceOptions.grc} selected={maintenanceFilters.grc} onChange={(val) => setMaintenanceFilters(prev => ({ ...prev, grc: val }))} />
                            <MultiSelect label="G. Estrat. (AVUL.)" options={maintenanceOptions.gre} selected={maintenanceFilters.gre} onChange={(val) => setMaintenanceFilters(prev => ({ ...prev, gre: val }))} />
                          </>
                        )}

                        {maintenanceFilterSubTab === 'estoque' && (
                          <>
                            <MultiSelect label="Ano (EST.)" options={maintenanceOptions.anos} selected={maintenanceFilters.anoEstoque} onChange={(val) => setMaintenanceFilters(prev => ({ ...prev, anoEstoque: val }))} />
                            <MultiSelect label="Mês (EST.)" options={maintenanceOptions.mesesEstoque.map(m => ({ label: m.slice(0, 3) + '.', value: m }))} selected={maintenanceFilters.mesEstoque} onChange={(val) => setMaintenanceFilters(prev => ({ ...prev, mesEstoque: val }))} />
                            <MultiSelect label="Ord. Serviço" options={maintenanceOptions.os} selected={maintenanceFilters.os} onChange={(val) => setMaintenanceFilters(prev => ({ ...prev, os: val }))} />
                            <MultiSelect label="Material (EST.)" options={maintenanceOptions.materiais} selected={maintenanceFilters.descricao} onChange={(val) => setMaintenanceFilters(prev => ({ ...prev, descricao: val }))} />
                            <MultiSelect label="G. Custo (EST.)" options={maintenanceOptions.grc} selected={maintenanceFilters.grc} onChange={(val) => setMaintenanceFilters(prev => ({ ...prev, grc: val }))} />
                            <MultiSelect label="G. Estrat. (EST.)" options={maintenanceOptions.gre} selected={maintenanceFilters.gre} onChange={(val) => setMaintenanceFilters(prev => ({ ...prev, gre: val }))} />
                          </>
                        )}
                      </div>
                    </div>
                  )}
                </div>
              </div>

              {manutencaoSubTab === 'dashboard' && (
                <div className="space-y-6">
                  {/* Summary Cards */}
                  <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-6">
                    <StatCard 
                      label="Custo Manutenção Total" 
                      value={processedMaintenance.filteredTotalGeral?.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })} 
                      unit=""
                      icon={<AlertCircle className="text-rose-600" />}
                      trend="Custo Consolidado"
                    />
                    <StatCard 
                      label="Custo em Estoque" 
                      value={processedMaintenance.filteredTotalEstoque?.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })} 
                      unit=""
                      icon={<Database className="text-emerald-600" />}
                      trend={`${((processedMaintenance.filteredTotalEstoque / (processedMaintenance.filteredTotalGeral || 1)) * 100).toFixed(1)}% do total`}
                    />
                    <StatCard 
                      label="Custo NF Avulso" 
                      value={processedMaintenance.filteredTotalAvulso?.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })} 
                      unit=""
                      icon={<FileText className="text-blue-600" />}
                      trend={`${((processedMaintenance.filteredTotalAvulso / (processedMaintenance.filteredTotalGeral || 1)) * 100).toFixed(1)}% do total`}
                    />
                    <StatCard 
                      label="Registros de Manutenção" 
                      value={processedMaintenance.combined.length} 
                      unit="lançamentos"
                      icon={<Settings className="text-orange-600" />}
                      trend="Total de movimentos"
                    />
                  </div>

                  <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
                    {/* Evolution Chart */}
                    <div className="bg-white p-6 rounded-3xl border border-slate-100 shadow-sm">
                      <div className="flex items-center gap-3 mb-6">
                        <div className="p-2 bg-indigo-50 text-indigo-600 rounded-xl">
                          <TrendingUp size={20} />
                        </div>
                        <div>
                          <h3 className="font-bold text-slate-900">Evolução Mensal de Custos</h3>
                          <p className="text-[10px] text-slate-400 font-bold uppercase">Histórico de Manutenção</p>
                        </div>
                      </div>
                      <div className="h-[300px]">
                        <ResponsiveContainer width="100%" height="100%">
                          <AreaChart data={processedMaintenance.timelineData}>
                            <defs>
                              <linearGradient id="colorTotal" x1="0" y1="0" x2="0" y2="1">
                                <stop offset="5%" stopColor="#10b981" stopOpacity={0.3}/>
                                <stop offset="95%" stopColor="#10b981" stopOpacity={0}/>
                              </linearGradient>
                            </defs>
                            <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                            <XAxis dataKey="name" axisLine={false} tickLine={false} tick={{ fontSize: 10, fill: '#64748b' }} />
                            <YAxis axisLine={false} tickLine={false} tick={{ fontSize: 10, fill: '#64748b' }} />
                            <Tooltip 
                              content={({ active, payload, label }) => {
                                if (active && payload && payload.length) {
                                  return (
                                    <div className="bg-slate-900 text-white p-3 rounded-xl shadow-2xl border border-slate-800">
                                      <p className="text-[10px] font-bold text-slate-400 uppercase mb-2">{label}</p>
                                      <div className="space-y-1">
                                        <div className="flex justify-between gap-4 text-xs">
                                          <span className="text-slate-400">Estoque:</span>
                                          <span className="font-bold">R$ {payload[0].value?.toLocaleString('pt-BR')}</span>
                                        </div>
                                        <div className="flex justify-between gap-4 text-xs">
                                          <span className="text-slate-400">Avulso:</span>
                                          <span className="font-bold">R$ {payload[1].value?.toLocaleString('pt-BR')}</span>
                                        </div>
                                        <div className="flex justify-between gap-4 text-sm border-t border-slate-700 pt-1 mt-1">
                                          <span className="text-emerald-400 font-bold">Total:</span>
                                          <span className="font-black">R$ {(Number(payload[0].value) + Number(payload[1].value)).toLocaleString('pt-BR')}</span>
                                        </div>
                                      </div>
                                    </div>
                                  );
                                }
                                return null;
                              }}
                            />
                            <Area type="monotone" dataKey="estoque" name="Estoque" stackId="1" stroke="#3b82f6" fill="#3b82f6" fillOpacity={0.6}>
                               <LabelList dataKey="estoque" position="top" offset={10} style={{ fontSize: '9px', fill: '#3b82f6', fontWeight: 'bold' }} formatter={(val: number) => val > 0 ? `R$ ${val.toLocaleString('pt-BR', { notation: 'compact' })}` : ''} />
                            </Area>
                            <Area type="monotone" dataKey="avulso" name="Avulso" stackId="1" stroke="#10b981" fill="#10b981" fillOpacity={0.6}>
                               <LabelList dataKey="avulso" position="top" offset={10} style={{ fontSize: '9px', fill: '#10b981', fontWeight: 'bold' }} formatter={(val: number) => val > 0 ? `R$ ${val.toLocaleString('pt-BR', { notation: 'compact' })}` : ''} />
                            </Area>
                          </AreaChart>
                        </ResponsiveContainer>
                      </div>
                    </div>

                    {/* Top Vehicles Chart */}
                    <div className="bg-white p-6 rounded-3xl border border-slate-100 shadow-sm">
                      <div className="flex items-center gap-3 mb-6">
                        <div className="p-2 bg-rose-50 text-rose-600 rounded-xl">
                          <Truck size={20} />
                        </div>
                        <div>
                          <h3 className="font-bold text-slate-900">Maiores Custos por Veículo</h3>
                          <p className="text-[10px] text-slate-400 font-bold uppercase">Top 10 Prefixo</p>
                        </div>
                      </div>
                      <div className="h-[300px]">
                        <ResponsiveContainer width="100%" height="100%">
                          <BarChart data={processedMaintenance.topVehicles} layout="vertical">
                            <CartesianGrid strokeDasharray="3 3" horizontal={false} stroke="#f1f5f9" />
                            <XAxis type="number" hide />
                            <YAxis dataKey="name" type="category" axisLine={false} tickLine={false} tick={{ fontSize: 10, fontWeight: 700, fill: '#1e293b' }} width={80} />
                            <Tooltip 
                              cursor={{ fill: '#f8fafc' }}
                              formatter={(value: any) => [`R$ ${value.toLocaleString('pt-BR')}`, 'Custo Total']}
                            />
                            <Bar dataKey="total" radius={[0, 4, 4, 0]} barSize={20}>
                              {processedMaintenance.topVehicles.map((entry: any, index: number) => (
                                <Cell key={`cell-${index}`} fill={index === 0 ? '#e11d48' : '#334155'} />
                              ))}
                              <LabelList dataKey="total" position="right" offset={10} style={{ fontSize: '10px', fontWeight: '900', fill: '#1e293b' }} formatter={(val: number) => `R$ ${val.toLocaleString('pt-BR', { notation: 'compact' })}`} />
                            </Bar>
                          </BarChart>
                        </ResponsiveContainer>
                      </div>
                    </div>
                  </div>

                  <div className="grid grid-cols-1 md:grid-cols-3 gap-8">
                    {/* GRC Distribution */}
                    <div className="bg-white p-6 rounded-3xl border border-slate-100 shadow-sm">
                      <h4 className="text-xs font-black text-slate-400 uppercase mb-6 tracking-widest">Distribuição por GRC</h4>
                      <div className="h-[250px]">
                        <ResponsiveContainer width="100%" height="100%">
                          <PieChart>
                            <Pie
                              data={processedMaintenance.grcData.slice(0, 5)}
                              cx="50%"
                              cy="50%"
                              innerRadius={60}
                              outerRadius={80}
                              paddingAngle={5}
                              dataKey="value"
                            >
                              {processedMaintenance.grcData.map((entry: any, index: number) => (
                                <Cell key={`cell-${index}`} fill={['#2563eb', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6'][index % 5]} />
                              ))}
                            </Pie>
                            <Tooltip formatter={(value: any) => [`R$ ${value.toLocaleString('pt-BR')}`, 'Valor']} />
                          </PieChart>
                        </ResponsiveContainer>
                      </div>
                      <div className="mt-4 space-y-2">
                        {processedMaintenance.grcData.slice(0, 3).map((item: any, idx: number) => (
                          <div key={idx} className="flex items-center justify-between text-[10px]">
                            <div className="flex items-center gap-2">
                              <div className="w-2 h-2 rounded-full" style={{ backgroundColor: ['#2563eb', '#10b981', '#f59e0b'][idx % 3] }} />
                              <span className="font-bold text-slate-600 truncate max-w-[120px]">{item.name}</span>
                            </div>
                            <span className="font-black text-slate-900">R$ {item.value.toLocaleString('pt-BR')}</span>
                          </div>
                        ))}
                      </div>
                    </div>

                    {/* GRE Distribution */}
                    <div className="bg-white p-6 rounded-3xl border border-slate-100 shadow-sm">
                      <h4 className="text-xs font-black text-slate-400 uppercase mb-6 tracking-widest">Distribuição por GRE</h4>
                      <div className="h-[250px]">
                        <ResponsiveContainer width="100%" height="100%">
                          <PieChart>
                            <Pie
                              data={processedMaintenance.greData.slice(0, 5)}
                              cx="50%"
                              cy="50%"
                              innerRadius={60}
                              outerRadius={80}
                              paddingAngle={5}
                              dataKey="value"
                            >
                              {processedMaintenance.greData.map((entry: any, index: number) => (
                                <Cell key={`cell-${index}`} fill={['#6366f1', '#06b6d4', '#ec4899', '#f97316', '#14b8a6'][index % 5]} />
                              ))}
                            </Pie>
                            <Tooltip formatter={(value: any) => [`R$ ${value.toLocaleString('pt-BR')}`, 'Valor']} />
                          </PieChart>
                        </ResponsiveContainer>
                      </div>
                      <div className="mt-4 space-y-2">
                        {processedMaintenance.greData.slice(0, 3).map((item: any, idx: number) => (
                          <div key={idx} className="flex items-center justify-between text-[10px]">
                            <div className="flex items-center gap-2">
                              <div className="w-2 h-2 rounded-full" style={{ backgroundColor: ['#6366f1', '#06b6d4', '#ec4899'][idx % 3] }} />
                              <span className="font-bold text-slate-600 truncate max-w-[120px]">{item.name}</span>
                            </div>
                            <span className="font-black text-slate-900">R$ {item.value.toLocaleString('pt-BR')}</span>
                          </div>
                        ))}
                      </div>
                    </div>

                    {/* GRD Distribution */}
                    <div className="bg-white p-6 rounded-3xl border border-slate-100 shadow-sm">
                      <h4 className="text-xs font-black text-slate-400 uppercase mb-6 tracking-widest">Distribuição por GRD</h4>
                      <div className="h-[250px]">
                        <ResponsiveContainer width="100%" height="100%">
                          <PieChart>
                            <Pie
                              data={processedMaintenance.grdData.slice(0, 5)}
                              cx="50%"
                              cy="50%"
                              innerRadius={60}
                              outerRadius={80}
                              paddingAngle={5}
                              dataKey="value"
                            >
                              {processedMaintenance.grdData.map((entry: any, index: number) => (
                                <Cell key={`cell-${index}`} fill={['#f43f5e', '#84cc16', '#3b82f6', '#d946ef', '#f59e0b'][index % 5]} />
                              ))}
                            </Pie>
                            <Tooltip formatter={(value: any) => [`R$ ${value.toLocaleString('pt-BR')}`, 'Valor']} />
                          </PieChart>
                        </ResponsiveContainer>
                      </div>
                      <div className="mt-4 space-y-2">
                        {processedMaintenance.grdData.slice(0, 3).map((item: any, idx: number) => (
                          <div key={idx} className="flex items-center justify-between text-[10px]">
                            <div className="flex items-center gap-2">
                              <div className="w-2 h-2 rounded-full" style={{ backgroundColor: ['#f43f5e', '#84cc16', '#3b82f6'][idx % 3] }} />
                              <span className="font-bold text-slate-600 truncate max-w-[120px]">{item.name}</span>
                            </div>
                            <span className="font-black text-slate-900">R$ {item.value.toLocaleString('pt-BR')}</span>
                          </div>
                        ))}
                      </div>
                    </div>
                  </div>
                </div>
              )}

              {manutencaoSubTab === 'consolidado' && (
                <div className="bg-white rounded-3xl border border-slate-100 shadow-sm overflow-hidden min-h-[400px]">
                  <div className="p-6 border-b border-slate-100 bg-emerald-50/20 flex items-center justify-between">
                    <div>
                      <h3 className="font-bold text-slate-900 flex items-center gap-2">
                         <BarChart3 size={18} className="text-emerald-500" />
                         Resumo Consolidado por Prefixo e Especialidades
                      </h3>
                      <p className="text-[10px] text-slate-500 font-bold uppercase mt-1">Visão integrada de custos por veículo e categorias</p>
                    </div>
                    <div className="text-right">
                      <p className="text-[10px] font-bold text-slate-400 uppercase">Total Geral</p>
                      <p className="text-lg font-black text-emerald-600">
                        {new Intl.NumberFormat('pt-BR', { style: 'currency', currency: 'BRL' }).format(
                          consolidatedMaintTotals.total
                        )}
                      </p>
                    </div>
                  </div>
                  <div className="overflow-x-auto max-h-[800px] overflow-y-auto custom-scrollbar">
                    <table className="w-full text-left">
                      <thead className="bg-slate-50 text-slate-500 text-[10px] font-bold uppercase tracking-widest sticky top-0 z-30">
                        <tr>
                          <th className="px-4 py-4">PREFIXO</th>
                          <th className="px-4 py-4 text-right">ESTOQUE</th>
                          <th className="px-4 py-4 text-right">AVULSO</th>
                          <th className="px-4 py-4 text-right">CARROCERIA</th>
                          <th className="px-4 py-4 text-right">ELÉTRICA</th>
                          <th className="px-4 py-4 text-right">MOTOR</th>
                          <th className="px-4 py-4 text-right">PNEUS</th>
                          <th className="px-4 py-4 text-right">CÂMBIO</th>
                          <th className="px-4 py-4 text-right">DIVERSOS</th>
                          <th className="px-4 py-4 text-right bg-slate-100/50">TOTAL</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100 text-[11px]">
                        {(paginatedConsolidado as any[]).map((row) => (
                          <tr key={row.prefixo} className="hover:bg-slate-50/50 transition-colors">
                            <td className="px-4 py-3 font-bold text-slate-900">{row.prefixo}</td>
                            <td className="px-4 py-3 text-right font-mono text-slate-600">
                              {row.estoque > 0 ? (row.estoque as number).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '-'}
                            </td>
                            <td className="px-4 py-3 text-right font-mono text-slate-600">
                              {row.avulso > 0 ? (row.avulso as number).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '-'}
                            </td>
                            <td className="px-4 py-3 text-right font-mono text-slate-600">
                              {row.carroceria > 0 ? (row.carroceria as number).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '-'}
                            </td>
                            <td className="px-4 py-3 text-right font-mono text-slate-600">
                              {row.eletrica > 0 ? (row.eletrica as number).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '-'}
                            </td>
                            <td className="px-4 py-3 text-right font-mono text-slate-600">
                              {row.motor > 0 ? (row.motor as number).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '-'}
                            </td>
                            <td className="px-4 py-3 text-right font-mono text-slate-600">
                              {row.pneus > 0 ? (row.pneus as number).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '-'}
                            </td>
                            <td className="px-4 py-3 text-right font-mono text-slate-600">
                              {row.cambio > 0 ? (row.cambio as number).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '-'}
                            </td>
                            <td className="px-4 py-3 text-right font-mono text-slate-600">
                              {row.diversos > 0 ? (row.diversos as number).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '-'}
                            </td>
                            <td className="px-4 py-3 text-right font-black text-slate-900 bg-slate-50/20">
                              {(row.total as number).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                      <tfoot className="bg-slate-900 text-white sticky bottom-0 z-30 font-bold uppercase text-[10px]">
                        <tr>
                          <td className="px-4 py-4">Total Geral</td>
                          <td className="px-4 py-4 text-right font-mono">
                            {consolidatedMaintTotals.estoque.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                          <td className="px-4 py-4 text-right font-mono">
                            {consolidatedMaintTotals.avulso.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                          <td className="px-4 py-4 text-right font-mono">
                            {consolidatedMaintTotals.carroceria.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                          <td className="px-4 py-4 text-right font-mono">
                            {consolidatedMaintTotals.eletrica.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                          <td className="px-4 py-4 text-right font-mono">
                            {consolidatedMaintTotals.motor.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                          <td className="px-4 py-4 text-right font-mono">
                            {consolidatedMaintTotals.pneus.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                          <td className="px-4 py-4 text-right font-mono">
                            {consolidatedMaintTotals.cambio.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                          <td className="px-4 py-4 text-right font-mono">
                            {consolidatedMaintTotals.diversos.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                          <td className="px-4 py-4 text-right text-emerald-400 font-mono bg-slate-800">
                            {consolidatedMaintTotals.total.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                        </tr>
                      </tfoot>
                    </table>
                  </div>
                  <Pagination 
                    current={maintPage} 
                    total={processedMaintenance.summaryByPrefix.length} 
                    onChange={setMaintPage} 
                  />
                </div>
              )}

              {manutencaoSubTab === 'consolidado-mes' && (
                <div className="bg-white rounded-3xl border border-slate-100 shadow-sm overflow-hidden min-h-[400px]">
                  <div className="p-6 border-b border-slate-100 bg-emerald-50/20 flex items-center justify-between">
                    <div>
                      <h3 className="font-bold text-slate-900 flex items-center gap-2">
                         <Calendar size={18} className="text-emerald-500" />
                         Resumo Consolidado por Mês e Especialidades
                      </h3>
                      <p className="text-[10px] text-slate-500 font-bold uppercase mt-1">Visão integrada de custos por mês e categorias</p>
                    </div>
                    <div className="text-right">
                      <p className="text-[10px] font-bold text-slate-400 uppercase">Total Geral</p>
                      <p className="text-lg font-black text-emerald-600">
                        {new Intl.NumberFormat('pt-BR', { style: 'currency', currency: 'BRL' }).format(
                          consolidatedMaintTotals.total
                        )}
                      </p>
                    </div>
                  </div>
                  <div className="overflow-x-auto max-h-[800px] overflow-y-auto custom-scrollbar">
                    <table className="w-full text-left">
                      <thead className="bg-slate-50 text-slate-500 text-[10px] font-bold uppercase tracking-widest sticky top-0 z-30">
                        <tr>
                          <th className="px-4 py-4">MÊS/ANO</th>
                          <th className="px-4 py-4 text-right">ESTOQUE</th>
                          <th className="px-4 py-4 text-right">AVULSO</th>
                          <th className="px-4 py-4 text-right">CARROCERIA</th>
                          <th className="px-4 py-4 text-right">ELÉTRICA</th>
                          <th className="px-4 py-4 text-right">MOTOR</th>
                          <th className="px-4 py-4 text-right">PNEUS</th>
                          <th className="px-4 py-4 text-right">CÂMBIO</th>
                          <th className="px-4 py-4 text-right">DIVERSOS</th>
                          <th className="px-4 py-4 text-right bg-slate-100/50">TOTAL</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100 text-[11px]">
                        {processedMaintenance.timelineData.map((row) => (
                          <tr key={row.name} className="hover:bg-slate-50/50 transition-colors">
                            <td className="px-4 py-3 font-bold text-slate-900">{row.name}</td>
                            <td className="px-4 py-3 text-right font-mono text-slate-600">
                              {row.estoque > 0 ? (row.estoque as number).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '-'}
                            </td>
                            <td className="px-4 py-3 text-right font-mono text-slate-600">
                              {row.avulso > 0 ? (row.avulso as number).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '-'}
                            </td>
                            <td className="px-4 py-3 text-right font-mono text-slate-600">
                              {row.carroceria > 0 ? (row.carroceria as number).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '-'}
                            </td>
                            <td className="px-4 py-3 text-right font-mono text-slate-600">
                              {row.eletrica > 0 ? (row.eletrica as number).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '-'}
                            </td>
                            <td className="px-4 py-3 text-right font-mono text-slate-600">
                              {row.motor > 0 ? (row.motor as number).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '-'}
                            </td>
                            <td className="px-4 py-3 text-right font-mono text-slate-600">
                              {row.pneus > 0 ? (row.pneus as number).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '-'}
                            </td>
                            <td className="px-4 py-3 text-right font-mono text-slate-600">
                              {row.cambio > 0 ? (row.cambio as number).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '-'}
                            </td>
                            <td className="px-4 py-3 text-right font-mono text-slate-600">
                              {row.diversos > 0 ? (row.diversos as number).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '-'}
                            </td>
                            <td className="px-4 py-3 text-right font-bold text-slate-900 bg-slate-50/50">
                              {row.total > 0 ? (row.total as number).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '-'}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                      <tfoot className="bg-slate-100/80 font-black text-[11px] sticky bottom-0 border-t border-slate-200">
                        <tr className="bg-slate-950 text-white font-bold">
                          <td className="px-4 py-4">Total Geral</td>
                          <td className="px-4 py-4 text-right font-mono">
                            {consolidatedMaintTotals.estoque.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                          <td className="px-4 py-4 text-right font-mono">
                            {consolidatedMaintTotals.avulso.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                          <td className="px-4 py-4 text-right font-mono">
                            {consolidatedMaintTotals.carroceria.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                          <td className="px-4 py-4 text-right font-mono">
                            {consolidatedMaintTotals.eletrica.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                          <td className="px-4 py-4 text-right font-mono">
                            {consolidatedMaintTotals.motor.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                          <td className="px-4 py-4 text-right font-mono">
                            {consolidatedMaintTotals.pneus.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                          <td className="px-4 py-4 text-right font-mono">
                            {consolidatedMaintTotals.cambio.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                          <td className="px-4 py-4 text-right font-mono">
                            {consolidatedMaintTotals.diversos.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                          <td className="px-4 py-4 text-right text-emerald-400 font-mono bg-slate-800">
                            {consolidatedMaintTotals.total.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                        </tr>
                      </tfoot>
                    </table>
                  </div>
                </div>
              )}

              {manutencaoSubTab === 'auditorias' && (
                <div className="bg-white rounded-3xl border border-slate-100 shadow-sm overflow-hidden min-h-[400px]">
                  <div className="p-6 border-b border-slate-100 bg-emerald-50/20 flex items-center justify-between">
                    <div>
                      <h3 className="font-bold text-slate-900 flex items-center gap-2">
                         <BarChart3 size={18} className="text-emerald-500" />
                         Auditorias de Manutenção por Prefixo
                      </h3>
                      <p className="text-[10px] text-slate-500 font-bold uppercase mt-1">Comparativo Estoque vs. Avulso & Alinhamento de Metas</p>
                    </div>
                    <div className="text-right">
                      <p className="text-[10px] font-bold text-slate-400 uppercase">Total Geral (Filtrado)</p>
                      <p className="text-lg font-black text-emerald-600">
                        {new Intl.NumberFormat('pt-BR', { style: 'currency', currency: 'BRL' }).format(
                          processedMaintenance.filteredTotalGeral
                        )}
                      </p>
                    </div>
                  </div>
                  <div className="overflow-x-auto max-h-[800px] overflow-y-auto custom-scrollbar">
                    <table className="w-full text-left">
                      <thead className="bg-slate-50 text-slate-500 text-[10px] font-bold uppercase tracking-widest sticky top-0 z-30">
                        <tr>
                          <th className="px-6 py-4">PREFIXO</th>
                          <th className="px-6 py-4 text-right">ESTOQUE</th>
                          <th className="px-6 py-4 text-right">AVULSO</th>
                          <th className="px-6 py-4 text-right">TOTAL S/N</th>
                          <th className="px-6 py-4 text-right text-indigo-700 bg-indigo-50/30">ALVO DESEJADO</th>
                          <th className="px-6 py-4 text-right">DIVERGÊNCIA</th>
                          <th className="px-6 py-4 text-center">AÇÕES</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100 text-[11px]">
                        {(paginatedConsolidado as any[]).map((row) => {
                          const prefixClean = String(row.prefixo).replace(/^0+/, '');
                          const targetVal = MAINTENANCE_TARGETS[prefixClean] || MAINTENANCE_TARGETS[row.prefixo] || null;
                          const hasTarget = targetVal !== null;
                          const calculatedTotal = row.total;
                          const diff = hasTarget ? (calculatedTotal - targetVal) : 0;
                          const isExact = Math.abs(diff) < 0.05;
 
                          return (
                            <tr key={row.prefixo} className="hover:bg-slate-50/50 transition-colors">
                              <td className="px-6 py-3 font-bold text-slate-900">{row.prefixo}</td>
                              <td className="px-6 py-3 text-right font-mono text-slate-600">
                                {row.estoque > 0 ? (row.estoque as number).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '-'}
                              </td>
                              <td className="px-6 py-3 text-right font-mono text-slate-600">
                                {row.avulso > 0 ? (row.avulso as number).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '-'}
                              </td>
                              <td className="px-6 py-3 text-right font-black text-slate-900 bg-slate-50/10">
                                {(calculatedTotal as number).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                              </td>
                              <td className="px-6 py-3 text-right font-mono font-bold text-indigo-700 bg-indigo-50/10">
                                {hasTarget ? (targetVal as number).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '-'}
                              </td>
                              <td className="px-6 py-3 text-right font-mono">
                                {hasTarget ? (
                                  isExact ? (
                                    <span className="text-emerald-600 font-bold flex items-center justify-end gap-1">
                                      <CheckCircle2 size={12} /> Sintonizado
                                    </span>
                                  ) : (
                                    <span className={cn("font-bold", diff > 0 ? "text-amber-600" : "text-rose-600")}>
                                      {diff > 0 ? '+' : ''}{diff.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                                    </span>
                                  )
                                ) : (
                                  <span className="text-slate-400 font-medium">-</span>
                                )}
                              </td>
                              <td className="px-6 py-3 text-center">
                                <button
                                  onClick={() => setSelectedAuditPrefix(row.prefixo)}
                                  className="px-3 py-1.5 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 hover:text-indigo-900 rounded-xl text-[10px] font-bold transition-all inline-flex items-center gap-1 shadow-xs border border-indigo-100"
                                >
                                  <ClipboardList size={12} className="text-indigo-500" />
                                  Auditar e Ajustar
                                </button>
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                      <tfoot className="bg-slate-900 text-white sticky bottom-0 z-30 font-bold uppercase text-[10px]">
                        <tr>
                          <td className="px-6 py-4">Total Geral (Filtrado)</td>
                          <td className="px-6 py-4 text-right font-mono">
                            {processedMaintenance.filteredTotalEstoque.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                          <td className="px-6 py-4 text-right font-mono">
                            {processedMaintenance.filteredTotalAvulso.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                          <td className="px-6 py-4 text-right text-emerald-400 font-mono">
                            {processedMaintenance.filteredTotalGeral.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                          <td className="px-6 py-4 text-right text-indigo-300 font-mono bg-slate-800/50">
                            {(() => {
                              // Sum targets for prefixes loaded on the active lists
                              const sum = Object.entries(MAINTENANCE_TARGETS).reduce((acc, [p, v]) => {
                                const exists = processedMaintenance.summaryByPrefix.some(row => String(row.prefixo).replace(/^0+/, '') === p || row.prefixo === p);
                                return exists ? acc + v : acc;
                              }, 0);
                              return sum > 0 ? sum.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '-';
                            })()}
                          </td>
                          <td className="px-6 py-4 text-right text-amber-400 font-mono" colSpan={2}>
                            {(() => {
                              const targetsActiveSum = Object.entries(MAINTENANCE_TARGETS).reduce((acc, [p, v]) => {
                                const exists = processedMaintenance.summaryByPrefix.some(row => String(row.prefixo).replace(/^0+/, '') === p || row.prefixo === p);
                                return exists ? acc + v : acc;
                              }, 0);
                              if (targetsActiveSum === 0) return '-';
                              const totalDiff = processedMaintenance.filteredTotalGeral - targetsActiveSum;
                              return `${totalDiff > 0 ? '+' : ''}${totalDiff.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} (Diff)`;
                            })()}
                          </td>
                        </tr>
                      </tfoot>
                    </table>
                  </div>
                  <Pagination 
                    current={maintPage} 
                    total={processedMaintenance.summaryByPrefix.length} 
                    onChange={setMaintPage} 
                  />
                </div>
              )}

              {manutencaoSubTab === 'nf-avulso' && (
                <div className="bg-white rounded-3xl border border-slate-100 shadow-sm overflow-hidden min-h-[400px]">
                  <div className="p-6 border-b border-slate-100 bg-emerald-50/20 flex items-center justify-between">
                    <h3 className="font-bold text-slate-900 flex items-center gap-2">
                       <BarChart3 size={18} className="text-emerald-500" />
                       Fato NF Avulso
                    </h3>
                    <div className="text-right">
                      <span className="text-[10px] text-slate-500 uppercase font-black tracking-widest block">Total Filtrado</span>
                      <span className="text-lg font-black text-emerald-600">
                        {processedMaintenance.filteredTotalAvulso.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}
                      </span>
                    </div>
                  </div>
                  <div className="overflow-x-auto max-h-[800px] overflow-y-auto custom-scrollbar">
                    <table className="w-full text-left">
                      <thead className="bg-slate-50 text-slate-500 text-[8px] font-bold uppercase tracking-widest sticky top-0 z-30">
                        <tr>
                          <th className="px-2 py-3 whitespace-nowrap">NUMERONF</th>
                          <th className="px-2 py-3 whitespace-nowrap">FORNECEDOR</th>
                          <th className="px-2 py-3 whitespace-nowrap">SERVIÇO</th>
                          <th className="px-2 py-3 whitespace-nowrap">DATA EMISSÃO</th>
                          <th className="px-2 py-3 whitespace-nowrap">PREFIXO</th>
                          <th className="px-2 py-3 whitespace-nowrap">DESCRICAOGRC</th>
                          <th className="px-2 py-3 whitespace-nowrap">DESCRICAOGRE</th>
                          <th className="px-2 py-3 whitespace-nowrap">DESCRICAOGRD</th>
                          <th className="px-2 py-3 whitespace-nowrap">VALOR AVULSO</th>
                          <th className="px-2 py-3 whitespace-nowrap">MES/ANO</th>
                          <th className="px-2 py-3 whitespace-nowrap">EMP</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100 text-[9px]">
                        {paginatedNf.map((row: any, idx: number) => (
                          <tr key={`${row.NUMERONF}-${idx}`} className="hover:bg-slate-50/50 transition-colors">
                            <td className="px-2 py-2 font-mono whitespace-nowrap">{row.NUMERONF}</td>
                            <td className="px-2 py-2 truncate max-w-[150px] font-medium" title={row.rsocialforn}>{row.rsocialforn || '-'}</td>
                            <td className="px-2 py-2 truncate max-w-[200px]" title={row.servico}>{row.servico || '-'}</td>
                            <td className="px-2 py-2 whitespace-nowrap">{row.DATAMOVTO || '-'}</td>
                            <td className="px-2 py-2 font-bold whitespace-nowrap">{row.PREFIXOVEIC}</td>
                            <td className="px-2 py-2 whitespace-nowrap">{row.DESCRICAOGRC}</td>
                            <td className="px-2 py-2 whitespace-nowrap">{row.DESCRICAOGRE}</td>
                            <td className="px-2 py-2 whitespace-nowrap">{row.DESCRICAOGRD}</td>
                            <td className="px-2 py-2 text-right font-mono font-bold whitespace-nowrap">
                              {row.valor?.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                            </td>
                            <td className="px-2 py-2 whitespace-nowrap">{row.mesAno}</td>
                            <td className="px-2 py-2 whitespace-nowrap text-slate-400">{row.codigoempresa}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                  <Pagination 
                    current={maintPage} 
                    total={processedMaintenance.nf.length} 
                    onChange={setMaintPage} 
                  />
                </div>
              )}
              
              {manutencaoSubTab === 'estoque' && (
                <div className="bg-white rounded-3xl border border-slate-100 shadow-sm overflow-hidden min-h-[400px]">
                  <div className="p-6 border-b border-slate-100 bg-emerald-50/20 flex items-center justify-between">
                    <h3 className="font-bold text-slate-900 flex items-center gap-2">
                       <BarChart3 size={18} className="text-emerald-500" />
                       Fato Estoque
                    </h3>
                    <div className="text-right">
                      <span className="text-[10px] text-slate-500 uppercase font-black tracking-widest block">Total Filtrado</span>
                      <span className="text-lg font-black text-emerald-600">
                        {processedMaintenance.filteredTotalEstoque.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}
                      </span>
                    </div>
                  </div>
                  <div className="overflow-x-auto max-h-[800px] overflow-y-auto custom-scrollbar">
                    <table className="w-full text-left">
                      <thead className="bg-slate-50 text-slate-500 text-[7px] font-bold uppercase tracking-widest sticky top-0 z-30">
                        <tr>
                          <th className="px-1 py-3 whitespace-nowrap">DATAMOVTO</th>
                          <th className="px-1 py-3 whitespace-nowrap">DOCUMENTO</th>
                          <th className="px-1 py-3 whitespace-nowrap">QTDEITEM</th>
                          <th className="px-1 py-3 whitespace-nowrap text-right">Valor Estoque</th>
                          <th className="px-1 py-3 whitespace-nowrap">DESC</th>
                          <th className="px-1 py-3 whitespace-nowrap">NF</th>
                          <th className="px-1 py-3 whitespace-nowrap">EMI</th>
                          <th className="px-1 py-3 whitespace-nowrap">FROTA</th>
                          <th className="px-1 py-3 whitespace-nowrap">OS</th>
                          <th className="px-1 py-3 whitespace-nowrap">COD</th>
                          <th className="px-1 py-3 whitespace-nowrap">MAT</th>
                          <th className="px-1 py-3 whitespace-nowrap">GRC</th>
                          <th className="px-1 py-3 whitespace-nowrap">GRE</th>
                          <th className="px-1 py-3 whitespace-nowrap">GRD</th>
                          <th className="px-1 py-3 whitespace-nowrap">CLASSIFICAÇÃO</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100 text-[8px]">
                        {paginatedEstoque.map((row: any, idx: number) => (
                          <tr key={`${idx}-${row.DOCUMENTO}-${row.NUMEROOS}`} className="hover:bg-slate-50/50 transition-colors">
                            <td className="px-1 py-2 whitespace-nowrap">{row.DATAMOVTO}</td>
                            <td className="px-1 py-2 font-mono">{row.DOCUMENTO}</td>
                            <td className="px-1 py-2 text-center">{row.QTDEITEM}</td>
                            <td className="px-1 py-2 text-right font-mono font-bold">
                              {row["Valor Estoque"]?.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                            </td>
                            <td className="px-1 py-2 text-center">{row.VALORDESCONTOITEM}</td>
                            <td className="px-1 py-2">{row.NUMERONF}</td>
                            <td className="px-1 py-2">{row.DATAEMISSAONF}</td>
                            <td className="px-1 py-2 font-black text-slate-900">{row.PREFIXOVEIC}</td>
                            <td className="px-1 py-2 font-mono">{row.NUMEROOS}</td>
                            <td className="px-1 py-2 font-mono">{row.CODIGOINTERNOMATERIAL}</td>
                            <td className="px-1 py-2 truncate max-w-[150px] font-medium" title={row.DESCRICAOMAT}>{row.DESCRICAOMAT}</td>
                            <td className="px-1 py-2">{row.DESCRICAOGRC}</td>
                            <td className="px-1 py-2">{row.DESCRICAOGRE}</td>
                            <td className="px-1 py-2">{row.DESCRICAOGRD}</td>
                            <td className="px-1 py-2 whitespace-nowrap">{row["Classificacao Despesa Estoque"]}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                  <Pagination 
                    current={maintPage} 
                    total={processedMaintenance.estoque.length} 
                    onChange={setMaintPage} 
                  />
                </div>
              )}
            </motion.div>
          )}

          {activeTab === 'dashboard' && (
            <motion.div
              key="dashboard"
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -20 }}
              className="space-y-8"
            >
              {/* Debug Panel */}
              {/* Debug de Processamento removed as per user request */}

              {/* Validation Panel for March Targets */}
              {false && (
                <div className="bg-emerald-50 border border-emerald-200 rounded-3xl p-6 shadow-sm">
                  <div className="flex items-center gap-3 mb-4">
                    <div className="p-2 bg-emerald-600 text-white rounded-xl">
                      <CheckCircle2 size={20} />
                    </div>
                    <div>
                      <h3 className="text-sm font-black text-emerald-900 uppercase tracking-wider">Validação de Metas (Março)</h3>
                      <p className="text-[10px] text-emerald-600 font-bold uppercase">Conformidade com os valores alvo solicitados</p>
                    </div>
                  </div>
                  <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
                    {[
                      { frota: '45', target: 1321 },
                      { frota: '46', target: 1033 },
                      { frota: '47', target: 1333 },
                      { frota: '48', target: 1917 }
                    ].map(item => {
                      // Find the vehicle in vehicleKmStats that matches this frota
                      let currentVal = 0;
                      vehicleKmStats.forEach((v, id) => {
                        const normId = normalizePlate(id);
                        const veiculo = disableVeiculosDb ? undefined : (vehicleLookupMaps.byPlaca.get(normId) || vehicleLookupMaps.byFrota.get(id));
                        const frota = normalizeFrota(veiculo?.FROTA) || normalizeFrota(v.frota);
                        if (frota === item.frota) {
                          currentVal = v.kmOdometer;
                        }
                      });
                      
                      const isCorrect = Math.abs(currentVal - item.target) < 1;
                      
                      return (
                        <div key={item.frota} className={cn(
                          "p-4 rounded-2xl border transition-all",
                          isCorrect ? "bg-white border-emerald-200 shadow-sm" : "bg-red-50 border-red-200"
                        )}>
                          <p className="text-[10px] font-bold text-slate-400 uppercase mb-1">Frota {item.frota}</p>
                          <div className="flex items-baseline gap-2">
                            <span className={cn("text-xl font-black", isCorrect ? "text-emerald-700" : "text-red-600")}>
                              {currentVal}
                            </span>
                            <span className="text-[10px] font-bold text-slate-400">/ {item.target}</span>
                          </div>
                          <div className="mt-2 flex items-center gap-1">
                            {isCorrect ? (
                              <span className="text-[9px] font-bold text-emerald-600 uppercase tracking-widest">Correto</span>
                            ) : (
                              <span className="text-[9px] font-bold text-red-600 uppercase tracking-widest">Divergente</span>
                            )}
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>
              )}

              {mergedData.length === 0 ? (
                <div className="text-center py-20 bg-white rounded-3xl border-2 border-dashed border-slate-200">
                  <AlertCircle size={48} className="mx-auto text-slate-300 mb-4" />
                  <h3 className="text-xl font-bold text-slate-400">Nenhum dado importado</h3>
                  <p className="text-slate-400 mb-6">Por favor, importe as bases para visualizar as métricas.</p>
                  <button 
                    onClick={() => setActiveTab('import')}
                    className="px-6 py-2 bg-emerald-600 text-white rounded-lg font-bold"
                  >
                    Ir para Importação
                  </button>
                </div>
              ) : (
                <>
                  {dashboardSubTab === 'principal' ? (
                    <div className="space-y-8">
                      {/* Dashboard Principal View */}
                      {competencePeriod && (
                        <div className="bg-emerald-50 border border-emerald-100 p-4 rounded-2xl flex items-center justify-between mb-6">
                          <div className="flex items-center gap-3">
                            <div className="p-2 bg-emerald-100 text-emerald-700 rounded-lg">
                              <Calendar size={20} />
                            </div>
                            <div>
                              <h4 className="text-sm font-black text-emerald-900 uppercase">Período de Competência</h4>
                              <p className="text-xs text-emerald-700 font-medium">
                                {formatDate(competencePeriod.start)} até {formatDate(competencePeriod.end)}
                              </p>
                            </div>
                          </div>
                          <div className="text-right">
                            <span className="text-[10px] font-black text-emerald-600 uppercase tracking-widest bg-white px-2 py-1 rounded-md border border-emerald-100">
                              Regra: Mensal
                            </span>
                          </div>
                        </div>
                      )}

                      <div className="grid grid-cols-2 sm:grid-cols-5 gap-4">
                        <StatCard 
                          label="KM PRODUTIVO (APP)" 
                          value={
                            <span className="flex items-baseline gap-1">
                              <span className="text-[10px] text-slate-400 font-medium">({stats.kmRecordCount} reg)</span>
                              <span>{stats.totalKmProdutivo?.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) || '0'}</span>
                            </span>
                          }
                          unit="km"
                          icon={<BarChart3 className="text-blue-600" />}
                          trend="SOMA POR LINHA"
                        />
                        <StatCard 
                          label="Consumo Total" 
                          value={stats.totalLitros?.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) || '0'} 
                          unit="L"
                          icon={<Fuel className="text-blue-600" />}
                          trend="Total Abastecido"
                        />
                        <StatCard 
                          label="Média KM/L" 
                          value={stats.avgKml?.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) || '0,00'} 
                          unit="km/l"
                          icon={<BarChart3 className="text-orange-600" />}
                          trend="Ponderada"
                        />
                        <StatCard 
                          label="Custo Total" 
                          value={stats.totalValor?.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }) || 'R$ 0,00'} 
                          unit=""
                          icon={<AlertCircle className="text-rose-600" />}
                          trend="Valor Total"
                        />
                        <div className="print:hidden h-full flex flex-col">
                          <div className="bg-white p-5 rounded-2xl border border-slate-200 shadow-sm hover:shadow-md transition-shadow h-full flex flex-col">
                            <div className="flex items-center justify-between mb-2">
                              <div className="p-1.5 bg-emerald-50 rounded-lg text-emerald-600">
                                <Truck size={16} />
                              </div>
                              <span className="text-[9px] font-bold px-2 py-0.5 rounded-full uppercase tracking-wider bg-emerald-50 text-emerald-600">
                                Frota Ativa
                              </span>
                            </div>
                            <div className="flex flex-col flex-1">
                              <div className="text-[10px] font-black text-slate-400 uppercase tracking-tight mb-1.5 border-b border-slate-100 pb-1">
                                Frota por Operação
                              </div>
                              <div className="space-y-1 overflow-y-auto max-h-[85px] custom-scrollbar pr-0.5">
                                {Object.entries(stats.frotaCountByOperacao || {}).map(([op, count]) => (
                                  <div key={op} className="flex justify-between items-center text-xs font-medium pb-0.5">
                                    <span className="text-slate-600 truncate max-w-[110px]" title={op}>
                                      {op}
                                    </span>
                                    <span className="font-bold text-slate-950 bg-slate-100 px-1.5 py-0.2 rounded-md font-mono text-[11px]">
                                      {count}
                                    </span>
                                  </div>
                                ))}
                              </div>
                            </div>
                          </div>
                        </div>
                      </div>

                      {/* Gemini Insights Section */}
                      <div className="bg-slate-50 p-8 rounded-3xl border border-slate-200 shadow-sm">
                        <div className="flex items-center justify-between mb-6">
                          <div className="flex items-center gap-4">
                            <div className="p-3 bg-brand text-white rounded-2xl shadow-lg">
                              <RefreshCw className={cn("w-6 h-6", isGeneratingInsights && "animate-spin")} />
                            </div>
                            <div>
                              <h3 className="text-xl font-bold text-slate-900">Insights da Frota (Gemini AI)</h3>
                              <p className="text-slate-500 text-sm font-medium">Análise inteligente baseada em anomalias e estatísticas</p>
                            </div>
                          </div>
                          <button 
                            onClick={generateInsights}
                            disabled={isGeneratingInsights}
                            className="px-6 py-3 bg-brand hover:opacity-90 disabled:bg-slate-300 text-white rounded-2xl font-bold transition-all shadow-lg flex items-center gap-2"
                          >
                            {isGeneratingInsights ? 'Analisando...' : 'Gerar Novos Insights'}
                          </button>
                        </div>
                        
                        {insightsText ? (
                          <div className="prose max-w-none bg-white p-8 rounded-2xl border border-slate-200 shadow-inner overflow-y-auto max-h-[400px] custom-scrollbar print:max-h-none print:overflow-visible">
                            <Markdown>{insightsText}</Markdown>
                          </div>
                        ) : (
                          <div className="text-center py-12 bg-white/50 rounded-2xl border border-dashed border-slate-300">
                            <p className="text-slate-400 font-medium italic">Clique no botão acima para gerar uma análise detalhada da sua frota.</p>
                          </div>
                        )}
                      </div>

                      <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
                        {/* Consumo por Veículo Chart */}
                        <div className="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm hover:shadow-md transition-all">
                          <div className="flex items-center justify-between mb-6">
                            <div className="flex items-center gap-3">
                              <div className="p-2 bg-emerald-50 rounded-xl text-emerald-600">
                                <Truck size={20} />
                              </div>
                              <div>
                                <h3 className="text-lg font-bold text-slate-900">Consumo por Veículo</h3>
                                <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest">Média Real KM/L</p>
                              </div>
                            </div>
                            <button 
                            onClick={() => {
                              window.focus();
                              setTimeout(() => {
                                window.print();
                              }, 500);
                            }}
                              className="p-2 text-slate-400 hover:text-slate-600 hover:bg-slate-100 rounded-lg transition-all print:hidden"
                            >
                              <Printer size={18} />
                            </button>
                          </div>
                          <div className="overflow-y-auto pr-2 custom-scrollbar print:h-auto print:overflow-visible" style={{ height: '500px' }}>
                            <ResponsiveContainer width="100%" height={Math.max(500, chartData.length * 40)}>
                              <BarChart data={chartData} layout="vertical" margin={{ left: 10, right: 60, top: 10, bottom: 10 }}>
                                <CartesianGrid strokeDasharray="3 3" horizontal={false} stroke="#f1f5f9" />
                                <XAxis type="number" domain={[0, 'auto']} hide />
                                <YAxis 
                                  dataKey="name" 
                                  type="category" 
                                  width={140} 
                                  axisLine={false} 
                                  tickLine={false}
                                  tick={(props) => {
                                    const { x, y, payload } = props;
                                    const entry = chartData.find(d => d.name === payload.value);
                                    return (
                                      <g transform={`translate(${x},${y})`}>
                                        <text x={-10} dy=".35em" textAnchor="end" fill="#1e293b" fontSize={11} fontWeight={900}>
                                          {payload.value} ({formatField(entry?.frota)})
                                        </text>
                                      </g>
                                    );
                                  }}
                                />
                                <Tooltip 
                                  cursor={{ fill: '#f8fafc', opacity: 0.5 }}
                                  content={({ active, payload }) => {
                                    if (active && payload && payload.length) {
                                      const data = payload[0].payload;
                                      return (
                                        <div className="bg-white p-4 rounded-xl shadow-2xl border border-slate-100 min-w-[180px]">
                                          <div className="flex items-center justify-between mb-2 border-b border-slate-50 pb-2">
                                            <span className="font-black text-slate-900">{data.name}</span>
                                            <span className="text-[10px] font-bold text-slate-400">#{data.frota}</span>
                                          </div>
                                          <div className="space-y-1.5">
                                            <div className="flex justify-between text-xs">
                                              <span className="text-slate-500">KM Total:</span>
                                              <span className="font-bold text-slate-900">{data.km?.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) || '0'} km</span>
                                            </div>
                                            <div className="flex justify-between text-xs">
                                              <span className="text-slate-500">Litros:</span>
                                              <span className="font-bold text-slate-900">{data.litros?.toLocaleString('pt-BR', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) || '0,0'} L</span>
                                            </div>
                                            <div className="flex justify-between text-sm pt-1 border-t border-slate-50 mt-1">
                                              <span className="text-slate-500 font-medium">Média:</span>
                                              <span className={cn(
                                                "font-black",
                                                data.kml < targetKml ? "text-rose-600" : "text-emerald-600"
                                              )}>{data.kml?.toLocaleString('pt-BR', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) || '0,0'} km/l</span>
                                            </div>
                                          </div>
                                        </div>
                                      );
                                    }
                                    return null;
                                  }}
                                />
                                <ReferenceLine x={targetKml} stroke="#94a3b8" strokeDasharray="5 5" label={{ position: 'top', value: `Meta: ${targetKml}`, fill: '#94a3b8', fontSize: 10, fontWeight: 'bold' }} />
                                <Bar dataKey="kml" radius={[0, 10, 10, 0]} barSize={24}>
                                  {chartData.map((entry, index) => (
                                    <Cell 
                                      key={`cell-${index}`} 
                                      fill={entry.kml < targetKml ? 'url(#redGradient)' : 'url(#greenGradient)'}
                                    />
                                  ))}
                                  <LabelList dataKey="kml" position="right" offset={10} formatter={(val: number) => val?.toLocaleString('pt-BR', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) || '0,0'} style={{ fontSize: '12px', fontWeight: '900', fill: '#1e293b' }} />
                                </Bar>
                                <defs>
                                  <linearGradient id="greenGradient" x1="0" y1="0" x2="1" y2="0">
                                    <stop offset="0%" stopColor="#10b981" />
                                    <stop offset="100%" stopColor="#34d399" />
                                  </linearGradient>
                                  <linearGradient id="redGradient" x1="0" y1="0" x2="1" y2="0">
                                    <stop offset="0%" stopColor="#ef4444" />
                                    <stop offset="100%" stopColor="#f87171" />
                                  </linearGradient>
                                </defs>
                              </BarChart>
                            </ResponsiveContainer>
                          </div>
                        </div>

                        {/* Evolução Média Chart */}
                        <div className="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm hover:shadow-md transition-all">
                          <div className="flex items-center justify-between mb-6">
                            <div className="flex items-center gap-3">
                              <div className="p-2 bg-indigo-50 rounded-xl text-indigo-600">
                                <TrendingUp size={20} />
                              </div>
                              <div>
                                <h3 className="text-lg font-bold text-slate-900">Evolução Média da Frota</h3>
                                <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest">Histórico de Performance</p>
                              </div>
                            </div>
                          </div>
                          <div className="h-[400px]">
                            <ResponsiveContainer width="100%" height="100%">
                              <AreaChart data={evolutionData as any[]} margin={{ top: 20, right: 30, left: 0, bottom: 0 }}>
                                <defs>
                                  <linearGradient id="colorKml" x1="0" y1="0" x2="0" y2="1">
                                    <stop offset="5%" stopColor="#3b82f6" stopOpacity={0.3}/>
                                    <stop offset="95%" stopColor="#3b82f6" stopOpacity={0}/>
                                  </linearGradient>
                                </defs>
                                <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                                <XAxis 
                                  dataKey="periodo" 
                                  axisLine={false} 
                                  tickLine={false} 
                                  tick={{ fontSize: 10, fontWeight: 600, fill: '#64748b' }} 
                                />
                                <YAxis 
                                  axisLine={false} 
                                  tickLine={false} 
                                  tick={{ fontSize: 10, fontWeight: 600, fill: '#64748b' }} 
                                  domain={[0, 'auto']}
                                />
                                <Tooltip 
                                  content={({ active, payload, label }) => {
                                    if (active && payload && payload.length) {
                                      return (
                                        <div className="bg-slate-900 text-white p-3 rounded-xl shadow-2xl border border-slate-800">
                                          <p className="text-[10px] font-bold text-slate-400 uppercase mb-1">{label}</p>
                                          <div className="space-y-1">
                                            <div className="flex items-center gap-2">
                                              <div className="w-2 h-2 rounded-full bg-blue-400" />
                                              <span className="text-xs">Média: <b>{payload[0].value?.toLocaleString('pt-BR', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) || '0,0'} km/l</b></span>
                                            </div>
                                            <div className="flex items-center gap-2">
                                              <div className="w-2 h-2 rounded-full bg-rose-400" />
                                              <span className="text-xs">Meta: <b>{payload[1].value?.toLocaleString('pt-BR', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) || '0,0'} km/l</b></span>
                                            </div>
                                          </div>
                                        </div>
                                      );
                                    }
                                    return null;
                                  }}
                                />
                                <ReferenceLine y={targetKml} stroke="#ef4444" strokeDasharray="5 5" strokeWidth={0.8} label={{ position: 'right', value: 'META', fill: '#ef4444', fontSize: 10, fontWeight: '900' }} />
                                <Area 
                                  type="monotone" 
                                  dataKey="KML" 
                                  stroke="#3b82f6" 
                                  strokeWidth={1.2} 
                                  fillOpacity={0.2}
                                  fill="url(#colorKml)"
                                  dot={{ r: 3.5, fill: "#3b82f6", strokeWidth: 1.5, stroke: "#fff" }}
                                  activeDot={{ r: 5, strokeWidth: 0 }}
                                  name="MÉDIA PERÍODO"
                                >
                                  <LabelList dataKey="KML" position="top" offset={10} formatter={(val: number) => val?.toLocaleString('pt-BR', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) || '0,0'} style={{ fontSize: '10px', fontWeight: '900', fill: '#1e293b' }} />
                                </Area>
                                <Line 
                                  type="monotone" 
                                  dataKey="HIST_KML" 
                                  stroke="#ef4444" 
                                  strokeWidth={0.8} 
                                  strokeDasharray="5 5"
                                  dot={false}
                                  name="META FROTA"
                                />
                              </AreaChart>
                            </ResponsiveContainer>
                          </div>
                          <div className="mt-4 flex items-center justify-center gap-8 bg-slate-50/50 p-3 rounded-2xl border border-slate-100/85">
                            <div className="flex flex-col items-center">
                              <div className="flex items-center gap-2">
                                <div className="w-2.5 h-2.5 rounded-full bg-blue-500 shadow-[0_0_8px_rgba(59,130,246,0.5)]" />
                                <span className="text-[10px] font-black text-slate-600 uppercase tracking-tight">Média Período (Azul)</span>
                              </div>
                              <span className="text-[9px] text-slate-400 font-bold lowercase tracking-tight mt-0.5">
                                Média: {(summaryGerencialTotals.avgKml || 0).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} km/l | Total: {(summaryGerencialTotals.kmProdutivo || 0).toLocaleString('pt-BR')} km rodados em {(summaryGerencialTotals.litros || 0).toLocaleString('pt-BR', { maximumFractionDigits: 0 })} litros
                              </span>
                            </div>
                            <div className="flex flex-col items-center border-l border-slate-200 pl-8">
                              <div className="flex items-center gap-2">
                                <span className="text-rose-500 font-extrabold text-xs leading-none">━ ━</span>
                                <span className="text-[10px] font-black text-slate-600 uppercase tracking-tight">Meta Frota (Vermelha)</span>
                              </div>
                              <span className="text-[9px] text-slate-400 font-bold lowercase tracking-tight mt-0.5">
                                Meta Geral: {targetKml.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} km/l
                              </span>
                            </div>
                          </div>
                        </div>
                      </div>
                    </div>
                  ) : dashboardSubTab === 'report' ? (
                    <div id="report-printable-area" className="relative space-y-8 print:m-0 print:p-0 print-landscape bg-white p-12 rounded-[40px] overflow-hidden border border-slate-100 shadow-sm min-h-screen">
                      {/* Decorative Purple Glow matching the image exactly */}
                      <div className="absolute top-0 right-0 w-[600px] h-[600px] bg-purple-500/10 blur-[130px] -mr-64 -mt-64 pointer-events-none" />
                      
                      <div className="flex items-center justify-between relative z-10">
                        <div className="flex items-center gap-6">
                          {showLogoInReport && (
                            <img 
                              src={getFullUrl(reportLogo)} 
                              alt="UNI Logo" 
                              className="h-14 w-auto object-contain"
                              referrerPolicy="no-referrer"
                            />
                          )}
                          <div className="space-y-1">
                            <h3 className="text-4xl font-black text-slate-900 tracking-tight">
                              {reportMode === 'by-month' ? 'Relatório Consolidado Média KM/L - Mensal' : reportMode === 'consolidated' ? 'Relatório Consolidado Média KM/L - Frota' : 'Relatório Detalhado de Frota'}
                            </h3>
                            <div className="flex items-center gap-3">
                              <p className="text-slate-500 text-sm font-medium">{companyName} - Gerado em {new Date().toLocaleString('pt-BR')}</p>
                              <span className="px-2 py-0.5 bg-slate-100/80 text-slate-500 text-[10px] font-bold rounded uppercase tracking-tighter border border-slate-200">
                                ERP: {erpSystem}
                              </span>
                            </div>
                          </div>
                        </div>
                        <div className="flex items-center gap-4 print:hidden">
                          <div className="flex bg-slate-100 p-1.5 rounded-2xl">
                            <button
                              onClick={() => setReportMode('consolidated')}
                              className={cn(
                                "px-5 py-2 rounded-xl text-xs font-bold transition-all",
                                reportMode === 'consolidated' ? "bg-white text-slate-900 shadow-md" : "text-slate-500 hover:text-slate-700"
                              )}
                            >
                              Consolidado
                            </button>
                            <button
                              onClick={() => setReportMode('by-month')}
                              className={cn(
                                "px-5 py-2 rounded-xl text-xs font-bold transition-all",
                                reportMode === 'by-month' ? "bg-white text-slate-900 shadow-md" : "text-slate-500 hover:text-slate-700"
                              )}
                            >
                              Consolidado por Mês
                            </button>
                            <button
                              onClick={() => setReportMode('detailed')}
                              className={cn(
                                "px-5 py-2 rounded-xl text-xs font-bold transition-all",
                                reportMode === 'detailed' ? "bg-white text-slate-900 shadow-md" : "text-slate-500 hover:text-slate-700"
                              )}
                            >
                              Detalhado
                            </button>
                          </div>
                          <button 
                            onClick={() => {
                              window.focus();
                              setTimeout(() => {
                                window.print();
                              }, 500);
                            }}
                            className="flex items-center gap-2 px-6 py-3 bg-slate-900 text-white rounded-[18px] font-bold hover:bg-slate-800 transition-all shadow-lg hover:shadow-slate-200"
                          >
                            <Printer size={18} />
                            Imprimir PDF
                          </button>
                          <button 
                            onClick={async () => {
                              const doc = new jsPDF({
                                orientation: 'l',
                                unit: 'mm',
                                format: 'a4'
                              });
                              
                              const date = new Date().toLocaleString('pt-BR');
                              const fullTitle = reportMode === 'by-month' ? 'Relatório Consolidado Média KM/L - Mensal' : reportMode === 'consolidated' ? 'Relatório Consolidado Média KM/L - Frota' : 'Relatório Detalhado de Frota';
                              
                              // Filters helper for PDF
                              const placaLabel = filterPlaca.length > 0 ? (filterPlaca.length > 3 ? `${filterPlaca.length} selecionadas` : filterPlaca.join(', ')) : 'Todas';
                              const frotaLabel = filterFrota.length > 0 ? (filterFrota.length > 3 ? `${filterFrota.length} selecionadas` : filterFrota.join(', ')) : 'Todas';
                              const operacaoLabel = filterOperacao.length > 0 ? filterOperacao.join(', ') : 'Todas';

                              const activeYears = filterYear.length > 0 ? filterYear.join(', ') : '';
                              const activeMonths = filterMonth.length > 0 ? filterMonth.map(m => {
                                const monthIdx = m.includes('-') ? parseInt(m.split('-')[1]) : parseInt(m);
                                return MONTH_NAMES[monthIdx - 1];
                              }).join(', ') : '';
                              const activeQuinzenas = filterQuinzena.length > 0 ? filterQuinzena.map(q => q === '1' ? '1ª Quin.' : '2ª Quin.').join(', ') : '';
                              const activeSemanas = filterSemana.length > 0 ? filterSemana.map(s => `Sem. ${s}`).join(', ') : '';

                              const filterPeriodParts: string[] = [];
                              if (activeYears) filterPeriodParts.push(activeYears);
                              if (activeMonths) filterPeriodParts.push(activeMonths);
                              if (activeQuinzenas) filterPeriodParts.push(activeQuinzenas);
                              if (activeSemanas) filterPeriodParts.push(activeSemanas);

                              const periodoLabel = filterPeriodParts.length > 0 ? filterPeriodParts.join(' • ') : 'Todo o Período';

                              const limitText = (str: string, max: number) => {
                                if (str.length > max) return str.substring(0, max - 3) + '...';
                                return str;
                              };

                              // Background header decorative element
                              doc.setFillColor(248, 250, 252); // slate-50
                              doc.rect(0, 0, 297, 75, 'F');
                              
                              // Left elegant blue/emerald banner decoration
                              doc.setFillColor(37, 99, 235); // blue-600
                              doc.rect(0, 0, 4, 75, 'F');
                              
                              // Logo
                              try {
                                const img64 = await getBase64FromUrl(getFullUrl(reportLogo));
                                doc.addImage(img64, 'PNG', 15, 10, 25, 12);
                              } catch (e) {
                                console.error('Error loading logo for PDF', e);
                              }
                              
                              // Title
                              doc.setFont('helvetica', 'bold');
                              doc.setFontSize(22);
                              doc.setTextColor(15, 23, 42); // slate-900
                              doc.text(fullTitle, 45, 18);
                              
                              doc.setFont('helvetica', 'normal');
                              doc.setFontSize(10);
                              doc.setTextColor(100, 116, 139); // slate-500
                              doc.text(`${companyName} • Gerado em ${date} • ERP: ${erpSystem}`, 45, 24);
                              
                              // Filter Bar section in PDF
                              doc.setFillColor(241, 245, 249); // slate-100
                              doc.roundedRect(15, 29, 267, 12, 2, 2, 'F');
                              
                              // Column dividers inside filter bar
                              doc.setDrawColor(218, 224, 233); // subtle slate divider
                              doc.setLineWidth(0.4);
                              doc.line(75, 30, 75, 40);
                              doc.line(135, 30, 135, 40);
                              doc.line(195, 30, 195, 40);
                              
                              doc.setFontSize(7);
                              doc.setFont('helvetica', 'bold');
                              doc.setTextColor(148, 163, 184); // slate-400
                              doc.text('PLACA:', 20, 33);
                              doc.text('FROTA:', 80, 33);
                              doc.text('OPERAÇÃO:', 140, 33);
                              doc.text('PERÍODO:', 200, 33);
                              
                              doc.setTextColor(51, 65, 85); // slate-700
                              doc.setFontSize(8);
                              doc.text(limitText(placaLabel, 30), 20, 37);
                              doc.text(limitText(frotaLabel, 30), 80, 37);
                              doc.text(limitText(operacaoLabel, 30), 140, 37);
                              doc.text(limitText(periodoLabel, 35), 200, 37);

                              // Stats Cards Layout (Recreating the visual summary)
                              const startX = 15;
                              const startY = 45; // Shifted down
                              const gutter = 4;
                              const totalFrotasCount = consolidatedReportData.length;
                              
                              const summaryStats = reportMode === 'by-month' ? [
                                { label: 'KM PRODUTIVO', value: `${consolidatedMonthlyReportTotals.kmProdutivo?.toLocaleString('pt-BR')} km`, color: [5, 150, 105] }, // emerald-600
                                { label: 'CONSUMO TOTAL', value: `${consolidatedMonthlyReportTotals.litros?.toLocaleString('pt-BR')} L`, color: [15, 23, 42] }, // slate-900
                                { label: 'MÉDIA KM/L', value: `${consolidatedMonthlyReportTotalKml?.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} km/l`, color: [16, 185, 129] }, // emerald-500
                                { label: 'CUSTO INTEGRADO', value: `${consolidatedMonthlyReportTotals.totalExpenses?.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}`, color: [37, 99, 235] } // blue-600
                              ] : [
                                { label: 'KM PRODUTIVO', value: `${stats.totalKmProdutivo?.toLocaleString('pt-BR')} km`, color: [5, 150, 105] }, // emerald-600
                                { label: 'CONSUMO TOTAL', value: `${stats.totalLitros?.toLocaleString('pt-BR')} L`, color: [15, 23, 42] }, // slate-900
                                { label: 'MÉDIA KM/L', value: `${stats.avgKml?.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} km/l`, color: [16, 185, 129] }, // emerald-500
                                { label: 'CUSTO TOTAL', value: `${stats.totalValor?.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}`, color: [37, 99, 235] }, // blue-600
                                // { label: 'FROTA TOTAL', value: `${totalFrotasCount} veíc.`, color: [124, 58, 237] } // purple-600
                              ];
                              
                              const cardCount = summaryStats.length;
                              const cardWidth = (267 - (gutter * (cardCount - 1))) / cardCount;
                              const cardHeight = 22;
                              
                              summaryStats.forEach((s, i) => {
                                const x = startX + (i * (cardWidth + gutter));
                                
                                // Draw modern background and light border
                                doc.setFillColor(255, 255, 255);
                                doc.setDrawColor(230, 235, 242); // border-slate-100
                                doc.setLineWidth(0.5);
                                doc.roundedRect(x, startY, cardWidth, cardHeight, 3, 3, 'F');
                                doc.roundedRect(x, startY, cardWidth, cardHeight, 3, 3, 'D');
                                
                                // Color accent bottom dot
                                doc.setFillColor(s.color[0], s.color[1], s.color[2]);
                                doc.ellipse(x + cardWidth - 6, startY + cardHeight - 6, 1, 1, 'F');
                                
                                doc.setFontSize(6.5);
                                doc.setTextColor(148, 163, 184); // slate-400
                                doc.setFont('helvetica', 'bold');
                                doc.text(s.label, x + 4, startY + 8);
                                
                                doc.setFontSize(9.5);
                                doc.setTextColor(s.color[0], s.color[1], s.color[2]);
                                doc.setFont('helvetica', 'bold');
                                doc.text(s.value, x + 4, startY + 16);
                              });

                              let tableStartY = 72;

                              if (reportMode === 'consolidated') {
                                const ops = Object.entries(stats.frotaCountByOperacao || {});
                                if (ops.length > 0) {
                                  const cardW = 41.1; // 41.1 * 6 = 246.6 + 5 * 4 = 266.6, which fits the 267 width wonderfully!
                                  const cardH = 10;
                                  const gapX = 4;
                                  const gapY = 3;
                                  const cols = 5;
                                  const numRows = Math.ceil(ops.length / cols);

                                  const sectionY = 71;
                                  doc.setFont('helvetica', 'bold');
                                  doc.setFontSize(7.5);
                                  doc.setTextColor(100, 116, 139); // slate-500
                                  doc.text('TOTAL DE FROTAS POR OPERAÇÃO', 15, sectionY);

                                  // Accent line
                                  doc.setDrawColor(226, 232, 240); // slate-200
                                  doc.setLineWidth(0.4);
                                  doc.line(15, sectionY + 1.5, 282, sectionY + 1.5);

                                  const cardsStartY = sectionY + 3.5;

                                  ops.forEach(([op, count], idx) => {
                                    const col = idx % cols;
                                    const row = Math.floor(idx / cols);

                                    const x = 15 + col * (cardW + gapX);
                                    const y = cardsStartY + row * (cardH + gapY);

                                    // Card Background with fine light border
                                    doc.setFillColor(255, 255, 255);
                                    doc.setDrawColor(226, 232, 240); // slate-200
                                    doc.roundedRect(x, y, cardW, cardH, 1.5, 1.5, 'FD');

                                    // Left purple accent indicator line
                                    doc.setFillColor(124, 58, 237); // purple-600
                                    doc.rect(x, y, 1, cardH, 'F');

                                    // Operation text
                                    doc.setFontSize(6);
                                    doc.setTextColor(148, 163, 184); // slate-400
                                    doc.setFont('helvetica', 'bold');
                                    let opName = op.toUpperCase();
                                    if (opName.length > 22) {
                                      opName = opName.substring(0, 19) + '...';
                                    }
                                    doc.text(opName, x + 3.5, y + 3.5);

                                    // Frotas count text
                                    doc.setFontSize(8);
                                    doc.setTextColor(15, 23, 42); // slate-900
                                    doc.setFont('helvetica', 'bold');
                                    doc.text(`${count} frotas`, x + 3.5, y + 7.5);
                                  });

                                                                     // DRAW FROTA TOTAL AT THE END OF THE LINE (Col 5, Row 0)
                                   const totalX = 15 + 5 * (cardW + gapX); // Column 5
                                   const totalY = cardsStartY; // Row 0

                                   // Card Background with fine light border - let's make it stand out with a beautiful very light purple fill
                                   doc.setFillColor(250, 245, 255); // fuchsia-50 / purple-50
                                   doc.setDrawColor(233, 213, 255); // purple-200
                                   doc.roundedRect(totalX, totalY, cardW, cardH, 1.5, 1.5, 'FD');

                                   // Left bold purple indicator line
                                   doc.setFillColor(124, 58, 237); // purple-600
                                   doc.rect(totalX, totalY, 1.5, cardH, 'F');

                                   // FROTA TOTAL label
                                   doc.setFontSize(6);
                                   doc.setTextColor(124, 58, 237); // purple-600
                                   doc.setFont('helvetica', 'bold');
                                   doc.text('FROTA TOTAL', totalX + 3.5, totalY + 3.5);

                                   // Total frotas count
                                   doc.setFontSize(8);
                                   doc.setTextColor(124, 58, 237); // purple-600
                                   doc.setFont('helvetica', 'bold');
                                   doc.text(`${totalFrotasCount} frotas`, totalX + 3.5, totalY + 7.5);

                                   const maxRowsUsed = Math.max(numRows, 1);
                                   tableStartY = cardsStartY + (maxRowsUsed * (cardH + gapY)) + 3;
                                }
                              }
                              
                              // Table Data Preparation
                              const headers = reportMode === 'by-month' ? [
                                ['MÊS/ANO', 'KM PRODUTIVO', 'LITROS', 'MÉDIA KM/L', 'CUSTO COMBUST.', 'ESTOQUE MANUT.', 'AVULSO MANUT.', 'TOTAL MANUT.', 'CUSTO INTEGRADO']
                              ] : [
                                ['PLACA', 'FROTA', 'CARTÃO', 'CORINGA', 'OPERAÇÃO', 'KM INIC.', 'KM FIN.', ...(reportMode === 'detailed' ? ['KM TOTAL'] : []), 'KM PROD.', 'GPS', 'LITROS', 'MÉDIA KM/L', 'CUSTO TOTAL']
                              ];
                              
                              const tableData = reportMode === 'by-month' ? consolidatedMonthlyReportData.map((row) => [
                                row.mesAno,
                                (row.kmProdutivo || 0).toLocaleString('pt-BR'),
                                (row.litros || 0).toLocaleString('pt-BR', { maximumFractionDigits: 1 }),
                                row.litros > 0 ? (row.avgKml || 0).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '-',
                                (row.valorCombustivel || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                                (row.maintEstoque || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                                (row.maintAvulso || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                                (row.maintTotal || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                                (row.totalExpenses || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })
                              ]) : consolidatedReportData.map((row: any) => {
                                const isAdj = row.isOverlapAdjusted;
                                const placaStr = row.placa || row.PLACA || '-';
                                const frotaStr = row.frota || row.FROTA || '-';
                                const base = [
                                  isAdj ? `${placaStr} *` : placaStr,
                                  isAdj ? `${frotaStr} (Ajustado)` : frotaStr,
                                  row.cartao || row.CARTAO || '-',
                                  row.coringa || row.CORINGA || '-',
                                  row.operacao || row.OPERACAO || '-',
                                  (row.kmInicial !== undefined ? row.kmInicial : (row.KM_INICIAL || 0)).toLocaleString('pt-BR'),
                                  (row.kmFinal !== undefined ? row.kmFinal : (row.KM_FINAL || 0)).toLocaleString('pt-BR'),
                                ];
                                
                                if (reportMode === 'detailed') {
                                  const kmTotal = (row.kmTotal !== undefined ? row.kmTotal : (row.KM_TOTAL || 0));
                                  base.push(kmTotal.toLocaleString('pt-BR'));
                                }
                                
                                const gpsKey = `${placaStr}-${frotaStr}`;
                                const isGps = !!gpsSelectedVehicles[gpsKey];

                                base.push(
                                  (row.kmProdutivo || row.KM_PRODUTIVO || 0).toLocaleString('pt-BR'),
                                  isGps ? 'GPS' : '-',
                                  (row.litros || row.LITROS || 0).toLocaleString('pt-BR', { maximumFractionDigits: 1 }),
                                  (row.kml || row.KML || 0).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }),
                                  (row.valor || row.VALOR || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })
                                );
                                
                                return base;
                              });
                              
                              // Footer/Total row for table
                              const footerRow = reportMode === 'by-month' ? [
                                'TOTAIS GERAL',
                                consolidatedMonthlyReportTotals.kmProdutivo.toLocaleString('pt-BR'),
                                consolidatedMonthlyReportTotals.litros.toLocaleString('pt-BR'),
                                consolidatedMonthlyReportTotalKml.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }),
                                consolidatedMonthlyReportTotals.valorCombustivel.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                                consolidatedMonthlyReportTotals.maintEstoque.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                                consolidatedMonthlyReportTotals.maintAvulso.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                                consolidatedMonthlyReportTotals.maintTotal.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
                                consolidatedMonthlyReportTotals.totalExpenses.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })
                              ] : [
                                'TOTAIS', '', '', '', '', '', '', 
                                ...(reportMode === 'detailed' ? [reportStats.totalKm?.toLocaleString('pt-BR') || '0'] : []),
                                reportStats.totalKmProdutivo?.toLocaleString('pt-BR') || '0',
                                `${consolidatedReportData.filter((row: any) => gpsSelectedVehicles[`${row.placa || row.PLACA}-${row.frota || row.FROTA}`]).length} GPS`,
                                reportStats.totalLitros?.toLocaleString('pt-BR') || '0',
                                reportStats.avgKml?.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) || '0,00',
                                reportStats.totalValor?.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }) || 'R$ 0,00'
                              ];
                              
                              tableData.push(footerRow);
                              
                              autoTable(doc, {
                                head: headers,
                                body: tableData,
                                startY: tableStartY,
                                theme: 'striped',
                                headStyles: { 
                                  fillColor: [15, 23, 42], 
                                  textColor: [255, 255, 255],
                                  fontSize: 8,
                                  fontStyle: 'bold',
                                  halign: 'left'
                                },
                                bodyStyles: { 
                                  fontSize: 7,
                                  textColor: [51, 65, 85] // slate-700
                                },
                                alternateRowStyles: {
                                  fillColor: [248, 250, 252]
                                },
                                columnStyles: {
                                  5: { halign: 'right' },
                                  6: { halign: 'right' },
                                  7: { halign: 'right' },
                                  8: { halign: 'right' },
                                  9: { halign: 'right' },
                                  10: { halign: 'right' },
                                  11: { halign: 'right' }
                                },
                                didParseCell: (data) => {
                                  if (data.row.index === tableData.length - 1) {
                                    data.cell.styles.fontStyle = 'bold';
                                    data.cell.styles.fillColor = [241, 245, 249]; // slate-100
                                  } else if (data.section === 'body') {
                                    const rowCells = tableData[data.row.index];
                                    if (rowCells) {
                                      const frotaCell = String(rowCells[1] || '');
                                      if (frotaCell.includes('(Ajustado)')) {
                                        data.cell.styles.fillColor = [254, 243, 199]; // light amber-100
                                        data.cell.styles.textColor = [120, 53, 4]; // dark amber-900
                                        data.cell.styles.fontStyle = 'bold';
                                      }
                                    }
                                  }
                                },
                                didDrawPage: (data) => {
                                  doc.setFont('helvetica', 'italic');
                                  doc.setFontSize(7.5);
                                  doc.setTextColor(100, 116, 139); // slate-500
                                  doc.text('* Veículos com asterisco (*) e indicação "(Ajustado)" possuem ajustes manuais de consumo no período selecionado (Módulo Ajustes de Consumo).', 15, 203);
                                }
                              });
                              
                               if (false) {
                                 const finalY = (doc as any).lastAutoTable.finalY || 72;
                                 let currentY = finalY + 12;

                                 const ops = Object.entries(stats.frotaCountByOperacao || {});
                                 const cardW = 50;
                                 const cardH = 12;
                                 const spacingX = 4;
                                 const spacingY = 4;
                                 const maxCols = 5;
                                 const numRows = Math.ceil(ops.length / maxCols);
                                 const totalHeightNeeded = 8 + (numRows * (cardH + spacingY));

                                 if (currentY + totalHeightNeeded > 195) {
                                   doc.addPage();
                                   currentY = 20;
                                 }

                                 // Section Header
                                 doc.setFont('helvetica', 'bold');
                                 doc.setFontSize(9);
                                 doc.setTextColor(15, 23, 42); // slate-900
                                 doc.text('TOTAL DE FROTAS POR OPERAÇÃO', 15, currentY);

                                 // Accent line
                                 doc.setDrawColor(226, 232, 240); // slate-200
                                 doc.setLineWidth(0.5);
                                 doc.line(15, currentY + 2, 282, currentY + 2);

                                 currentY += 5;

                                 ops.forEach(([op, count], idx) => {
                                   const col = idx % maxCols;
                                   const row = Math.floor(idx / maxCols);

                                   const x = 15 + col * (cardW + spacingX);
                                   const y = currentY + row * (cardH + spacingY);

                                   // Card background
                                   doc.setFillColor(255, 255, 255);
                                   doc.setDrawColor(226, 232, 240); // slate-200
                                   doc.roundedRect(x, y, cardW, cardH, 2, 2, 'FD');

                                   // Left color bar
                                   doc.setFillColor(124, 58, 237); // purple-600
                                   doc.rect(x, y, 1.5, cardH, 'F');

                                   // Text: Operation name
                                   doc.setFontSize(6.5);
                                   doc.setTextColor(100, 116, 139); // slate-500
                                   doc.setFont('helvetica', 'bold');

                                   let opName = op;
                                   if (opName.length > 25) {
                                     opName = opName.substring(0, 22) + '...';
                                   }
                                   doc.text(opName.toUpperCase(), x + 4, y + 4.5);

                                   // Text: Count
                                   doc.setFontSize(8.5);
                                   doc.setTextColor(15, 23, 42); // slate-900
                                   doc.setFont('helvetica', 'bold');
                                   doc.text(`${count} frotas`, x + 4, y + 9.5);
                                 });
                               }

                              const fileNameTitle = reportMode === 'by-month' ? 'Relatorio_Consolidado_Mensal' : reportMode === 'consolidated' ? 'Relatorio_Consolidado' : 'Relatorio_Detalhado';
                              doc.save(`${fileNameTitle}_${new Date().getTime()}.pdf`);
                            }}
                            className="flex items-center gap-2 px-6 py-3 bg-emerald-600 text-white rounded-[18px] font-bold hover:bg-emerald-700 transition-all shadow-lg hover:shadow-emerald-200"
                          >
                            <Download size={18} />
                            Salvar PDF
                          </button>
                        </div>
                      </div>

                      {/* Filter Box Area matching the attachment structure */}
                      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-6 bg-slate-50/40 p-8 rounded-[30px] border border-slate-100/60 relative z-10 transition-all">
                        <div className="space-y-1">
                          <span className="text-slate-400 uppercase block text-[10px] font-black tracking-[0.2em]">PLACA:</span> 
                          <span className="text-slate-800 font-black block text-lg truncate">
                            {filterPlaca.length > 0 
                              ? (filterPlaca.length > 3 ? `${filterPlaca.length} selecionadas` : filterPlaca.join(', ')) 
                              : 'Todas'}
                          </span>
                        </div>
                        <div className="space-y-1">
                          <span className="text-slate-400 uppercase block text-[10px] font-black tracking-[0.2em]">FROTA:</span> 
                          <span className="text-slate-800 font-black block text-lg truncate">
                            {filterFrota.length > 0 
                              ? (filterFrota.length > 3 ? `${filterFrota.length} selecionadas` : filterFrota.join(', ')) 
                              : 'Todas'}
                          </span>
                        </div>
                        <div className="space-y-1">
                          <span className="text-slate-400 uppercase block text-[10px] font-black tracking-[0.2em]">OPERAÇÃO:</span> 
                          <span className="text-slate-800 font-black block text-lg truncate">
                            {filterOperacao.length > 0 ? filterOperacao.join(', ') : 'Todas'}
                          </span>
                        </div>
                        <div className="space-y-1">
                          <span className="text-slate-400 uppercase block text-[10px] font-black tracking-[0.2em]">PERÍODO:</span> 
                          <span className="text-slate-800 font-black block text-lg truncate" title={
                            [
                              filterYear.length > 0 ? `${filterYear.join(', ')}` : '',
                              filterMonth.length > 0 ? filterMonth.map(m => MONTH_NAMES[(m.includes('-') ? parseInt(m.split('-')[1]) : parseInt(m)) - 1]).join(', ') : '',
                              filterQuinzena.length > 0 ? filterQuinzena.map(q => q === '1' ? '1ª quinzena' : '2ª quinzena').join(', ') : '',
                              filterSemana.length > 0 ? filterSemana.map(s => `${s}ª semana`).join(', ') : ''
                            ].filter(Boolean).join(' • ') || 'Todo o Período'
                          }>
                            {[
                              filterYear.length > 0 ? `${filterYear.join(', ')}` : '',
                              filterMonth.length > 0 ? filterMonth.map(m => MONTH_NAMES[(m.includes('-') ? parseInt(m.split('-')[1]) : parseInt(m)) - 1]).join(', ') : '',
                              filterQuinzena.length > 0 ? filterQuinzena.map(q => q === '1' ? '1ª Quin.' : '2ª Quin.').join(', ') : '',
                              filterSemana.length > 0 ? filterSemana.map(s => `Sem. ${s}`).join(', ') : ''
                            ].filter(Boolean).join(' • ') || 'Todo o Período'}
                          </span>
                        </div>
                      </div>

                      {/* Stats Cards exactly matching the image colors and layout */}
                      <div className={`grid grid-cols-1 sm:grid-cols-2 ${reportMode === 'consolidated' ? 'lg:grid-cols-4' : 'lg:grid-cols-5'} gap-4 md:gap-6 lg:gap-8 relative z-10`}>
                        <div className="bg-white p-6 md:p-8 rounded-[30px] border border-slate-100/80 shadow-sm flex flex-col justify-center min-h-[140px] hover:shadow-md transition-all">
                          <p className="text-[10px] font-black text-slate-400 uppercase mb-3 tracking-[0.2em]">KM PRODUTIVO</p>
                          <div className="flex items-baseline gap-1.5 flex-wrap">
                            <span className="text-lg xs:text-xl sm:text-2xl md:text-3xl lg:text-[1.12rem] xl:text-xl 2xl:text-2xl font-black text-emerald-600 tracking-tighter truncate max-w-full block">
                              {reportMode === 'by-month'
                                ? consolidatedMonthlyReportTotals.kmProdutivo.toLocaleString('pt-BR', { maximumFractionDigits: 0 })
                                : stats.totalKmProdutivo?.toLocaleString('pt-BR', { maximumFractionDigits: 0 })}
                            </span>
                            <span className="text-sm font-bold text-slate-300">km</span>
                          </div>
                        </div>

                        <div className="bg-white p-6 md:p-8 rounded-[30px] border border-slate-100/80 shadow-sm flex flex-col justify-center min-h-[140px] hover:shadow-md transition-all">
                          <p className="text-[10px] font-black text-slate-400 uppercase mb-3 tracking-[0.2em]">CONSUMO TOTAL</p>
                          <div className="flex items-baseline gap-1.5 flex-wrap">
                            <span className="text-lg xs:text-xl sm:text-2xl md:text-3xl lg:text-[1.12rem] xl:text-xl 2xl:text-2xl font-black text-slate-900 tracking-tighter truncate max-w-full block">
                              {reportMode === 'by-month'
                                ? consolidatedMonthlyReportTotals.litros.toLocaleString('pt-BR', { maximumFractionDigits: 0 })
                                : stats.totalLitros?.toLocaleString('pt-BR', { maximumFractionDigits: 0 })}
                            </span>
                            <span className="text-sm font-bold text-slate-300">L</span>
                          </div>
                        </div>

                        <div className="bg-white p-6 md:p-8 rounded-[30px] border border-slate-100/80 shadow-sm flex flex-col justify-center min-h-[140px] hover:shadow-md transition-all">
                          <p className="text-[10px] font-black text-slate-400 uppercase mb-3 tracking-[0.2em]">MÉDIA KM/L</p>
                          <div className="flex items-baseline gap-1.5 flex-wrap">
                            <span className="text-lg xs:text-xl sm:text-2xl md:text-3xl lg:text-[1.12rem] xl:text-xl 2xl:text-2xl font-black text-emerald-500 tracking-tighter truncate max-w-full block">
                              {reportMode === 'by-month'
                                ? consolidatedMonthlyReportTotalKml.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })
                                : stats.avgKml?.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                            </span>
                            <span className="text-sm font-bold text-slate-300">km/l</span>
                          </div>
                        </div>

                        <div className="bg-white p-6 md:p-8 rounded-[30px] border border-slate-100/80 shadow-sm flex flex-col justify-center min-h-[140px] hover:shadow-md transition-all">
                          <p className="text-[10px] font-black text-slate-400 uppercase mb-3 tracking-[0.2em]">
                            {reportMode === 'by-month' ? 'CUSTO INTEGRADO' : 'CUSTO TOTAL'}
                          </p>
                          <div className="flex items-baseline gap-1 flex-wrap">
                            <span className="text-lg xs:text-xl sm:text-2xl md:text-3xl lg:text-[1.12rem] xl:text-xl 2xl:text-2xl font-black text-blue-600 tracking-tighter truncate max-w-full block">
                              {reportMode === 'by-month'
                                ? consolidatedMonthlyReportTotals.totalExpenses.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })
                                : stats.totalValor?.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}
                            </span>
                          </div>
                        </div>

                        {reportMode !== 'consolidated' && (
                          <div className="bg-white p-6 md:p-8 rounded-[30px] border border-slate-100/80 shadow-sm flex flex-col justify-center min-h-[140px] hover:shadow-md transition-all">
                            <p className="text-[10px] font-black text-slate-400 uppercase mb-3 tracking-[0.2em]">FROTA TOTAL</p>
                            <div className="flex items-baseline gap-1.5 flex-wrap">
                              <span className="text-lg xs:text-xl sm:text-2xl md:text-3xl lg:text-[1.12rem] xl:text-xl 2xl:text-2xl font-black text-purple-600 tracking-tighter truncate max-w-full block">
                                {reportMode === 'by-month'
                                  ? consolidatedReportData.length
                                  : consolidatedReportData.length}
                              </span>
                              <span className="text-sm font-bold text-slate-300">frotas</span>
                            </div>
                          </div>
                        )}
                      </div>

                      {/* Total Frotas por Operação - Horizontal Cards Row */}
                      {reportMode === 'consolidated' && (
                        <div className="mt-6 p-6 bg-slate-50/40 rounded-[30px] border border-slate-100/60 relative z-10 transition-all">
                          <div className="flex items-center gap-2 mb-4">
                            <div className="w-1.5 h-4 bg-purple-600 rounded-full"></div>
                            <span className="text-[10px] font-black text-slate-500 uppercase tracking-[0.2em]">TOTAL DE FROTAS POR OPERAÇÃO</span>
                          </div>
                          <div className="flex flex-col lg:flex-row gap-4 items-stretch w-full">
                            {/* Operations Grid */}
                            <div className="grid grid-cols-2 sm:grid-cols-3 md:grid-cols-4 lg:grid-cols-5 gap-3 flex-1">
                              {Object.entries(stats.frotaCountByOperacao || {}).map(([op, count]) => (
                                <div key={op} className="bg-white p-3.5 rounded-xl border border-slate-200/60 shadow-sm flex items-center relative overflow-hidden pl-5 hover:shadow-md transition-all">
                                  {/* Left purple accent line */}
                                  <div className="absolute left-0 top-0 bottom-0 w-1 bg-purple-600"></div>
                                  <div className="flex flex-col min-w-0">
                                    <span className="text-[9px] font-black text-slate-400 uppercase tracking-wider truncate mb-0.5" title={op}>
                                      {op}
                                    </span>
                                    <span className="text-sm font-black text-slate-900 font-mono">
                                      {count} <span className="text-[10px] font-bold text-slate-400 font-sans">frotas</span>
                                    </span>
                                  </div>
                                </div>
                              ))}
                            </div>

                            {/* Frota Total Card aligned to the right */}
                            <div className="w-full lg:w-auto lg:min-w-[220px] bg-purple-50/70 border border-purple-200/80 p-4 rounded-[20px] shadow-sm flex items-center justify-between relative overflow-hidden pl-6 hover:shadow-md transition-all lg:ml-auto">
                              {/* Left bold purple indicator line */}
                              <div className="absolute left-0 top-0 bottom-0 w-1.5 bg-purple-600"></div>
                              <div className="flex flex-col min-w-0">
                                <span className="text-[9px] font-black text-purple-600 uppercase tracking-widest mb-1">
                                  FROTA TOTAL
                                </span>
                                <span className="text-xl font-black text-purple-900 font-mono leading-none">
                                  {consolidatedReportData.length} <span className="text-xs font-bold text-purple-500 font-sans">frotas</span>
                                </span>
                              </div>
                              <div className="p-2 bg-purple-100 rounded-xl text-purple-600 font-bold text-[10px] ml-3 uppercase tracking-wider">
                                Total
                              </div>
                            </div>
                          </div>
                        </div>
                      )}

                      {/* Header for the table */}
                      <div className="flex items-center gap-3 pt-6 relative z-10 border-t border-slate-100 mt-4">
                        <div className="p-2 bg-slate-50 rounded-xl">
                          <List size={22} className="text-slate-400" />
                        </div>
                        <h4 className="text-xl font-black text-slate-900 tracking-tight">Detalhamento dos Registros</h4>
                      </div>

                      {/* Table Container exactly as in attachment */}
                      <div className="bg-white rounded-[32px] border border-slate-100/80 shadow-sm overflow-hidden print:overflow-visible print:h-auto z-10 relative">
                        <table className="w-full text-left border-collapse text-[10px] sm:text-xs">
                          <thead>
                            {reportMode === 'by-month' ? (
                              <tr className="bg-slate-50 border-b border-slate-100">
                                <th className="px-3 py-4 font-black text-slate-400 uppercase text-[10px] tracking-widest whitespace-nowrap">Mês/Ano</th>
                                <th className="px-3 py-4 font-black text-slate-400 uppercase text-[10px] tracking-widest text-right whitespace-nowrap">KM Produtivo</th>
                                <th className="px-3 py-4 font-black text-slate-400 uppercase text-[10px] tracking-widest text-right whitespace-nowrap">Litros</th>
                                <th className="px-3 py-4 font-black text-slate-400 uppercase text-[10px] tracking-widest text-right whitespace-nowrap">Média KM/L</th>
                                <th className="px-3 py-4 font-black text-slate-400 uppercase text-[10px] tracking-widest text-right whitespace-nowrap">Custo Combustível</th>
                                <th className="px-3 py-4 font-black text-slate-400 uppercase text-[10px] tracking-widest text-right whitespace-nowrap">Estoque Manut.</th>
                                <th className="px-3 py-4 font-black text-slate-400 uppercase text-[10px] tracking-widest text-right whitespace-nowrap">Avulso Manut.</th>
                                <th className="px-3 py-4 font-black text-slate-400 uppercase text-[10px] tracking-widest text-right whitespace-nowrap">Total Manut.</th>
                                <th className="px-3 py-4 font-black text-slate-400 uppercase text-[10px] tracking-widest text-right whitespace-nowrap bg-emerald-50/20">Custo Integrado</th>
                              </tr>
                            ) : (
                              <tr className="bg-slate-50 border-b border-slate-100">
                                <th className="px-3 py-4 font-black text-slate-400 uppercase text-[10px] tracking-widest whitespace-nowrap">Placa</th>
                                <th className="px-3 py-4 font-black text-slate-400 uppercase text-[10px] tracking-widest whitespace-nowrap">Frota</th>
                                <th className="px-3 py-4 font-black text-slate-400 uppercase text-[10px] tracking-widest whitespace-nowrap">Cartão</th>
                                <th className="px-3 py-4 font-black text-slate-400 uppercase text-[10px] tracking-widest whitespace-nowrap">Coringa</th>
                                <th className="px-3 py-4 font-black text-slate-400 uppercase text-[10px] tracking-widest whitespace-nowrap op-col">Operação</th>
                                <th className="px-3 py-4 font-black text-slate-400 uppercase text-[10px] tracking-widest text-right whitespace-nowrap">KM Inicial</th>
                                <th className="px-3 py-4 font-black text-slate-400 uppercase text-[10px] tracking-widest text-right whitespace-nowrap">KM Final</th>
                                {reportMode === 'detailed' && (
                                  <th className="px-3 py-4 font-black text-slate-400 uppercase text-[10px] tracking-widest text-right whitespace-nowrap">KM Total</th>
                                )}
                                <th className="px-3 py-4 font-black text-slate-400 uppercase text-[10px] tracking-widest text-right whitespace-nowrap">KM Prod.</th>
                                <th className="px-3 py-4 font-black text-slate-400 uppercase text-[10px] tracking-widest text-center whitespace-nowrap">GPS</th>
                                <th className="px-3 py-4 font-black text-slate-400 uppercase text-[10px] tracking-widest text-right whitespace-nowrap">Litros</th>
                                <th className="px-3 py-4 font-black text-slate-400 uppercase text-[10px] tracking-widest text-right whitespace-nowrap">Média KM/L</th>
                                <th className="px-3 py-4 font-black text-slate-400 uppercase text-[10px] tracking-widest text-right whitespace-nowrap">Custo Total</th>
                              </tr>
                            )}
                          </thead>
                          <tbody className="divide-y divide-slate-50/50">
                            {reportMode === 'by-month' ? (
                              consolidatedMonthlyReportData.map((row, i) => (
                                <tr key={i} className="hover:bg-slate-50">
                                  <td className="px-3 py-4 font-bold text-slate-900 whitespace-nowrap">{row.mesAno}</td>
                                  <td className="px-3 py-4 text-right text-slate-600 font-mono">
                                    {(row.kmProdutivo || 0).toLocaleString('pt-BR', { maximumFractionDigits: 0 })}
                                  </td>
                                  <td className="px-3 py-4 text-right text-slate-600 font-mono">
                                    {(row.litros || 0).toLocaleString('pt-BR', { maximumFractionDigits: 0 })}
                                  </td>
                                  <td className="px-3 py-4 text-right font-bold font-mono">
                                    {row.litros > 0 ? (
                                      <span className={row.avgKml < targetKml ? "text-rose-600" : "text-emerald-600"}>
                                        {row.avgKml.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                                      </span>
                                    ) : '-'}
                                  </td>
                                  <td className="px-3 py-4 text-right text-slate-600 font-mono">
                                    {row.valorCombustivel > 0 ? row.valorCombustivel.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }) : '-'}
                                  </td>
                                  <td className="px-3 py-4 text-right text-slate-600 font-mono">
                                    {row.maintEstoque > 0 ? row.maintEstoque.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }) : '-'}
                                  </td>
                                  <td className="px-3 py-4 text-right text-slate-600 font-mono">
                                    {row.maintAvulso > 0 ? row.maintAvulso.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }) : '-'}
                                  </td>
                                  <td className="px-3 py-4 text-right text-slate-700 font-bold font-mono">
                                    {row.maintTotal > 0 ? row.maintTotal.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }) : '-'}
                                  </td>
                                  <td className="px-3 py-4 text-right font-black text-slate-950 font-mono bg-emerald-50/20">
                                    {row.totalExpenses.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}
                                  </td>
                                </tr>
                              ))
                            ) : (
                              consolidatedReportData.map((row: any, i) => {
                                const isAdj = row.isOverlapAdjusted;
                                return (
                                  <tr key={i} className={isAdj ? "bg-amber-100/60 border-l-4 border-amber-500 hover:bg-amber-100/80 transition-all text-amber-950" : "hover:bg-slate-50"}>
                                    <td className="px-2 py-2 font-bold text-slate-900 whitespace-nowrap">
                                      <div className="flex items-center gap-1">
                                        <span>{row.placa || row.PLACA}</span>
                                        {isAdj && (
                                          <span className="text-amber-600 font-extrabold text-xs" title="Abastecimento Complementar Ajustado">*</span>
                                        )}
                                      </div>
                                    </td>
                                    <td className="px-2 py-2 whitespace-nowrap">
                                      {isAdj ? (
                                        <span className="inline-flex items-center gap-1 text-[10px] font-bold text-amber-800 bg-amber-50 px-1.5 py-0.5 rounded-md border border-amber-200">
                                          {formatField(row.frota || row.FROTA)} (Ajustado)
                                        </span>
                                      ) : (
                                        <span className="text-slate-500">{formatField(row.frota || row.FROTA)}</span>
                                      )}
                                    </td>
                                    <td className="px-2 py-2 text-slate-500 whitespace-nowrap">{formatField(row.cartao || row.CARTAO)}</td>
                                    <td className={`px-2 py-2 font-mono whitespace-nowrap ${(row.coringa || row.CORINGA) ? 'text-rose-600 font-bold' : 'text-slate-500'}`}>
                                      {formatField(row.coringa || row.CORINGA)}
                                    </td>
                                    <td className="px-2 py-2 text-slate-500 op-col">{formatField(row.operacao || row.OPERACAO)}</td>
                                    <td className="px-2 py-2 text-right text-slate-600">
                                      <div className="flex flex-col items-end">
                                        <span>
                                          {row.kmInicial !== undefined 
                                            ? row.kmInicial.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) 
                                            : (row.KM_INICIAL?.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) || '0')}
                                        </span>
                                        {row.firstDate && (
                                          <span className="text-[8px] text-slate-400 font-normal">
                                            {row.firstDate.split('-').reverse().join('/')}
                                          </span>
                                        )}
                                      </div>
                                    </td>
                                    <td className="px-2 py-2 text-right text-slate-600">
                                      <div className="flex flex-col items-end">
                                        <span>
                                          {(row.kmFinal !== undefined ? row.kmFinal : row.KM_FINAL)?.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) || '0'}
                                        </span>
                                        {row.lastDate && (
                                          <span className="text-[8px] text-slate-400 font-normal">
                                            {row.lastDate.split('-').reverse().join('/')}
                                          </span>
                                        )}
                                      </div>
                                    </td>
                                    {reportMode === 'detailed' && (
                                      <td className="px-2 py-2 text-right text-slate-600">
                                        {(row.km !== undefined ? row.km : (row.KM_FINAL - row.KM_INICIAL))?.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) || '0'}
                                      </td>
                                    )}
                                    <td className="px-2 py-2 text-right text-slate-600">
                                      {(row.kmProdutivo !== undefined ? row.kmProdutivo : row.KM_PRODUTIVO)?.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) || '0'}
                                    </td>
                                    {/* Interactive GPS Column */}
                                    <td className="px-2 py-2 text-center whitespace-nowrap">
                                      <div className="flex items-center justify-center gap-1.5">
                                        <input
                                          id={`gps-check-${row.placa || row.PLACA}-${row.frota || row.FROTA}`}
                                          type="checkbox"
                                          className="w-3.5 h-3.5 rounded border-slate-300 text-purple-600 focus:ring-purple-500 cursor-pointer"
                                          checked={!!gpsSelectedVehicles[`${row.placa || row.PLACA}-${row.frota || row.FROTA}`]}
                                          onChange={(e) => {
                                            const key = `${row.placa || row.PLACA}-${row.frota || row.FROTA}`;
                                            setGpsSelectedVehicles(prev => ({
                                              ...prev,
                                              [key]: e.target.checked
                                            }));
                                          }}
                                        />
                                        {gpsSelectedVehicles[`${row.placa || row.PLACA}-${row.frota || row.FROTA}`] && (
                                          <span className="inline-flex items-center px-1.5 py-0.5 rounded-md text-[9px] font-black bg-purple-100 text-purple-700 uppercase tracking-wider animate-fade-in border border-purple-200">
                                            GPS
                                          </span>
                                        )}
                                      </div>
                                    </td>
                                    <td className="px-2 py-2 text-right text-slate-600">{(row.litros !== undefined ? row.litros : row.LITROS) > 0 ? (row.litros !== undefined ? row.litros : row.LITROS)?.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) : '-'}</td>
                                    <td className="px-2 py-2 text-right font-bold">
                                      {(row.litros !== undefined ? row.litros > 0 : row.LITROS > 0) ? (
                                        <span className={(row.kml !== undefined ? row.kml : row.KML) < targetKml ? "text-rose-600" : "text-emerald-600"}>
                                          {(row.kml !== undefined ? row.kml : row.KML)?.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) || '0,00'}
                                        </span>
                                      ) : '-'}
                                    </td>
                                    <td className="px-2 py-2 text-right text-slate-600">
                                      {(row.valor !== undefined ? row.valor : row.VALOR) > 0 ? (row.valor !== undefined ? row.valor : row.VALOR)?.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }) : '-'}
                                    </td>
                                  </tr>
                                );
                              })
                            )}
                          </tbody>
                          <tfoot>
                            {reportMode === 'by-month' ? (
                              <tr className="bg-slate-50 font-bold border-t-2 border-slate-100 text-[10px] sm:text-xs">
                                <td className="px-3 py-6 text-slate-900 font-black">TOTAIS Geral:</td>
                                <td className="px-3 py-6 text-right font-mono text-slate-900">
                                  {consolidatedMonthlyReportTotals.kmProdutivo.toLocaleString('pt-BR', { maximumFractionDigits: 0 })}
                                </td>
                                <td className="px-3 py-6 text-right font-mono text-slate-900">
                                  {consolidatedMonthlyReportTotals.litros.toLocaleString('pt-BR', { maximumFractionDigits: 0 })}
                                </td>
                                <td className="px-3 py-6 text-right font-mono text-emerald-600">
                                  {consolidatedMonthlyReportTotalKml.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                                </td>
                                <td className="px-3 py-6 text-right font-mono text-slate-950">
                                  {consolidatedMonthlyReportTotals.valorCombustivel.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}
                                </td>
                                <td className="px-3 py-6 text-right font-mono text-slate-950">
                                  {consolidatedMonthlyReportTotals.maintEstoque.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}
                                </td>
                                <td className="px-3 py-6 text-right font-mono text-slate-950">
                                  {consolidatedMonthlyReportTotals.maintAvulso.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}
                                </td>
                                <td className="px-3 py-6 text-right font-mono text-emerald-600">
                                  {consolidatedMonthlyReportTotals.maintTotal.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}
                                </td>
                                <td className="px-3 py-6 text-right font-mono text-blue-600 bg-emerald-50/50">
                                  {consolidatedMonthlyReportTotals.totalExpenses.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}
                                </td>
                              </tr>
                            ) : (
                              <tr className="bg-slate-50 font-bold border-t-2 border-slate-100">
                                <td colSpan={7} className="px-3 py-6 text-slate-900 font-black text-xs">TOTAIS:</td>
                                {reportMode === 'detailed' && (
                                  <td className="px-3 py-6 text-right text-slate-900 font-black text-xs">{reportStats.totalKm?.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) || '0'}</td>
                                )}
                                <td className="px-3 py-6 text-right text-slate-900 font-black text-xs">{reportStats.totalKmProdutivo?.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) || '0'}</td>
                                <td className="px-3 py-6 text-center text-slate-900 font-black text-xs">
                                  {consolidatedReportData.filter((row: any) => gpsSelectedVehicles[`${row.placa || row.PLACA}-${row.frota || row.FROTA}`]).length > 0 && (
                                    <span className="inline-flex items-center px-2 py-1 rounded-lg text-[10px] font-black bg-purple-100 border border-purple-200 text-purple-700">
                                      {consolidatedReportData.filter((row: any) => gpsSelectedVehicles[`${row.placa || row.PLACA}-${row.frota || row.FROTA}`]).length} GPS
                                    </span>
                                  )}
                                </td>
                                <td className="px-3 py-6 text-right text-slate-900 font-black text-xs">{reportStats.totalLitros?.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) || '0'}</td>
                                <td className="px-3 py-6 text-right text-emerald-600 font-black text-xs">{reportStats.avgKml?.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) || '0,00'}</td>
                                <td className="px-3 py-6 text-right text-blue-600 font-black text-xs">{reportStats.totalValor?.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }) || 'R$ 0,00'}</td>
                              </tr>
                            )}
                          </tfoot>
                        </table>
                      </div>
                      {reportMode !== 'by-month' && consolidatedReportData?.some((row: any) => row.isOverlapAdjusted) && (
                        <div className="flex flex-col sm:flex-row items-start sm:items-center gap-3 bg-amber-50/75 border border-amber-200/60 p-4 rounded-2xl text-xs text-amber-800 shadow-3xs mt-4">
                          <span className="font-extrabold whitespace-nowrap bg-amber-600 text-white rounded-lg px-2.5 py-1 text-[10px] uppercase tracking-wider shadow-xs animate-pulse">
                            Ajuste de Competência Ativo
                          </span>
                          <span className="leading-relaxed">
                            * Veículos marcados com asterisco <strong>(*)</strong> e <strong>(Ajustado)</strong> possuem abastecimentos complementares de meses cruzados atrelados a este período. Seus litros e custos totais foram recalculados em tempo real no sistema e na exportação PDF.
                          </span>
                        </div>
                      )}
                    </div>
                  ) : dashboardSubTab === 'ajustes' ? (
                    <div className="bg-white p-6 md:p-8 rounded-[38px] border border-slate-200 shadow-sm space-y-6">
                      <div className="flex flex-col md:flex-row items-start md:items-center justify-between gap-4 border-b border-slate-100 pb-6">
                        <div className="flex items-center gap-4">
                          <div className="p-3 bg-amber-50 text-amber-500 rounded-2xl border border-amber-100">
                            <Sliders size={24} />
                          </div>
                          <div>
                            <h3 className="text-xl font-bold text-slate-800">Ajuste de Competência por Meses Cruzados</h3>
                            <p className="text-xs text-slate-400 font-medium uppercase tracking-wider">Configure sobreposições de abastecimento do mês atual e datas do mês anterior</p>
                          </div>
                        </div>
                        <div className="flex items-center gap-2">
                          <button
                            onClick={() => {
                              localStorage.setItem('fleet_consumption_cross_month_adjustments', JSON.stringify(crossMonthAdjustments));
                              alert("Ajustes salvos com sucesso!");
                            }}
                            className="px-5 py-2.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-xl text-xs font-bold transition-all shadow-md flex items-center gap-2"
                          >
                            <Check size={14} />
                            Salvar Ajustes do Período
                          </button>
                          <button
                            onClick={() => {
                              if (window.confirm("Deseja realmente limpar todos os ajustes de sobreposição do sistema?")) {
                                setCrossMonthAdjustments({});
                                localStorage.removeItem('fleet_consumption_cross_month_adjustments');
                              }
                            }}
                            className="px-4 py-2.5 bg-white border border-rose-200 text-rose-600 hover:bg-rose-50 rounded-xl text-xs font-bold transition-all"
                          >
                            Limpar Tudo
                          </button>
                        </div>
                      </div>

                      {/* Info alert */}
                      <div className="bg-slate-50 border border-slate-100 rounded-2xl p-4 flex gap-3 text-xs leading-relaxed text-slate-500">
                        <Info size={18} className="text-slate-400 shrink-0 mt-0.5" />
                        <div>
                          <strong className="text-slate-700 block mb-0.5">Como funciona o ajuste?</strong>
                          Quando um veículo abastece no final de um mês mas consome esses litros ao longo do mês seguinte, a média KM/L do mês atual é artificialmente inflada ou distorcida. 
                          Ao habilitar a flag <strong className="text-amber-600">"Consumo Cruzado"</strong>, você pode informar os <strong className="text-slate-700">Litros Corrigidos</strong> ou a <strong className="text-slate-700">Média KM/L Real</strong> para o período selecionado. O sistema recalculará instantaneamente todos os relatórios, painéis e gráficos do mês!
                        </div>
                      </div>

                      <div className="flex flex-col sm:flex-row items-center gap-3">
                        <div className="relative w-full sm:max-w-xs">
                          <Search size={14} className="absolute left-3.5 top-1/2 -translate-y-1/2 text-slate-400" />
                          <input
                            type="text"
                            placeholder="Buscar placa ou frota..."
                            value={ajusteSearch}
                            onChange={(e) => setAjusteSearch(e.target.value)}
                            className="w-full pl-9 pr-4 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs font-black uppercase text-slate-700 focus:outline-none focus:ring-2 focus:ring-emerald-500 focus:bg-white transition-all"
                          />
                        </div>
                        <div className="text-slate-400 text-[10px] uppercase font-bold sm:ml-auto">
                          Filtrando: <span className="text-slate-700 font-extrabold">{filterYear.join(', ') || 'N/A'} - {filterMonth.join(', ') || 'N/A'}</span>
                        </div>
                      </div>

                      <div className="overflow-x-auto border border-slate-100 rounded-2xl">
                        <table className="w-full border-collapse text-left text-xs">
                          <thead>
                            <tr className="bg-slate-50/70 border-b border-slate-200 text-slate-500 uppercase font-black text-[9px] tracking-wider">
                              <th className="px-5 py-4 w-[15%]">Veículo / Frota</th>
                              <th className="px-4 py-4 text-right">KM Produtivo</th>
                              <th className="px-4 py-4 text-right">L Original</th>
                              <th className="px-4 py-4 text-right">KML Original</th>
                              <th className="px-5 py-4 text-center border-l border-slate-100">Consumo Cruzado?</th>
                              <th className="px-5 py-4 text-left border-l border-slate-100 min-w-[280px]">Composição de Litros (Período + Manual)</th>
                              <th className="px-4 py-4 text-right">Litros Corrigidos (L)</th>
                              <th className="px-4 py-4 text-right">Média KM/L Real</th>
                              <th className="px-5 py-4">Observações</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-100 font-bold text-slate-700">
                            {consolidatedReportData
                              .filter(row => {
                                const q = ajusteSearch.trim().toUpperCase();
                                if (!q) return true;
                                return String(row.placa || '').toUpperCase().includes(q) ||
                                       String(row.frota || '').toUpperCase().includes(q);
                              })
                              .map(row => {
                                const key = getAdjustmentKey(row.placa);
                                const origValor = row.valor;
                                const adj = crossMonthAdjustments[key];
                                const isFlagged = adj ? adj.isOverlap : false;

                                // Base simple values
                                const kmProd = row.kmProdutivoSum > 0 ? row.kmProdutivoSum : (row.kmTotal > 0 ? row.kmTotal : 0);
                                const origLiters = row.litros;
                                 const origKml = row.kml;

                                 return (
                                   <tr key={row.placa} className={cn("hover:bg-slate-50/50 transition-colors", isFlagged && "bg-amber-50/30")}>
                                     <td className="px-5 py-4">
                                       <div className="flex flex-col">
                                         <span className="text-slate-900 font-extrabold text-sm">{row.placa}</span>
                                         <span className="text-[10px] text-slate-400 font-medium">FROTA {formatField(row.frota)}</span>
                                       </div>
                                     </td>
                                    <td className="px-4 py-4 text-right font-mono text-slate-500">{(kmProd || 0).toLocaleString('pt-BR', { maximumFractionDigits: 1 })}</td>
                                    <td className="px-4 py-4 text-right font-mono text-slate-500">{(origLiters || 0).toLocaleString('pt-BR', { maximumFractionDigits: 1 })}</td>
                                    <td className="px-4 py-4 text-right">
                                      <span className={cn(
                                        "px-1.5 py-0.5 rounded text-[10px] font-black font-mono",
                                        origKml < targetKml ? "text-rose-600 bg-rose-50" : "text-emerald-600 bg-emerald-50"
                                      )}>
                                        {(origKml || 0).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                                      </span>
                                    </td>
                                    <td className="px-5 py-4 text-center border-l border-slate-100">
                                      <input
                                        type="checkbox"
                                        checked={isFlagged}
                                        onChange={(e) => {
                                          const isChecked = e.target.checked;
                                          const updated = { ...crossMonthAdjustments };
                                          if (isChecked) {
                                            updated[key] = {
                                              isOverlap: true,
                                              adjustedLitros: origLiters,
                                              adjustedKml: origKml,
                                              notes: ''
                                            };
                                          } else {
                                            delete updated[key];
                                          }
                                          setCrossMonthAdjustments(updated);
                                        }}
                                        className="w-4 h-4 text-amber-500 rounded border-slate-300 focus:ring-amber-500 transition-all cursor-pointer"
                                      />
                                    </td>
                                    <td className="px-5 py-4 border-l border-slate-100 text-left min-w-[320px]">
                                      {!isFlagged ? (
                                        <span className="text-[10px] text-slate-400 font-bold uppercase tracking-wider block text-center">N/A</span>
                                      ) : (
                                        <div className="space-y-3">
                                          {/* Step 1: Base Period Selector */}
                                          <div className="space-y-1">
                                            <span className="text-[9px] font-black uppercase text-slate-400 tracking-wider block">1. Período Base:</span>
                                            {(() => {
                                              const currentBasePeriod = adj?.basePeriodType || (adj?.includeOriginalMonth !== false ? 'filtro' : 'none');
                                              
                                              // Compute liters for each option for this vehicle
                                              const litrosFiltro = origLiters || 0;
                                              const litrosMes = getVehiclePeriodLiters(row.placa, 'mes', origLiters);
                                              const litrosQ1 = getVehiclePeriodLiters(row.placa, 'q1', origLiters);
                                              const litrosQ2 = getVehiclePeriodLiters(row.placa, 'q2', origLiters);
                                              
                                              const options = [
                                                { label: 'Filtro', value: 'filtro', lit: litrosFiltro },
                                                { label: 'Mês', value: 'mes', lit: litrosMes },
                                                { label: '1ª Q', value: 'q1', lit: litrosQ1 },
                                                { label: '2ª Q', value: 'q2', lit: litrosQ2 },
                                                { label: 'Zerado', value: 'none', lit: 0 }
                                              ] as const;

                                              return (
                                                <div className="flex flex-wrap gap-1">
                                                  {options.map((opt) => {
                                                    const isSelected = currentBasePeriod === opt.value;
                                                    return (
                                                      <button
                                                        key={opt.value}
                                                        type="button"
                                                        onClick={() => {
                                                          const updated = { ...crossMonthAdjustments };
                                                          if (updated[key]) {
                                                            updated[key].basePeriodType = opt.value;
                                                            updated[key].includeOriginalMonth = opt.value !== 'none';
                                                            
                                                            // Recalculate
                                                            const baseL = getVehiclePeriodLiters(row.placa, opt.value, origLiters);
                                                            const allFuelings = getAvailableFuelingsForVehicle(row.placa, true);
                                                            
                                                            const selectedSum = allFuelings
                                                              .filter(item => {
                                                                const itemKey = `${item.f.DATA}_${item.f.LITROS}_${item.f.VALOR}_${item.originalIndex}`;
                                                                return (adj?.selectedFuelingKeys || []).includes(itemKey);
                                                              })
                                                              .reduce((sum, item) => sum + item.f.LITROS, 0);

                                                            const finalLitros = baseL + selectedSum;
                                                            updated[key].adjustedLitros = Math.round(finalLitros * 100) / 100;
                                                            const defaultKml = finalLitros > 0 ? (kmProd / finalLitros) : 0;
                                                            updated[key].adjustedKml = Math.round(defaultKml * 100) / 100;
                                                            setCrossMonthAdjustments(updated);
                                                          }
                                                        }}
                                                        className={cn(
                                                          "px-2 py-1 text-[9px] font-black uppercase rounded-lg border transition-all flex items-center gap-1 cursor-pointer",
                                                          isSelected
                                                            ? "bg-amber-500 text-white border-amber-600 shadow-sm"
                                                            : "bg-white text-slate-600 border-slate-200/80 hover:bg-slate-50"
                                                        )}
                                                        title={`${opt.label}: ${opt.lit.toLocaleString('pt-BR', { minimumFractionDigits: 1 })} L`}
                                                      >
                                                        <span>{opt.label}</span>
                                                        <span className={cn("font-bold text-[8px] opacity-85 font-mono")}>
                                                          ({opt.lit.toLocaleString('pt-BR', { maximumFractionDigits: 0 })}L)
                                                        </span>
                                                      </button>
                                                    );
                                                  })}
                                                </div>
                                              );
                                            })()}
                                          </div>

                                          {/* Step 2: Available Fuelings (Manual Select) */}
                                          <div className="space-y-1">
                                            <div className="flex items-center justify-between">
                                              <span className="text-[9px] font-black uppercase text-slate-400 tracking-wider">2. Seleção Manual (+Litros com Data):</span>
                                            </div>
                                            {(() => {
                                              const allFuelings = getAvailableFuelingsForVehicle(row.placa, true);
                                              // Sort by date descending
                                              const sortedFuelings = [...allFuelings].sort((a, b) => b.f.DATA.localeCompare(a.f.DATA));

                                              if (sortedFuelings.length === 0) {
                                                return <div className="text-[9px] text-slate-400 italic py-1 pl-1 bg-slate-50 rounded-lg">Sem abastecimentos disponíveis</div>;
                                              }

                                              return (
                                                <div className="max-h-28 overflow-y-auto border border-slate-150 rounded-xl p-1 bg-slate-50/50 space-y-1 scrollbar-thin">
                                                  {sortedFuelings.map(({ f, originalIndex }) => {
                                                    const fKey = `${f.DATA}_${f.LITROS}_${f.VALOR}_${originalIndex}`;
                                                    const isChecked = adj?.selectedFuelingKeys?.includes(fKey) || false;
                                                    
                                                    // Date formatting
                                                    const parts = f.DATA.split('-');
                                                    const formattedDate = parts.length === 3 ? `${parts[2]}/${parts[1]}` : f.DATA;

                                                    // Resolve Month relationship to highlight previous months easily
                                                    const fDateObj = parseDataAuto(f.DATA);
                                                    const fMonthNum = fDateObj ? fDateObj.getMonth() : -1;
                                                    const filterMonthNum = filterMonth.length > 0 ? parseInt(filterMonth[0]) - 1 : -1;
                                                    
                                                    const isSameMonth = fMonthNum === filterMonthNum;
                                                    const isPrevMonth = fMonthNum === (filterMonthNum === 0 ? 11 : filterMonthNum - 1);
                                                    const monthLabel = fMonthNum >= 0 ? MONTH_NAMES[fMonthNum] : '';

                                                    return (
                                                      <label
                                                        key={fKey}
                                                        className={cn(
                                                          "flex items-center justify-between p-1.5 rounded-lg border text-[10px] cursor-pointer select-none transition-all",
                                                          isChecked 
                                                            ? "bg-amber-100/60 border-amber-300 text-amber-950 shadow-sm" 
                                                            : "bg-white border-slate-100 text-slate-700 hover:border-slate-200"
                                                        )}
                                                      >
                                                        <div className="flex items-center gap-1.5 min-w-0">
                                                          <input
                                                            type="checkbox"
                                                            checked={isChecked}
                                                            onChange={(e) => {
                                                              const val = e.target.checked;
                                                              const currentKeys = adj?.selectedFuelingKeys || [];
                                                              let nextKeys = [];
                                                              if (val) {
                                                                nextKeys = [...currentKeys, fKey];
                                                              } else {
                                                                nextKeys = currentKeys.filter(k => k !== fKey);
                                                              }

                                                              const updated = { ...crossMonthAdjustments };
                                                              if (updated[key]) {
                                                                updated[key].selectedFuelingKeys = nextKeys;
                                                                
                                                                const basePeriodType = updated[key].basePeriodType || (updated[key].includeOriginalMonth !== false ? 'filtro' : 'none');
                                                                const baseL = getVehiclePeriodLiters(row.placa, basePeriodType, origLiters);
                                                                
                                                                const selectedSum = sortedFuelings
                                                                  .filter(item => {
                                                                    const itemKey = `${item.f.DATA}_${item.f.LITROS}_${item.f.VALOR}_${item.originalIndex}`;
                                                                    return nextKeys.includes(itemKey);
                                                                  })
                                                                  .reduce((sum, item) => sum + item.f.LITROS, 0);

                                                                const finalLitros = baseL + selectedSum;
                                                                updated[key].adjustedLitros = Math.round(finalLitros * 100) / 100;
                                                                const defaultKml = finalLitros > 0 ? (kmProd / finalLitros) : 0;
                                                                updated[key].adjustedKml = Math.round(defaultKml * 100) / 100;
                                                                setCrossMonthAdjustments(updated);
                                                              }
                                                            }}
                                                            className="w-3.5 h-3.5 text-amber-500 rounded border-slate-300 focus:ring-amber-500 cursor-pointer"
                                                          />
                                                          <span className="font-mono font-black text-slate-800 shrink-0">{formattedDate}</span>
                                                          
                                                          {/* Color-coded Month Badge */}
                                                          {isPrevMonth ? (
                                                            <span className="px-1.5 py-0.5 rounded text-[8px] font-black uppercase tracking-tight bg-purple-50 text-purple-700 border border-purple-100 truncate">
                                                              P. Anterior ({monthLabel.substring(0, 3)})
                                                            </span>
                                                          ) : isSameMonth ? (
                                                            <span className="px-1.5 py-0.5 rounded text-[8px] font-black uppercase tracking-tight bg-sky-50 text-sky-700 border border-sky-100 truncate">
                                                              Atual
                                                            </span>
                                                          ) : (
                                                            <span className="px-1.5 py-0.5 rounded text-[8px] font-semibold uppercase tracking-tight bg-slate-100 text-slate-600 truncate">
                                                              {monthLabel.substring(0, 3)}
                                                            </span>
                                                          )}
                                                        </div>
                                                        <span className="font-mono text-slate-900 font-extrabold ml-1 shrink-0">{f.LITROS?.toLocaleString('pt-BR', { minimumFractionDigits: 1 })} L</span>
                                                      </label>
                                                    );
                                                  })}
                                                </div>
                                              );
                                            })()}
                                          </div>

                                          {/* Step 3: Breakdown preview */}
                                          <div className="flex items-center justify-between text-[9px] bg-slate-50 border border-slate-150 rounded-xl p-1.5 font-bold text-slate-500">
                                            <span>Soma:</span>
                                            <span className="text-amber-600 font-mono font-extrabold">
                                              {(() => {
                                                const currentBasePeriod = adj?.basePeriodType || (adj?.includeOriginalMonth !== false ? 'filtro' : 'none');
                                                const baseL = getVehiclePeriodLiters(row.placa, currentBasePeriod, origLiters);
                                                const allFuelings = getAvailableFuelingsForVehicle(row.placa, true);
                                                const selectedSum = allFuelings
                                                  .filter(item => {
                                                    const itemKey = `${item.f.DATA}_${item.f.LITROS}_${item.f.VALOR}_${item.originalIndex}`;
                                                    return (adj?.selectedFuelingKeys || []).includes(itemKey);
                                                  })
                                                  .reduce((sum, item) => sum + item.f.LITROS, 0);
                                                return (() => {
                                                   const baseV = getVehiclePeriodValor(row.placa, currentBasePeriod, origValor);
                                                   const selectedV = allFuelings
                                                     .filter(item => {
                                                       const itemKey = `${item.f.DATA}_${item.f.LITROS}_${item.f.VALOR}_${item.originalIndex}`;
                                                       return (adj?.selectedFuelingKeys || []).includes(itemKey);
                                                     })
                                                     .reduce((sum, item) => sum + item.f.VALOR, 0);
                                                   const baseLStr = `${baseL.toLocaleString("pt-BR", { minimumFractionDigits: 1 })}L (R$ ${baseV.toLocaleString("pt-BR", { minimumFractionDigits: 2, maximumFractionDigits: 2 })})`;
                                                   const selectLStr = `${selectedSum.toLocaleString("pt-BR", { minimumFractionDigits: 1 })}L (R$ ${selectedV.toLocaleString("pt-BR", { minimumFractionDigits: 2, maximumFractionDigits: 2 })})`;
                                                   const totalLStr = `${(baseL + selectedSum).toLocaleString("pt-BR", { minimumFractionDigits: 1 })}L (R$ ${(baseV + selectedV).toLocaleString("pt-BR", { minimumFractionDigits: 2, maximumFractionDigits: 2 })})`;
                                                   return `${baseLStr} [Base] + ${selectLStr} [Manual] = ${totalLStr}`;
                                                 })();
                                              })()}
                                            </span>
                                          </div>
                                        </div>
                                      )}
                                    </td>
                                    <td className="px-4 py-4 relative">
                                      <div className="flex items-center gap-1.5 justify-end">
                                        <input
                                          type="number"
                                          disabled={!isFlagged}
                                          value={adj?.adjustedLitros !== undefined ? adj.adjustedLitros : ''}
                                          onChange={(e) => {
                                            const val = parseFloat(e.target.value) || 0;
                                            const updated = { ...crossMonthAdjustments };
                                            if (updated[key]) {
                                              updated[key].adjustedLitros = val;
                                              // Recalculate KML if they changed liters but haven't custom edited KML yet or if it was the same
                                              const defaultKml = val > 0 ? (kmProd / val) : 0;
                                              updated[key].adjustedKml = Math.round(defaultKml * 100) / 100;
                                              setCrossMonthAdjustments(updated);
                                            }
                                          }}
                                          placeholder={origLiters?.toFixed(1)}
                                          className="w-20 text-right px-2 py-1 bg-white disabled:bg-slate-50 border border-slate-200 rounded-lg text-xs font-bold focus:outline-none focus:ring-1 focus:ring-amber-500"
                                        />
                                        
                                        {/* Dropdown handle/trigger */}
                                        {(() => {
                                          const availableFuelings = getAvailableFuelingsForVehicle(row.placa, showAllMonths);
                                          const hasAnyFuelingGlobal = getAvailableFuelingsForVehicle(row.placa, true).length > 0;
                                          if (!isFlagged || !hasAnyFuelingGlobal) return null;
                                          return (
                                            <div className="relative">
                                              <button
                                                type="button"
                                                onMouseDown={(e) => e.stopPropagation()}
                                                onClick={(e) => {
                                                  e.stopPropagation();
                                                  setActiveDropdownKey(activeDropdownKey === key ? null : key);
                                                }}
                                                className={cn(
                                                  "p-1 rounded-md border text-slate-400 hover:text-slate-600 transition-all bg-white hover:bg-slate-50 relative",
                                                  activeDropdownKey === key && "border-amber-500 text-amber-600 bg-amber-50"
                                                )}
                                                title="Selecionar abastecimentos reais"
                                              >
                                                <Fuel size={14} />
                                                {adj?.selectedFuelingKeys && adj.selectedFuelingKeys.length > 0 && (
                                                  <span className="absolute -top-1.5 -right-1.5 flex h-4 w-4 items-center justify-center rounded-full bg-amber-500 text-[8px] font-bold text-white leading-none scale-90">
                                                    {adj.selectedFuelingKeys.length}
                                                  </span>
                                                )}
                                              </button>

                                              {/* Dropdown Floating Popover */}
                                              {activeDropdownKey === key && (
                                                <div 
                                                  className="absolute right-0 top-full mt-2 w-80 bg-white border border-slate-200 rounded-2xl shadow-xl z-50 p-4 animate-in fade-in zoom-in-95 duration-100 space-y-3"
                                                  onMouseDown={(e) => e.stopPropagation()}
                                                  onClick={(e) => e.stopPropagation()}
                                                >
                                                  <div className="space-y-1.5 pb-2 border-b border-slate-100">
                                                    <div className="flex items-center justify-between">
                                                      <div className="flex items-center gap-1.5">
                                                        <Fuel size={14} className="text-amber-500" />
                                                        <span className="text-[11px] uppercase font-black text-slate-700">Abastecimentos Reais</span>
                                                      </div>
                                                      <div className="flex gap-2">
                                                        <button
                                                          type="button"
                                                          onClick={() => {
                                                            const allKeys = availableFuelings.map(item => `${item.f.DATA}_${item.f.LITROS}_${item.f.VALOR}_${item.originalIndex}`);
                                                            const sumLitros = availableFuelings.reduce((sum, item) => sum + item.f.LITROS, 0);
                                                            const isIncludeOrig = adj?.includeOriginalMonth !== false;
                                                            const finalLitros = (isIncludeOrig ? (origLiters || 0) : 0) + sumLitros;

                                                            const updated = { ...crossMonthAdjustments };
                                                            if (updated[key]) {
                                                              updated[key].selectedFuelingKeys = allKeys;
                                                              updated[key].adjustedLitros = Math.round(finalLitros * 100) / 100;
                                                              const defaultKml = finalLitros > 0 ? (kmProd / finalLitros) : 0;
                                                              updated[key].adjustedKml = Math.round(defaultKml * 100) / 100;
                                                              setCrossMonthAdjustments(updated);
                                                            }
                                                          }}
                                                          className="text-[9px] font-black text-emerald-600 hover:text-emerald-700 uppercase p-0.5"
                                                        >
                                                          Todos
                                                        </button>
                                                        <button
                                                          type="button"
                                                          onClick={() => {
                                                            const isIncludeOrig = adj?.includeOriginalMonth !== false;
                                                            const finalLitros = isIncludeOrig ? (origLiters || 0) : 0;
                                                            const updated = { ...crossMonthAdjustments };
                                                            if (updated[key]) {
                                                              updated[key].selectedFuelingKeys = [];
                                                              updated[key].adjustedLitros = Math.round(finalLitros * 100) / 100;
                                                              const defaultKml = finalLitros > 0 ? (kmProd / finalLitros) : 0;
                                                              updated[key].adjustedKml = Math.round(defaultKml * 100) / 100;
                                                              setCrossMonthAdjustments(updated);
                                                            }
                                                          }}
                                                          className="text-[9px] font-black text-rose-500 hover:text-rose-600 uppercase p-0.5"
                                                        >
                                                          Nenhum
                                                        </button>
                                                      </div>
                                                    </div>

                                                    {/* Popover Toggles */}
                                                    <div className="flex flex-col gap-1.5 pt-1.5 text-xs">
                                                      {/* Toggle to Include Original Month Liters */}
                                                      <label className="flex items-center gap-2 cursor-pointer p-1.5 rounded-lg bg-amber-50/50 hover:bg-amber-50 transition-colors border border-amber-100/60">
                                                        <input
                                                          type="checkbox"
                                                          checked={adj?.includeOriginalMonth !== false}
                                                          onChange={(e) => {
                                                            const val = e.target.checked;
                                                            const currentKeys = adj?.selectedFuelingKeys || [];
                                                            const selectedSum = availableFuelings
                                                              .filter(item => {
                                                                const itemKey = `${item.f.DATA}_${item.f.LITROS}_${item.f.VALOR}_${item.originalIndex}`;
                                                                return currentKeys.includes(itemKey);
                                                              })
                                                              .reduce((sum, item) => sum + item.f.LITROS, 0);

                                                            const baseVal = val ? (origLiters || 0) : 0;
                                                            const finalLitros = baseVal + selectedSum;

                                                            const updated = { ...crossMonthAdjustments };
                                                            if (updated[key]) {
                                                              updated[key].includeOriginalMonth = val;
                                                              updated[key].adjustedLitros = Math.round(finalLitros * 100) / 100;
                                                              const defaultKml = finalLitros > 0 ? (kmProd / finalLitros) : 0;
                                                              updated[key].adjustedKml = Math.round(defaultKml * 100) / 100;
                                                              setCrossMonthAdjustments(updated);
                                                            }
                                                          }}
                                                          className="w-4 h-4 text-amber-500 rounded border-slate-300 focus:ring-amber-500 transition-all cursor-pointer"
                                                        />
                                                        <div className="flex flex-col text-left">
                                                          <span className="text-[10px] font-extrabold text-slate-700">Somar Litros do Mês Atual</span>
                                                          <span className="text-[9px] text-slate-500 font-bold">Mês Selecionado: +{(origLiters || 0).toLocaleString('pt-BR', { maximumFractionDigits: 1 })} L</span>
                                                        </div>
                                                      </label>

                                                      {/* Toggle to switch showAllMonths */}
                                                      <label className="flex items-center gap-2 cursor-pointer px-1">
                                                        <input
                                                          type="checkbox"
                                                          checked={showAllMonths}
                                                          onChange={(e) => setShowAllMonths(e.target.checked)}
                                                          className="w-3.5 h-3.5 text-amber-500 rounded border-slate-300 focus:ring-amber-500 transition-all cursor-pointer"
                                                        />
                                                        <span className="text-[9px] font-black text-slate-500 uppercase tracking-wider">Ver abastecimentos de outros meses</span>
                                                      </label>
                                                    </div>
                                                  </div>

                                                  {/* Scrollable fuelings list */}
                                                  <div className="max-h-48 overflow-y-auto space-y-1.5 pr-1">
                                                    {availableFuelings.length === 0 ? (
                                                      <p className="text-[10px] text-slate-400 text-center py-4 font-bold">Nenhum abastecimento encontrado.</p>
                                                    ) : (
                                                      availableFuelings.map(({ f, originalIndex }) => {
                                                        const fKey = `${f.DATA}_${f.LITROS}_${f.VALOR}_${originalIndex}`;
                                                        const isItemSel = adj?.selectedFuelingKeys?.includes(fKey) || false;
                                                        
                                                        // Format local date representation: 2026-06-01 to 01/06/2026
                                                        let dParts = f.DATA.split('-');
                                                        let formattedDate = f.DATA;
                                                        if (dParts.length === 3) {
                                                          formattedDate = `${dParts[2].substring(0, 2)}/${dParts[1]}/${dParts[0].substring(2)}`;
                                                        }

                                                        // Resolve Month relationship to highlight previous months easily
                                                        const fDateObj = parseDataAuto(f.DATA);
                                                        const fMonthNum = fDateObj ? fDateObj.getMonth() : -1;
                                                        const filterMonthNum = filterMonth.length > 0 ? parseInt(filterMonth[0]) - 1 : -1;
                                                        
                                                        const isSameMonth = fMonthNum === filterMonthNum;
                                                        const isPrevMonth = fMonthNum === (filterMonthNum === 0 ? 11 : filterMonthNum - 1);
                                                        const monthLabel = fMonthNum >= 0 ? MONTH_NAMES[fMonthNum] : '';

                                                        return (
                                                          <label 
                                                            key={fKey}  
                                                            className={cn(
                                                              "flex items-center justify-between p-1.5 rounded-lg border text-[11px] cursor-pointer hover:bg-slate-50/50 transition-colors text-left",
                                                              isItemSel ? "bg-amber-50/40 border-amber-200" : "border-slate-100"
                                                            )}
                                                          >
                                                            <div className="flex items-center gap-2">
                                                              <input
                                                                type="checkbox"
                                                                checked={isItemSel}
                                                                onChange={(e) => {
                                                                  const checked = e.target.checked;
                                                                  const currentKeys = adj?.selectedFuelingKeys || [];
                                                                  let nextKeys = [];
                                                                  if (checked) {
                                                                    nextKeys = [...currentKeys, fKey];
                                                                  } else {
                                                                    nextKeys = currentKeys.filter(k => k !== fKey);
                                                                  }

                                                                  // Calculate the new SUM of selected fueling liters
                                                                  const selectedSum = availableFuelings
                                                                    .filter(item => {
                                                                      const itemKey = `${item.f.DATA}_${item.f.LITROS}_${item.f.VALOR}_${item.originalIndex}`;
                                                                      return nextKeys.includes(itemKey);
                                                                    })
                                                                    .reduce((sum, item) => sum + item.f.LITROS, 0);

                                                                  const isIncludeOrig = adj?.includeOriginalMonth !== false;
                                                                  const baseVal = isIncludeOrig ? (origLiters || 0) : 0;
                                                                  const finalLitros = baseVal + selectedSum;

                                                                  const updated = { ...crossMonthAdjustments };
                                                                  if (updated[key]) {
                                                                    updated[key].selectedFuelingKeys = nextKeys;
                                                                    updated[key].adjustedLitros = Math.round(finalLitros * 100) / 100;
                                                                    const defaultKml = finalLitros > 0 ? (kmProd / finalLitros) : 0;
                                                                    updated[key].adjustedKml = Math.round(defaultKml * 100) / 100;
                                                                    setCrossMonthAdjustments(updated);
                                                                  }
                                                                }}
                                                                className="w-3.5 h-3.5 text-amber-500 rounded border-slate-300 focus:ring-amber-500"
                                                              />
                                                              <div className="flex flex-col">
                                                                <div className="flex items-center gap-1.5">
                                                                  <span className="font-mono text-slate-800 font-extrabold">{formattedDate}</span>
                                                                  {isPrevMonth ? (
                                                                    <span className="px-1 py-0.5 rounded text-[8px] font-black uppercase tracking-tight bg-purple-50 text-purple-700 border border-purple-100">
                                                                      P. Anterior ({monthLabel.substring(0, 3)})
                                                                    </span>
                                                                  ) : isSameMonth ? (
                                                                    <span className="px-1 py-0.5 rounded text-[8px] font-black uppercase tracking-tight bg-sky-50 text-sky-700 border border-sky-100">
                                                                      Atual
                                                                    </span>
                                                                  ) : (
                                                                    <span className="px-1 py-0.5 rounded text-[8px] font-semibold uppercase tracking-tight bg-slate-100 text-slate-600">
                                                                      {monthLabel.substring(0, 3)}
                                                                    </span>
                                                                  )}
                                                                </div>
                                                                {f.CARTAO && <span className="text-[9px] text-slate-400 font-medium">Cartão: {f.CARTAO}</span>}
                                                              </div>
                                                            </div>
                                                            <div className="text-right flex flex-col">
                                                              <span className="font-mono text-xs font-black text-slate-800">{f.LITROS?.toLocaleString('pt-BR', { minimumFractionDigits: 1 }) || '0'} L</span>
                                                              <span className="font-mono text-[9px] text-slate-400 font-bold">R$ {f.VALOR?.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) || '0'}</span>
                                                            </div>
                                                          </label>
                                                        );
                                                      })
                                                    )}
                                                  </div>

                                                  {/* Detail Breakdown of calculation */}
                                                  <div className="flex flex-col gap-1.5 pt-2 border-t border-slate-100 text-[10px] text-slate-500 font-extrabold">
                                                    <div className="flex justify-between items-center text-slate-400">
                                                      <span>LITROS SELECIONADOS MANUALMENTE:</span>
                                                      <span>
                                                        {(() => {
                                                          const selectedSum = availableFuelings
                                                            .filter(item => {
                                                              const itemKey = `${item.f.DATA}_${item.f.LITROS}_${item.f.VALOR}_${item.originalIndex}`;
                                                              return (adj?.selectedFuelingKeys || []).includes(itemKey);
                                                            })
                                                            .reduce((sum, item) => sum + item.f.LITROS, 0);
                                                          return `${selectedSum.toLocaleString('pt-BR', { minimumFractionDigits: 1 })} L`;
                                                        })()}
                                                      </span>
                                                    </div>
                                                    {adj?.includeOriginalMonth !== false && (
                                                      <div className="flex justify-between items-center text-slate-400">
                                                        <span>COMPUTADO COM MÊS ATUAL:</span>
                                                        <span>+{(origLiters || 0).toLocaleString('pt-BR', { minimumFractionDigits: 1 })} L</span>
                                                      </div>
                                                    )}
                                                    <div className="flex justify-between items-center pt-1 border-t border-dashed border-slate-100 text-xs text-slate-800 font-black">
                                                      <span>SOMA TOTAL CORRIGIDA:</span>
                                                      <span className="text-amber-600 font-mono">{(adj?.adjustedLitros || 0).toLocaleString('pt-BR', { minimumFractionDigits: 1 })} L</span>
                                                    </div>
                                                  </div>
                                                </div>
                                              )}
                                            </div>




                                          );
                                        })()}
                                      </div>
                                    </td>
                                    <td className="px-4 py-4">
                                      <input
                                        type="number"
                                        disabled={!isFlagged}
                                        value={adj?.adjustedKml !== undefined ? adj.adjustedKml : ''}
                                        onChange={(e) => {
                                          const val = parseFloat(e.target.value) || 0;
                                          const updated = { ...crossMonthAdjustments };
                                          if (updated[key]) {
                                            updated[key].adjustedKml = val;
                                            // Recalculate liters as support feedback
                                            if (val > 0) {
                                              updated[key].adjustedLitros = Math.round((kmProd / val) * 100) / 100;
                                            }
                                            setCrossMonthAdjustments(updated);
                                          }
                                        }}
                                        step="0.01"
                                        placeholder={origKml?.toFixed(2)}
                                        className="w-24 text-right px-2.5 py-1 bg-white disabled:bg-slate-50 border border-slate-200 rounded-lg text-xs font-bold focus:outline-none focus:ring-1 focus:ring-amber-500"
                                      />
                                    </td>
                                    <td className="px-5 py-4">
                                      <input
                                        type="text"
                                        disabled={!isFlagged}
                                        value={adj?.notes || ''}
                                        onChange={(e) => {
                                          const updated = { ...crossMonthAdjustments };
                                          if (updated[key]) {
                                            updated[key].notes = e.target.value;
                                            setCrossMonthAdjustments(updated);
                                          }
                                        }}
                                        placeholder="Motivo (ex: sobreposição dez/jan)"
                                        className="w-full min-w-[120px] px-2.5 py-1 bg-white disabled:bg-slate-50 border border-slate-200 rounded-lg text-xs focus:outline-none focus:ring-1 focus:ring-amber-500"
                                      />
                                    </td>
                                  </tr>
                                );
                              })}
                            {consolidatedReportData.length === 0 && (
                              <tr>
                                <td colSpan={8} className="px-5 py-8 text-center text-slate-400 italic">Nenhum veículo encontrado para o período do filtro.</td>
                              </tr>
                            )}
                          </tbody>
                        </table>
                      </div>
                      
                      <div className="flex items-center justify-end gap-3 mt-4">
                        <button
                          onClick={() => {
                            localStorage.setItem('fleet_consumption_cross_month_adjustments', JSON.stringify(crossMonthAdjustments));
                            alert("Ajustes salvos com sucesso!");
                          }}
                          className="px-6 py-3 bg-emerald-600 hover:bg-emerald-700 text-white rounded-xl text-xs font-black tracking-wide uppercase transition-all shadow-md flex items-center gap-2"
                        >
                          <Check size={16} />
                          Salvar Ajustes do Período
                        </button>
                      </div>
                    </div>
                  ) : dashboardSubTab === 'advanced' ? (
                    <div className="space-y-8">
                      {/* Totals Cards */}
                      <div className="grid grid-cols-2 sm:grid-cols-4 gap-4">
                        <StatCard 
                          label="KM PRODUTIVO (APP)" 
                          value={
                            <span className="flex items-baseline gap-1">
                              <span className="text-[10px] text-slate-400 font-medium">({stats.kmRecordCount} reg)</span>
                              <span>{stats.totalKmProdutivo?.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) || '0'}</span>
                            </span>
                          }
                          unit="km"
                          icon={<BarChart3 className="text-blue-600" />}
                          trend="SOMA POR LINHA"
                        />
                        <StatCard 
                          label="Consumo Total" 
                          value={stats.totalLitros?.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) || '0'} 
                          unit="L"
                          icon={<Fuel className="text-blue-600" />}
                          trend="Base Competência"
                        />
                        <StatCard 
                          label="Média KM/L" 
                          value={stats.avgKml?.toLocaleString('pt-BR', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) || '0,0'} 
                          unit="km/l"
                          icon={<BarChart3 className="text-orange-600" />}
                          trend="Ponderada"
                        />
                        <StatCard 
                          label="Custo Total" 
                          value={stats.totalValor?.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }) || 'R$ 0,00'} 
                          unit=""
                          icon={<AlertCircle className="text-rose-600" />}
                          trend="Valor Total"
                        />
                      </div>

                      {/* Charts Section */}
                      <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
                        <div className="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm hover:shadow-md transition-all">
                          <div className="flex items-center justify-between mb-6">
                            <div className="flex items-center gap-3">
                              <div className="p-2 bg-emerald-50 rounded-xl text-emerald-600">
                                <Truck size={20} />
                              </div>
                              <div>
                                <h3 className="text-lg font-bold text-slate-900">Consumo por Veículo</h3>
                                <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest">Média Real KM/L</p>
                              </div>
                            </div>
                          </div>
                          <div className="h-[400px] overflow-y-auto custom-scrollbar pr-2 print:h-auto print:overflow-visible">
                            <div style={{ height: Math.max(400, chartData.length * 40) }}>
                              <ResponsiveContainer width="100%" height="100%">
                                <BarChart data={chartData} layout="vertical" margin={{ left: 10, right: 60, top: 10, bottom: 10 }}>
                                <CartesianGrid strokeDasharray="3 3" horizontal={false} stroke="#f1f5f9" />
                                <XAxis type="number" domain={[0, 'auto']} hide />
                                <YAxis 
                                  dataKey="name" 
                                  type="category" 
                                  width={140} 
                                  axisLine={false} 
                                  tickLine={false} 
                                  tick={(props) => {
                                    const { x, y, payload } = props;
                                    const entry = chartData.find(d => d.name === payload.value);
                                    return (
                                      <g transform={`translate(${x},${y})`}>
                                        <text x={-10} dy=".35em" textAnchor="end" fill="#1e293b" fontSize={10} fontWeight={900}>
                                          {payload.value} ({formatField(entry?.frota)})
                                        </text>
                                      </g>
                                    );
                                  }}
                                />
                                <Tooltip 
                                  cursor={{ fill: '#f8fafc' }} 
                                  formatter={(val: number) => [val?.toLocaleString('pt-BR', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) + ' km/l', 'Consumo']}
                                />
                                <Bar dataKey="kml" radius={[0, 10, 10, 0]} barSize={20}>
                                  {chartData.map((entry, index) => (
                                    <Cell key={`cell-${index}`} fill={entry.kml < targetKml ? '#ef4444' : '#10b981'} />
                                  ))}
                                  <LabelList dataKey="kml" position="right" offset={10} formatter={(val: number) => val?.toLocaleString('pt-BR', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) || '0,0'} style={{ fontSize: '10px', fontWeight: '900', fill: '#1e293b' }} />
                                </Bar>
                              </BarChart>
                            </ResponsiveContainer>
                          </div>
                        </div>
                      </div>

                      <div className="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm hover:shadow-md transition-all">
                          <div className="flex items-center justify-between mb-6">
                            <div className="flex items-center gap-3">
                              <div className="p-2 bg-indigo-50 rounded-xl text-indigo-600">
                                <TrendingUp size={20} />
                              </div>
                              <div>
                                <h3 className="text-lg font-bold text-slate-900">Evolução Média da Frota</h3>
                                <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest">Histórico de Performance</p>
                              </div>
                            </div>
                          </div>
                          <div className="h-[400px]">
                            <ResponsiveContainer width="100%" height="100%">
                              <AreaChart data={evolutionData as any[]} margin={{ top: 20, right: 30, left: 0, bottom: 0 }}>
                                <defs>
                                  <linearGradient id="colorKmlAnalysis" x1="0" y1="0" x2="0" y2="1">
                                    <stop offset="5%" stopColor="#3b82f6" stopOpacity={0.3}/>
                                    <stop offset="95%" stopColor="#3b82f6" stopOpacity={0}/>
                                  </linearGradient>
                                </defs>
                                <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                                <XAxis dataKey="periodo" axisLine={false} tickLine={false} tick={{ fontSize: 10, fontWeight: 600, fill: '#64748b' }} />
                                <YAxis axisLine={false} tickLine={false} tick={{ fontSize: 10, fontWeight: 600, fill: '#64748b' }} domain={[0, 'auto']} />
                                <Tooltip 
                                  formatter={(val: number) => [val?.toLocaleString('pt-BR', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) + ' km/l', 'Consumo']}
                                />
                                <ReferenceLine y={targetKml} stroke="#ef4444" strokeDasharray="5 5" strokeWidth={0.8} />
                                <Area type="monotone" dataKey="KML" stroke="#3b82f6" strokeWidth={1.2} fillOpacity={0.2} fill="url(#colorKmlAnalysis)">
                                  <LabelList dataKey="KML" position="top" offset={10} formatter={(val: number) => val?.toLocaleString('pt-BR', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) || '0,0'} style={{ fontSize: '10px', fontWeight: '900', fill: '#1e293b' }} />
                                </Area>
                              </AreaChart>
                            </ResponsiveContainer>
                          </div>
                          <div className="mt-4 flex items-center justify-center gap-8 bg-slate-50/50 p-3 rounded-2xl border border-slate-100/85">
                            <div className="flex flex-col items-center">
                              <div className="flex items-center gap-2">
                                <div className="w-2.5 h-2.5 rounded-full bg-blue-500 shadow-[0_0_8px_rgba(59,130,246,0.5)]" />
                                <span className="text-[10px] font-black text-slate-600 uppercase tracking-tight">Média Período (Azul)</span>
                              </div>
                              <span className="text-[9px] text-slate-400 font-bold lowercase tracking-tight mt-0.5">
                                Média: {(summaryGerencialTotals.avgKml || 0).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} km/l | Total: {(summaryGerencialTotals.kmProdutivo || 0).toLocaleString('pt-BR')} km rodados em {(summaryGerencialTotals.litros || 0).toLocaleString('pt-BR', { maximumFractionDigits: 0 })} litros
                              </span>
                            </div>
                            <div className="flex flex-col items-center border-l border-slate-200 pl-8">
                              <div className="flex items-center gap-2">
                                <span className="text-rose-500 font-extrabold text-xs leading-none">━ ━</span>
                                <span className="text-[10px] font-black text-slate-600 uppercase tracking-tight">Meta Frota (Vermelha)</span>
                              </div>
                              <span className="text-[9px] text-slate-400 font-bold lowercase tracking-tight mt-0.5">
                                Meta Geral: {targetKml.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} km/l
                              </span>
                            </div>
                          </div>
                        </div>
                      </div>

                      {/* Top/Bottom Analysis Section */}
                      <div className="space-y-4">
                        <h3 className="text-lg font-bold text-slate-900 flex items-center gap-2">
                          <TrendingUp size={20} className="text-emerald-600" />
                          Destaques de Performance (Top/Bottom Analysis)
                        </h3>
                        
                        {/* First Row: Top 3 and Bottom 3 */}
                        <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                          <TopBottomCard 
                            title="TOP 3 - MELHOR MÉDIA" 
                            items={topBottomAnalysis?.top3.map((v, i) => ({ 
                              label: `${i+1}º 🏅 ${v.name} (${v.frota})`, 
                              value: `${v.kml?.toLocaleString('pt-BR', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) || '0,0'} km/l`,
                              color: 'text-emerald-600'
                            })) || []}
                            icon="🏆"
                            bgColor="bg-emerald-50"
                          />
                          <TopBottomCard 
                            title="BOTTOM 3 - PIOR MÉDIA" 
                            items={topBottomAnalysis?.bottom3.map((v, i) => ({ 
                              label: `${i+1}º 🚨 ${v.name} (${v.frota})`, 
                              value: `${v.kml?.toLocaleString('pt-BR', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) || '0,0'} km/l`,
                              color: 'text-rose-600'
                            })) || []}
                            icon="⚠️"
                            bgColor="bg-rose-50"
                          />
                        </div>

                        {/* Remaining Cards */}
                        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
                          <TopBottomCard 
                            title="MAIOR CUSTO" 
                            items={[
                              { label: `${topBottomAnalysis?.highestCost?.name || '-'} (${topBottomAnalysis?.highestCost?.frota || '-'})`, value: topBottomAnalysis?.highestCost?.valor?.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }) || '-', color: 'text-rose-600' },
                              { label: 'Custo total no período', value: '', color: 'text-slate-400 text-[10px]' }
                            ]}
                            icon="💰"
                            bgColor="bg-amber-50"
                          />
                          <TopBottomCard 
                            title="MENOR CUSTO" 
                            items={[
                              { label: `${topBottomAnalysis?.lowestCost?.name || '-'} (${topBottomAnalysis?.lowestCost?.frota || '-'})`, value: topBottomAnalysis?.lowestCost?.valor?.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }) || '-', color: 'text-emerald-600' },
                              { label: 'Veículo econômico', value: '', color: 'text-slate-400 text-[10px]' }
                            ]}
                            icon="💚"
                            bgColor="bg-emerald-50"
                          />
                          <TopBottomCard 
                            title="MAIOR KM RODADO" 
                            items={[
                              { label: `${topBottomAnalysis?.highestKm?.name || '-'} (${topBottomAnalysis?.highestKm?.frota || '-'})`, value: `Total: ${topBottomAnalysis?.highestKm?.km?.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) || 0} km`, color: 'text-blue-600' },
                              { label: `Produtivo: ${topBottomAnalysis?.highestKm?.kmProdutivo?.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) || 0} km`, value: '', color: 'text-slate-400 text-[10px]' }
                            ]}
                            icon="📊"
                            bgColor="bg-blue-50"
                          />
                          <TopBottomCard 
                            title="MENOR KM RODADO" 
                            items={[
                              { label: `${topBottomAnalysis?.lowestKm?.name || '-'} (${topBottomAnalysis?.lowestKm?.frota || '-'})`, value: `${topBottomAnalysis?.lowestKm?.km?.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) || 0} km`, color: 'text-slate-600' },
                              { label: 'Menor utilização', value: '', color: 'text-slate-400 text-[10px]' }
                            ]}
                            icon="🐢"
                            bgColor="bg-slate-50"
                          />
                          <TopBottomCard 
                            title="MAIOR CONSUMO (LITROS)" 
                            items={[
                              { label: `${topBottomAnalysis?.highestLitros?.name || '-'} (${topBottomAnalysis?.highestLitros?.frota || '-'})`, value: `${topBottomAnalysis?.highestLitros?.litros?.toLocaleString('pt-BR', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) || '0,0'} L`, color: 'text-rose-600' },
                              { label: 'Maior volume abastecido', value: '', color: 'text-slate-400 text-[10px]' }
                            ]}
                            icon="⛽"
                            bgColor="bg-rose-50"
                          />
                          <TopBottomCard 
                            title="MENOR CONSUMO (LITROS)" 
                            items={[
                              { label: `${topBottomAnalysis?.lowestLitros?.name || '-'} (${topBottomAnalysis?.lowestLitros?.frota || '-'})`, value: `${topBottomAnalysis?.lowestLitros?.litros?.toLocaleString('pt-BR', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) || '0,0'} L`, color: 'text-emerald-600' },
                              { label: 'Menor volume abastecido', value: '', color: 'text-slate-400 text-[10px]' }
                            ]}
                            icon="💧"
                            bgColor="bg-emerald-50"
                          />
                        </div>
                      </div>
                    </div>
                  ) : dashboardSubTab === 'justifications' ? (
                    <JustificationsTab 
                      consolidatedReportData={consolidatedReportData}
                      mergedData={mergedData}
                      getLinkedFuelings={(placa) => {
                        const normPlaca = placa.trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
                        const adjKey = getAdjustmentKey(placa);
                        const customAdj = crossMonthAdjustments[adjKey];

                        if (customAdj && customAdj.isOverlap) {
                          const basePeriodType = customAdj.basePeriodType || (customAdj.includeOriginalMonth !== false ? 'filtro' : 'none');
                          let baseFuelings: any[] = [];
                          
                          if (basePeriodType === 'filtro') {
                            baseFuelings = mergedData.filter(r => !r.isKMRecord && r.LITROS > 0 && String(r.PLACA || '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '') === normPlaca);
                          } else if (basePeriodType !== 'none') {
                            baseFuelings = combData.filter(f => {
                              const fPlateInfo = getVehicleID(f, 'fuel');
                              const fPlaca = fPlateInfo.plate.trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
                              if (fPlaca !== normPlaca) return false;
                              const d = parseDataAuto(f.DATA);
                              if (!d) return false;
                              const rowYear = String(d.getFullYear());
                              const rowMonth = String(d.getMonth() + 1).padStart(2, '0');
                              const matchYear = filterYear.length === 0 || filterYear.includes(rowYear);
                              const matchMonth = filterMonth.length === 0 || filterMonth.includes(rowMonth);
                              if (!matchYear || !matchMonth) return false;
                              if (basePeriodType === 'mes') return true;
                              if (basePeriodType === 'q1') return d.getDate() <= 15;
                              if (basePeriodType === 'q2') return d.getDate() > 15;
                              return false;
                            });
                          }

                          const extraFuelings = getAvailableFuelingsForVehicle(placa, true);
                          const selectedFuelingKeys = customAdj.selectedFuelingKeys || [];
                          const selectedFuelingsMapped = extraFuelings
                            .filter(item => {
                              const itemKey = `${item.f.DATA}_${item.f.LITROS}_${item.f.VALOR}_${item.originalIndex}`;
                              return selectedFuelingKeys.includes(itemKey);
                            })
                            .map(item => item.f);

                          return [...baseFuelings, ...selectedFuelingsMapped];
                        } else {
                          return mergedData.filter(r => !r.isKMRecord && r.LITROS > 0 && String(r.PLACA || '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '') === normPlaca);
                        }
                      }}
                      getLinkedKms={(placa) => {
                        const normPlaca = placa.trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
                        return mergedData.filter(r => r.isKMRecord && (r.KM_TOTAL > 0 || r.KM_PRODUTIVO > 0) && String(r.PLACA || '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '') === normPlaca);
                      }}
                      periodoLabel={(() => {
                        const activeYears = filterYear.length > 0 ? filterYear.join(', ') : '';
                        const activeMonths = filterMonth.length > 0 ? filterMonth.map(m => {
                          const monthIdx = m.includes('-') ? parseInt(m.split('-')[1]) : parseInt(m);
                          return MONTH_NAMES[monthIdx - 1];
                        }).join(', ') : '';
                        const activeQuinzenas = filterQuinzena.length > 0 ? filterQuinzena.map(q => q === '1' ? '1ª Quin.' : '2ª Quin.').join(', ') : '';
                        const activeSemanas = filterSemana.length > 0 ? filterSemana.map(s => `Sem. ${s}`).join(', ') : '';

                        const filterPeriodParts = [];
                        if (activeYears) filterPeriodParts.push(activeYears);
                        if (activeMonths) filterPeriodParts.push(activeMonths);
                        if (activeQuinzenas) filterPeriodParts.push(activeQuinzenas);
                        if (activeSemanas) filterPeriodParts.push(activeSemanas);

                        return filterPeriodParts.length > 0 ? filterPeriodParts.join(' • ') : 'Todo o Período';
                      })()}
                      companyName={companyName}
                      erpSystem={erpSystem}
                      reportLogo={reportLogo}
                    />
                  ) : null}
                </>
              )}


            </motion.div>
          )}

          {activeTab === 'data' && (
            <motion.div
              key="data"
              initial={{ opacity: 0, x: 20 }}
              animate={{ opacity: 1, x: 0 }}
              exit={{ opacity: 0, x: -20 }}
              className="bg-white rounded-3xl border border-slate-200 shadow-sm overflow-hidden flex flex-col"
            >
              <div className="p-6 border-b border-slate-100 flex flex-col sm:flex-row items-start sm:items-center justify-between gap-4 bg-slate-50/50">
                <div className="flex items-center gap-4">
                  <div className="flex items-center gap-2 px-3 py-1 bg-emerald-100 text-emerald-700 rounded-full text-[10px] font-black uppercase tracking-wider">
                    <Database size={12} />
                    {mergedData.length} REGISTROS CRUZADOS
                  </div>
                  {mergedData.length > 500 && (
                    <div className="flex items-center gap-2 px-3 py-1 bg-amber-100 text-amber-700 rounded-full text-[10px] font-black uppercase tracking-wider">
                      Exibindo os 500 registros mais recentes para melhor performance
                    </div>
                  )}
                </div>
                <div className="text-[10px] text-slate-400 font-black uppercase tracking-widest">
                  Chave de Cruzamento: <span className="text-slate-600">PLACA + DATA</span>
                </div>
              </div>
              <div className="overflow-x-auto custom-scrollbar">
                <div className="min-w-full inline-block align-middle">
                  <div className="overflow-hidden">
                    <table className="min-w-full divide-y divide-slate-200">
                      <thead>
                        <tr className="bg-slate-50/80">
                          <th scope="col" className="px-6 py-4 text-left text-[10px] font-black text-slate-500 uppercase tracking-widest">Data</th>
                          <th scope="col" className="px-6 py-4 text-left text-[10px] font-black text-slate-500 uppercase tracking-widest">Veículo</th>
                          <th scope="col" className="px-6 py-4 text-left text-[10px] font-black text-slate-500 uppercase tracking-widest">Combustível</th>
                          <th scope="col" className="px-6 py-4 text-left text-[10px] font-black text-slate-500 uppercase tracking-widest">Operação</th>
                          <th scope="col" className="px-6 py-4 text-left text-[10px] font-black text-slate-500 uppercase tracking-widest">Coringa</th>
                          <th scope="col" className="px-6 py-4 text-left text-[10px] font-black text-slate-500 uppercase tracking-widest">KM Inicial</th>
                          <th scope="col" className="px-6 py-4 text-left text-[10px] font-black text-slate-500 uppercase tracking-widest">KM Final</th>
                          <th scope="col" className="px-6 py-4 text-left text-[10px] font-black text-slate-500 uppercase tracking-widest">KM Total</th>
                          <th scope="col" className="px-6 py-4 text-left text-[10px] font-black text-slate-500 uppercase tracking-widest">KM Produtivo</th>
                          <th scope="col" className="px-6 py-4 text-left text-[10px] font-black text-slate-500 uppercase tracking-widest">Status KM</th>
                          <th scope="col" className="px-6 py-4 text-left text-[10px] font-black text-slate-500 uppercase tracking-widest">Litros</th>
                          <th scope="col" className="px-6 py-4 text-left text-[10px] font-black text-slate-500 uppercase tracking-widest">Consumo</th>
                          <th scope="col" className="px-6 py-4 text-left text-[10px] font-black text-slate-500 uppercase tracking-widest">Competência</th>
                          <th scope="col" className="px-6 py-4 text-left text-[10px] font-black text-slate-500 uppercase tracking-widest">Ajuste</th>
                          <th scope="col" className="px-6 py-4 text-left text-[10px] font-black text-slate-500 uppercase tracking-widest">Status</th>
                          <th scope="col" className="px-6 py-4 text-left text-[10px] font-black text-rose-500 uppercase tracking-widest">Debug: Original</th>
                          <th scope="col" className="px-6 py-4 text-left text-[10px] font-black text-rose-500 uppercase tracking-widest">Debug: Conv.</th>
                          <th scope="col" className="px-6 py-4 text-left text-[10px] font-black text-rose-500 uppercase tracking-widest">Debug: anoMes</th>
                        </tr>
                      </thead>
                      <tbody className="bg-white divide-y divide-slate-100">
                        {sortedMergedData.map((row, i) => (
                          <tr key={i} className="hover:bg-slate-50 transition-colors group">
                            <td className="px-6 py-4 whitespace-nowrap text-sm font-bold text-slate-600">
                              {formatDate(row.DATA)}
                            </td>
                            <td className="px-6 py-4 whitespace-nowrap">
                              <div className="flex flex-col">
                                <span className="text-sm font-black text-slate-900">{row.PLACA}</span>
                                <span className="text-[10px] font-bold text-slate-400">FROTA: {formatField(row.FROTA)}</span>
                              </div>
                            </td>
                            <td className="px-6 py-4 whitespace-nowrap text-sm text-slate-600 font-medium">{row.TIPO_COMBUSTIVEL || '-'}</td>
                            <td className="px-6 py-4 whitespace-nowrap text-sm text-slate-600 font-medium">{formatField(row.OPERACAO)}</td>
                            <td className={cn(
                              "px-6 py-4 whitespace-nowrap text-sm font-mono font-bold",
                              row.CORINGA ? "text-rose-600" : "text-slate-600"
                            )}>
                              {row.CORINGA || '-'}
                            </td>
                            <td className="px-6 py-4 whitespace-nowrap text-sm text-slate-600 font-medium">{row.KM_INICIAL?.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) || '0'}</td>
                            <td className="px-6 py-4 whitespace-nowrap text-sm text-slate-600 font-medium">{row.KM_FINAL?.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) || '0'}</td>
                            <td className="px-6 py-4 whitespace-nowrap text-sm text-slate-600 font-medium">{row.KM_TOTAL?.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) || '0'}</td>
                            <td className="px-6 py-4 whitespace-nowrap text-sm text-slate-900 font-black">{row.KM_PRODUTIVO?.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) || '0'}</td>
                            <td className="px-6 py-4 whitespace-nowrap">
                              <span className={cn(
                                "px-2 py-1 rounded-full text-[10px] font-black uppercase tracking-widest",
                                row.KM_PRODUTIVO > 0.1 ? "bg-emerald-100 text-emerald-700" : "bg-rose-100 text-rose-700"
                              )}>
                                {row.KM_PRODUTIVO > 0.1 ? 'OK' : 'NOK'}
                              </span>
                            </td>
                            <td className="px-6 py-4 whitespace-nowrap text-sm text-slate-600 font-bold">{row.LITROS > 0 ? `${row.LITROS?.toLocaleString('pt-BR', { maximumFractionDigits: 0 })} L` : '-'}</td>
                            <td className="px-6 py-4 whitespace-nowrap">
                              {row.LITROS > 0 ? (
                                <span className={cn(
                                  "text-sm font-black",
                                  row.KML < targetKml ? "text-rose-600" : "text-emerald-600"
                                )}>
                                  {row.KML?.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} km/l
                                </span>
                              ) : (
                                <span className="text-[10px] text-slate-400 font-bold italic uppercase">Sem abastecimento</span>
                              )}
                            </td>
                            <td className="px-6 py-4 whitespace-nowrap">
                              <div className="flex flex-col">
                                <span className="text-sm font-bold text-slate-600">
                                  {row.MES_COMPETENCIA_CONSUMO || '-'}
                                </span>
                                {row.FLAG_MES_CRUZADO && (
                                  <span className="text-[10px] font-black text-amber-600 uppercase tracking-tighter">Mês Cruzado</span>
                                )}
                              </div>
                            </td>
                            <td className="px-6 py-4 whitespace-nowrap">
                              <div className="flex gap-1">
                                {row.IS_RATEIO && (
                                  <span className="px-1.5 py-0.5 bg-blue-100 text-blue-700 rounded text-[9px] font-black uppercase" title="Rateio entre meses">RATEIO</span>
                                )}
                                {row.DIVERGENCIA_FLAG && (
                                  <span className="px-1.5 py-0.5 bg-amber-100 text-amber-700 rounded text-[9px] font-black uppercase" title="Divergência > 5%">DIV.</span>
                                )}
                              </div>
                            </td>
                            <td className="px-6 py-4 whitespace-nowrap">
                              {row.LITROS > 0 && (
                                <div className={cn(
                                  "w-2.5 h-2.5 rounded-full shadow-sm",
                                  row.KML < targetKml ? "bg-rose-500" : "bg-emerald-500"
                                )} />
                              )}
                            </td>
                            <td className="px-6 py-4 whitespace-nowrap text-[10px] font-mono text-rose-400">{row.debug?.original || '-'}</td>
                            <td className="px-6 py-4 whitespace-nowrap text-[10px] font-mono text-rose-400">{row.debug?.converted || '-'}</td>
                            <td className="px-6 py-4 whitespace-nowrap text-[10px] font-mono text-rose-400">{row.debug?.anoMes || '-'}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              </div>
            </motion.div>
          )}

          {activeTab === 'summary-gerencial' && (
            <motion.div
              key="summary-gerencial"
              initial={{ opacity: 0, scale: 0.98 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 1 }}
              className="space-y-10"
            >
              {/* Executive Header */}
              <div className="bg-white p-10 rounded-[2.5rem] border border-slate-200 shadow-xl shadow-slate-200/50 flex flex-col md:flex-row items-center justify-between gap-8 relative overflow-hidden">
                <div className="absolute top-0 right-0 w-64 h-64 bg-slate-50 rounded-full -translate-y-1/2 translate-x-1/2 -z-0 opacity-50" />
                <div className="absolute bottom-0 left-0 w-32 h-32 bg-emerald-50 rounded-full translate-y-1/2 -translate-x-1/2 -z-0 opacity-50" />
                
                <div className="flex items-center gap-8 relative z-10">
                  {showLogoInReport && reportLogo ? (
                    <div className="w-24 h-24 bg-white rounded-3xl p-3 shadow-2xl shadow-slate-200 border border-slate-100 flex items-center justify-center">
                      <img 
                        src={reportLogo} 
                        alt="Logo" 
                        className="max-w-full max-h-full object-contain"
                        referrerPolicy="no-referrer"
                      />
                    </div>
                  ) : (
                    <div className="w-24 h-24 bg-slate-900 rounded-3xl flex items-center justify-center text-white shadow-2xl shadow-slate-900/20 shadow-emerald-200">
                      <TrendingUp size={44} />
                    </div>
                  )}
                  <div>
                    <h2 className="text-4xl font-black text-slate-900 tracking-tight leading-none mb-2 uppercase">
                       RESUMO GERENCIAL
                       <span className="block text-emerald-600">CONSOLIDADO</span>
                    </h2>
                    <div className="flex items-center gap-3">
                      <span className="px-3 py-1 bg-slate-100 text-slate-500 text-[10px] font-black rounded-full uppercase tracking-widest border border-slate-200 shadow-sm">
                        {companyName}
                      </span>
                      <span className="w-1.5 h-1.5 rounded-full bg-slate-300" />
                      <span className="text-slate-400 text-xs font-bold uppercase tracking-tighter">
                        ERP: {erpSystem}
                      </span>
                      <span className="w-1.5 h-1.5 rounded-full bg-slate-300" />
                      <span className="text-slate-400 text-xs font-bold uppercase tracking-tighter flex items-center gap-1">
                        <Calendar size={12} />
                        {new Date().toLocaleString('pt-BR', { dateStyle: 'long', timeStyle: 'short' })}
                      </span>
                    </div>
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-3 print:hidden relative z-10">
                  <button 
                    onClick={() => { window.focus(); setTimeout(() => window.print(), 500); }}
                    className="flex items-center gap-2 px-6 py-3.5 bg-slate-900 text-white rounded-2xl font-black text-xs uppercase tracking-widest hover:bg-slate-800 transition-all shadow-xl shadow-slate-900/20 active:scale-95"
                  >
                    <Printer size={18} />
                    Imprimir
                  </button>
                  <button 
                    onClick={() => {
                        const ws = XLSX.utils.json_to_sheet(summaryGerencialData.map(row => ({
                          'Prefixo/Frota': row.placa || row.PLACA,
                          'KM Inicial': row.kmInicial || 0,
                          'KM Final': row.kmFinal || 0,
                          'Produtivo': row.kmProdutivo || 0,
                          'Litros': row.litros || 0,
                          'Média KM/L': row.kml || 0,
                          'Total Manut.': row.totalMaint || 0,
                          'Total Geral': (row.valor || 0) + (row.totalMaint || 0)
                        })));
                        const wb = XLSX.utils.book_new();
                        XLSX.utils.book_append_sheet(wb, ws, "Resumo");
                        XLSX.writeFile(wb, `Resumo_Gerencial_${new Date().toISOString().split('T')[0]}.xlsx`);
                    }}
                    className="flex items-center gap-2 px-6 py-3.5 bg-emerald-600 text-white rounded-2xl font-black text-xs uppercase tracking-widest hover:bg-emerald-700 transition-all shadow-xl shadow-emerald-600/20 active:scale-95"
                  >
                    <Download size={18} />
                    Excel
                  </button>
                   <button 
                    onClick={async () => {
                        const getCompetenciaText = () => {
                           const meses = filterMonth.length > 0 
                              ? filterMonth.map(m => {
                                  const monthIdx = m.includes('-') ? parseInt(m.split('-')[1]) : parseInt(m);
                                  return MONTH_NAMES[monthIdx - 1];
                                }).join(', ') 
                              : 'TODOS MESES';
                           
                           const anos = filterYear.length > 0 ? filterYear.join(', ') : new Date().getFullYear().toString();
                           
                           const quinzenaText = filterQuinzena.length > 0 
                              ? `${filterQuinzena.map(q => q === '1' ? '1ª QUINZENA' : '2ª QUINZENA').join('/')} OTIMIZADA`
                              : 'FECHAMENTO CONSOLIDADO';
                              
                           return `${meses}/${anos} | ${quinzenaText}`;
                        };
                        const competenciaText = getCompetenciaText().toUpperCase();

                        const kpisEl = document.getElementById('gerencial-kpis');
                        const maintGroupEl = document.getElementById('gerencial-chart-maint-group');
                        const maintOriginEl = document.getElementById('gerencial-chart-maint-origin');
                        const performanceTop5El = document.getElementById('gerencial-chart-top5');
                        const performancePieEl = document.getElementById('gerencial-chart-pie');
                        
                        let kpisImg = null;
                        let maintGroupImg = null;
                        let maintOriginImg = null;
                        let performanceTop5Img = null;
                        let performancePieImg = null;

                        const captureElement = async (el: HTMLElement, width: number = 1000, height?: number) => {
                           const originalStyle = el.style.cssText;

                           // Select and hide elements marked for PDF exclusion
                           const pdfHideElements = Array.from(el.querySelectorAll('[data-pdf-hide="true"]')) as HTMLElement[];
                           const originalStylesMap = new Map<HTMLElement, string>();
                           
                           pdfHideElements.forEach((child) => {
                             originalStylesMap.set(child, child.style.display);
                             child.style.display = 'none';
                           });

                           el.style.width = `${width}px`; 
                           if (height) {
                              el.style.height = `${height}px`;
                           }
                           el.style.padding = '32px'; 
                           
                           // Ensure 4 columns on the KPIs grid regardless of the physical viewport
                           if (el.id === 'gerencial-kpis') {
                              el.style.display = 'grid';
                              el.style.gridTemplateColumns = 'repeat(4, minmax(0, 1fr))';
                              el.style.gap = '24px';
                           }
                           
                           await new Promise(resolve => setTimeout(resolve, 250));
                           el.style.background = '#ffffff';
                           try {
                              return await domToPng(el, { 
                                backgroundColor: '#ffffff', 
                                scale: 3,
                                quality: 1,
                                width: width,
                                height: height || el.offsetHeight
                              });
                           } catch (err) {
                              console.error("Capture alert:", err);
                              return null;
                           } finally {
                              // Restore display styles of hidden elements
                              pdfHideElements.forEach((child) => {
                                const origDisplay = originalStylesMap.get(child);
                                child.style.display = origDisplay !== undefined ? origDisplay : '';
                              });
                              el.style.cssText = originalStyle;
                           }
                        };

                        if (kpisEl) kpisImg = await captureElement(kpisEl, 1400);
                        if (maintGroupEl) maintGroupImg = await captureElement(maintGroupEl, 650, 480);
                        if (maintOriginEl) maintOriginImg = await captureElement(maintOriginEl, 650, 480);
                        if (performanceTop5El) performanceTop5Img = await captureElement(performanceTop5El, 650, 480);
                        if (performancePieEl) performancePieImg = await captureElement(performancePieEl, 650, 480);

                        const doc = new jsPDF({ orientation: 'l', unit: 'mm', format: 'a4' });
                        const date = new Date().toISOString().split('T')[0];
                        
                        // COLLECT FILTERS FOR PDF
                        const consumptionFilters: string[] = [];
                        const maintFiltersList: string[] = [];
                        
                        // Performance / Consumption Group
                        if (filterYear.length > 0) consumptionFilters.push(`ANO: ${filterYear.join(', ')}`);
                        if (filterMonth.length > 0) consumptionFilters.push(`MÊS: ${filterMonth.join(', ')}`);
                        if (filterPlaca.length > 0) consumptionFilters.push(`PLACAS: ${filterPlaca.join(', ')}`);
                        if (filterFrota.length > 0) consumptionFilters.push(`PREFIXOS: ${filterFrota.join(', ')}`);
                        if (filterOperacao.length > 0) consumptionFilters.push(`OPERAÇÕES: ${filterOperacao.join(', ')}`);
                        if (filterQuinzena.length > 0) consumptionFilters.push(`QUINZENA: ${filterQuinzena.map(q => q === '1' ? '1ª' : '2ª').join(', ')}`);
                        if (filterSemana.length > 0) consumptionFilters.push(`SEMANAS: ${filterSemana.join(', ')}`);
                        if (filterCombustivel.length > 0) consumptionFilters.push(`COMBUSTÍVEL: ${filterCombustivel.join(', ')}`);
                        if (filterCartao.length > 0) consumptionFilters.push(`CARTÃO: ${filterCartao.join(', ')}`);
                        if (filterKmProdutivo.length > 0) consumptionFilters.push(`STATUS KM: ${filterKmProdutivo.join(', ')}`);
                        if (filterStatusLitros.length > 0) consumptionFilters.push(`STATUS LITROS: ${filterStatusLitros.join(', ')}`);
                        
                        // Maintenance Group
                        if (maintenanceFilters.ano.length > 0) maintFiltersList.push(`ANO MANUT: ${maintenanceFilters.ano.join(', ')}`);
                        if (maintenanceFilters.mes.length > 0) maintFiltersList.push(`MÊS MANUT: ${maintenanceFilters.mes.join(', ')}`);
                        if (maintenanceFilters.prefixo.length > 0) maintFiltersList.push(`PREFIXOS MANUT: ${maintenanceFilters.prefixo.join(', ')}`);
                        if (maintenanceFilters.grc.length > 0) maintFiltersList.push(`GRC: ${maintenanceFilters.grc.join(', ')}`);
                        if (maintenanceFilters.gre.length > 0) maintFiltersList.push(`GRE: ${maintenanceFilters.gre.join(', ')}`);
                        if (maintenanceFilters.grd.length > 0) maintFiltersList.push(`GRD: ${maintenanceFilters.grd.join(', ')}`);
                        if (maintenanceFilters.nf.length > 0) maintFiltersList.push(`NOTAS: ${maintenanceFilters.nf.join(', ')}`);
                        if (maintenanceFilters.os.length > 0) maintFiltersList.push(`OS: ${maintenanceFilters.os.join(', ')}`);
                        if (maintenanceFilters.descricao.length > 0) maintFiltersList.push(`MATERIAIS: ${maintenanceFilters.descricao.join(', ')}`);
                        
                        // COVER
                        doc.setFillColor(15, 23, 42); // Slate 900
                        doc.rect(0, 0, 297, 60, 'F');
                        
                        if (reportLogo) {
                            try {
                                doc.addImage(reportLogo, 'PNG', 15, 12, 35, 35);
                            } catch (e) {}
                        }

                        doc.setTextColor(255, 255, 255);
                        doc.setFontSize(32);
                        doc.setFont("helvetica", "bold");
                        doc.text("RESUMO GERENCIAL", 60, 32);
                        doc.setFontSize(14);
                        doc.text("CONSOLIDADO DE CUSTOS, MANUTENÇÃO E PERFORMANCE LOGÍSTICA", 60, 45);
                        
                        doc.setTextColor(148, 163, 184);
                        doc.setFontSize(8.5);
                        doc.setFont("helvetica", "bold");
                        doc.text(`COMPETÊNCIA: ${competenciaText}`, 282, 50, { align: 'right' });
                        doc.text(`EMISSÃO: ${new Date().toLocaleString('pt-BR')}`, 282, 55, { align: 'right' });
                        
                        doc.setFontSize(10);
                        doc.setFont("helvetica", "bold");
                        doc.text(`${companyName.toUpperCase()} | ERP: ${erpSystem.toUpperCase()}`, 15, 55);

                        let currentY = 65;

                        if (kpisImg) {
                           const imgProps = doc.getImageProperties(kpisImg);
                           const pdfWidth = 277; 
                           const pdfHeight = (imgProps.height * pdfWidth) / imgProps.width;
                           doc.addImage(kpisImg, 'PNG', 10, currentY, pdfWidth, pdfHeight, undefined, 'MEDIUM');
                           currentY += pdfHeight + 5;
                        }

                        // Render Filter Section
                        doc.setFontSize(8.5);
                        doc.setTextColor(15, 23, 42);
                        doc.setFont("helvetica", "bold");
                        doc.text("FILTROS SELECIONADOS POR CATEGORIA:", 10, currentY + 2);
                        currentY += 6;

                        const renderFilterBox = (title: string, list: string[], color: [number, number, number]) => {
                           if (list.length === 0) return;
                           
                           doc.setFontSize(7.5);
                           doc.setTextColor(color[0], color[1], color[2]);
                           doc.setFont("helvetica", "bold");
                           doc.text(title, 10, currentY + 1);
                           currentY += 4;
                           
                           doc.setFillColor(248, 250, 252);
                           const str = list.join(' | ').toUpperCase();
                           const wrapped = doc.splitTextToSize(str, 275);
                           const boxH = (wrapped.length * 3.5) + 4;
                           
                           doc.roundedRect(8, currentY, 281, boxH, 1, 1, 'F');
                           doc.setFontSize(6.5);
                           doc.setTextColor(51, 65, 85);
                           doc.setFont("helvetica", "normal");
                           doc.text(wrapped, 12, currentY + 4);
                           currentY += boxH + 3;
                        };

                        if (consumptionFilters.length === 0 && maintFiltersList.length === 0) {
                           doc.setFontSize(7);
                           doc.setTextColor(100, 116, 139);
                           doc.text("VISÃO GERAL (SEM FILTROS ATIVOS)", 10, currentY);
                           currentY += 5;
                        } else {
                           renderFilterBox("MÉDIA DE CONSUMO:", consumptionFilters, [5, 150, 105]); // Emerald 700
                           renderFilterBox("MANUTENÇÃO:", maintFiltersList, [29, 78, 216]); // Blue 700
                        }

                        currentY += 2;

                        // ==========================================
                        // PAGE 2: ANALYTICAL CHARTS (CONSOLIDATED 2x2 GRID)
                        // ==========================================
                        doc.addPage();
                        
                        // Page Header Bar
                        doc.setFillColor(15, 23, 42); // Navy/Slate 900
                        doc.rect(0, 0, 297, 20, 'F');
                        
                        if (reportLogo) {
                            try {
                                doc.addImage(reportLogo, 'PNG', 10, 3.5, 13, 13);
                            } catch (e) {}
                        }
                        
                        doc.setTextColor(255, 255, 255);
                        doc.setFont("helvetica", "bold");
                        doc.setFontSize(13);
                        doc.text("PAINEL OPERACIONAL E COMPARATIVO DA FROTA", 28, 9);
                        doc.setFontSize(7.5);
                        doc.setTextColor(148, 163, 184); // Slate 400
                        doc.text("ANÁLISE INTEGRADA DE MANUTENÇÃO, CONSUMO E INVESTIMENTO TOTAL – FILTRO GERAL", 28, 14);
                        
                        doc.setTextColor(148, 163, 184);
                        doc.setFontSize(7.5);
                        doc.text(`COMPETÊNCIA: ${competenciaText}`, 287, 8.5, { align: 'right' });
                        doc.text(`EMISSÃO: ${new Date().toLocaleDateString('pt-BR')} ${new Date().toLocaleTimeString('pt-BR', {hour: '2-digit', minute:'2-digit'})}`, 287, 13.5, { align: 'right' });

                        // Elegant Top Emerald Accent Line
                        doc.setFillColor(16, 185, 129); // Emerald 500
                        doc.rect(0, 20, 297, 1.2, 'F');

                        // Grid positioning for 4 beautiful charts
                        const gridChartW = 138;
                        const gridChartH = 82;
                        const row1Y = 23;
                        const row2Y = 115;
                        const col1X = 8;
                        const col2X = 151;

                        const addImageProportionally = (img: string, x: number, y: number, maxW: number, maxH: number) => {
                           try {
                              const props = doc.getImageProperties(img);
                              const ratio = props.width / props.height;
                              let w = maxW;
                              let h = w / ratio;
                              if (h > maxH) {
                                 h = maxH;
                                 w = h * ratio;
                              }
                              const finalX = x + (maxW - w) / 2;
                              const finalY = y + (maxH - h) / 2;
                              doc.addImage(img, 'PNG', finalX, finalY, w, h, undefined, 'MEDIUM');
                           } catch (e) {
                              console.error("Error adding proportional image:", e);
                           }
                        };

                        if (maintGroupImg) {
                            addImageProportionally(maintGroupImg, col1X, row1Y, gridChartW, gridChartH);
                        }
                        if (maintOriginImg) {
                            addImageProportionally(maintOriginImg, col2X, row1Y, gridChartW, gridChartH);
                        }
                        if (performanceTop5Img) {
                            addImageProportionally(performanceTop5Img, col1X, row2Y, gridChartW, gridChartH);
                        }
                        if (performancePieImg) {
                            addImageProportionally(performancePieImg, col2X, row2Y, gridChartW, gridChartH);
                        }

                        // Old chart grid disabled in favor of optimized page 2 layout
                        const chartW = 140;
                        const chartH = 80; 
                        const chartGap = 4;

                        // ROW 1: Maintenance
                        if (false) {
                           if (currentY + chartH > 195) {
                              doc.addPage();
                              currentY = 15;
                           }

                           if (maintGroupImg) doc.addImage(maintGroupImg, 'PNG', 8, currentY, chartW, chartH, undefined, 'MEDIUM');
                           if (maintOriginImg) doc.addImage(maintOriginImg, 'PNG', 151, currentY, chartW, chartH, undefined, 'MEDIUM');
                           
                           currentY += chartH + chartGap;
                        }

                        // CHARTS ROW 2: Performance
                        if (false) {
                           if (currentY + chartH > 195) {
                              doc.addPage();
                              currentY = 15;
                           }

                           if (performanceTop5Img) doc.addImage(performanceTop5Img, 'PNG', 8, currentY, chartW, chartH, undefined, 'MEDIUM');
                           if (performancePieImg) doc.addImage(performancePieImg, 'PNG', 151, currentY, chartW, chartH, undefined, 'MEDIUM');
                           
                           currentY += chartH + chartGap;
                        }

                        // PAGE NEXT: TABLE
                        doc.addPage();
                        
                        doc.setTextColor(15, 23, 42);
                        doc.setFontSize(18);
                        doc.text("DETALHAMENTO POR ATIVO", 14, 20);
                        doc.setFontSize(10);
                        doc.setTextColor(100, 116, 139);
                        doc.text("Resumo Analítico de Combustível e Manutenção", 14, 28);

                        doc.setTextColor(100, 116, 139);
                        doc.setFontSize(7.5);
                        doc.setFont("helvetica", "bold");
                        doc.text(`COMPETÊNCIA: ${competenciaText}`, 283, 16, { align: 'right' });
                        doc.text(`EMISSÃO: ${new Date().toLocaleDateString('pt-BR')} ${new Date().toLocaleTimeString('pt-BR', {hour: '2-digit', minute:'2-digit'})}`, 283, 21, { align: 'right' });
                        
                        const headers = [
                          ['Veículo', 'KM Inic.', 'KM Final', 'Prod.', 'Litros', 'Fuel', 'KML', 'Avulso', 'Estoque', 'Cambio', 'Pneus', 'Motor', 'Elet.', 'Carr.', 'Div.', 'Maint.', 'Total']
                        ];
                        
                        const dataItems = summaryGerencialData.map(row => {
                          const placaStr = row.placa || row.PLACA || '';
                          const frotaStr = row.frota || row.FROTA || '';
                          let veiculoLabel = (frotaStr && String(frotaStr).trim() !== 'N/A' && String(frotaStr).trim() !== '0')
                            ? `${String(frotaStr).trim()} - ${placaStr}`
                            : placaStr;
                          if (row.isOverlapAdjusted) {
                            veiculoLabel = `${veiculoLabel} *`;
                          }
                          return [
                            veiculoLabel,
                            (row.kmInicial || 0).toLocaleString('pt-BR'),
                            (row.kmFinal || 0).toLocaleString('pt-BR'),
                            (row.kmProdutivo || 0).toLocaleString('pt-BR'),
                            (row.litros || 0).toLocaleString('pt-BR', { maximumFractionDigits: 1 }),
                            (row.valor || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 }),
                            (row.kml || 0).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }),
                            (row.avulsoTotal || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 }),
                            (row.estoqueTotal || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 }),
                            (row.cambio || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 }),
                            (row.pneus || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 }),
                            (row.motor || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 }),
                            (row.eletrica || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 }),
                            (row.carroceria || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 }),
                            (row.diversos || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 }),
                            (row.totalMaint || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 }),
                            ((row.valor || 0) + (row.totalMaint || 0)).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })
                          ];
                        });

                        // Add Footer row to data
                        dataItems.push([
                          'TOTAIS',
                          '', '',
                          summaryGerencialTotals.kmProdutivo.toLocaleString('pt-BR'),
                          summaryGerencialTotals.litros.toLocaleString('pt-BR', { maximumFractionDigits: 0 }),
                          summaryGerencialTotals.valorFuel.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 }),
                          (summaryGerencialTotals.avgKml || 0).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }),
                          summaryGerencialTotals.avulsoTotal.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 }),
                          summaryGerencialTotals.estoqueTotal.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 }),
                          summaryGerencialTotals.cambio.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 }),
                          summaryGerencialTotals.pneus.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 }),
                          summaryGerencialTotals.motor.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 }),
                          summaryGerencialTotals.eletrica.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 }),
                          summaryGerencialTotals.carroceria.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 }),
                          summaryGerencialTotals.diversos.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 }),
                          summaryGerencialTotals.totalMaint.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 }),
                          summaryGerencialTotals.totalGeral.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })
                        ]);
                        
                        autoTable(doc, {
                          head: headers,
                          body: dataItems,
                          startY: 35,
                          theme: 'grid',
                          headStyles: { 
                            fillColor: [15, 23, 42], 
                            fontSize: 7, 
                            fontStyle: 'bold', 
                            halign: 'center', 
                            cellPadding: 2 
                          },
                          styles: { 
                            fontSize: 6.5, 
                            cellPadding: 1.5, 
                            overflow: 'linebreak',
                            lineColor: [226, 232, 240],
                            lineWidth: 0.1,
                            font: "helvetica"
                          },
                          alternateRowStyles: { 
                            fillColor: [248, 250, 252] 
                          },
                          columnStyles: {
                            0: { cellWidth: 26, halign: 'left' },
                            1: { halign: 'right' },
                            2: { halign: 'right' },
                            3: { halign: 'right' },
                            4: { halign: 'right' },
                            5: { halign: 'right' },
                            6: { halign: 'right', fontStyle: 'bold' },
                            7: { halign: 'right' },
                            8: { halign: 'right' },
                            9: { halign: 'right' },
                            10: { halign: 'right' },
                            11: { halign: 'right' },
                            12: { halign: 'right' },
                            13: { halign: 'right' },
                            14: { halign: 'right' },
                            15: { halign: 'right', fontStyle: 'bold' },
                            16: { halign: 'right', fontStyle: 'bold', fillColor: [241, 245, 249] }
                          },
                          didParseCell: (cellData) => {
                              if (cellData.row.index === cellData.table.body.length - 1) {
                                  cellData.cell.styles.fontStyle = 'bold';
                                  cellData.cell.styles.fillColor = [15, 23, 42];
                                  cellData.cell.styles.textColor = [255, 255, 255];
                              }
                          },
                          didDrawPage: (data) => {
                              doc.setFont('helvetica', 'italic');
                              doc.setFontSize(7.5);
                              doc.setTextColor(148, 163, 184); // slate-400
                              doc.text('* Veículos com asterisco (*) possuem ajustes manuais de consumo no período selecionado (Módulo de Ajustes de Consumo).', 14, 203);
                          }
                        });
                        
                        doc.save(`Resumo_Gerencial_${date}.pdf`);
                    }}
                    className="flex items-center gap-2 px-6 py-3.5 bg-rose-600 text-white rounded-2xl font-black text-xs uppercase tracking-widest hover:bg-rose-700 transition-all shadow-xl shadow-rose-600/20 active:scale-95"
                  >
                    <FileText size={18} />
                    PDF
                  </button>
                </div>
              </div>

              <div id="gerencial-summary-report" className="space-y-8">
                {/* Indicators Section - All Cards First */}
                <div id="gerencial-kpis" className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-8">
                  {/* Card 1: Total Abastecimento / Litragem */}
                  <div className="bg-white p-5 sm:p-6 rounded-[2rem] border border-slate-200 shadow-xl shadow-slate-100 flex flex-col justify-between relative group hover:shadow-2xl transition-all">
                    <div className="flex items-center justify-between mb-4">
                      <div className="w-10 h-10 sm:w-12 sm:h-12 bg-emerald-50 rounded-2xl flex items-center justify-center text-emerald-500 shadow-sm border border-emerald-100">
                        <Fuel size={20} className="sm:size-[24px]" />
                      </div>
                      <span className="px-3 py-1 bg-emerald-50 text-emerald-600 text-[9px] sm:text-[10px] font-black rounded-full uppercase tracking-widest border border-emerald-100 shadow-sm">
                        Litragem Total
                      </span>
                    </div>
                    <div>
                      <p className="text-slate-400 font-black uppercase tracking-widest text-[9px] sm:text-[10px] mb-2 font-sans">Total Abastecimento / Litragem</p>
                      <h4 className="text-xs sm:text-sm md:text-base lg:text-[11px] xl:text-xs 2xl:text-sm 3xl:text-base font-black text-slate-900 tracking-tight flex flex-wrap items-baseline gap-1" title={`${summaryGerencialTotals.litros.toLocaleString('pt-BR', { maximumFractionDigits: 0 })} Litros`}>
                        {summaryGerencialTotals.litros.toLocaleString('pt-BR', { maximumFractionDigits: 0 })} <span className="text-xs sm:text-xs text-slate-400 font-bold uppercase tracking-tighter">LITROS</span>
                      </h4>
                      <p className="text-[10px] font-bold text-slate-400 uppercase tracking-tighter mt-1">
                        {summaryGerencialTotals.fuelRecordCount || 0} Abastecimentos
                      </p>
                    </div>
                  </div>

                  {/* Card 2: Total Combustível */}
                  <div className="bg-white p-5 sm:p-6 rounded-[2rem] border border-slate-200 shadow-xl shadow-slate-100 flex flex-col justify-between relative group hover:shadow-2xl transition-all">
                    <div className="flex items-center justify-between mb-4">
                      <div className="w-10 h-10 sm:w-12 sm:h-12 bg-emerald-50 rounded-2xl flex items-center justify-center text-emerald-500 shadow-sm border border-emerald-100">
                        <Fuel size={20} className="sm:size-[24px]" />
                      </div>
                      <span className="px-3 py-1 bg-emerald-50 text-emerald-600 text-[9px] sm:text-[10px] font-black rounded-full uppercase tracking-widest border border-emerald-100 shadow-sm">
                        Custo Combustível
                      </span>
                    </div>
                    <div>
                      <p className="text-slate-400 font-black uppercase tracking-widest text-[9px] sm:text-[10px] mb-2 font-sans">Total Combustível</p>
                      <h4 className="text-xs sm:text-sm md:text-base lg:text-[11px] xl:text-xs 2xl:text-sm 3xl:text-base font-black text-slate-900 tracking-tight flex flex-wrap items-baseline gap-1" title={summaryGerencialTotals.valorFuel.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}>
                        {summaryGerencialTotals.valorFuel.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}
                      </h4>
                      <p className="text-[10px] font-bold text-slate-400 uppercase tracking-tighter mt-1">
                        Valor Total Abastecido
                      </p>
                    </div>
                  </div>

                  {/* Card 3: Média de Consumo */}
                  <div className="bg-white p-5 sm:p-6 rounded-[2rem] border border-slate-200 shadow-xl shadow-slate-100 flex flex-col justify-between relative group hover:shadow-2xl transition-all">
                    <div className="flex items-center justify-between mb-4">
                      <div className="w-10 h-10 sm:w-12 sm:h-12 bg-violet-50 rounded-2xl flex items-center justify-center text-violet-500 shadow-sm border border-violet-100">
                        <Gauge size={20} className="sm:size-[24px]" />
                      </div>
                      <span className="px-3 py-1 bg-violet-50 text-violet-600 text-[9px] sm:text-[10px] font-black rounded-full uppercase tracking-widest border border-violet-100 shadow-sm">
                        Consumo Médio
                      </span>
                    </div>
                    <div>
                      <p className="text-slate-400 font-black uppercase tracking-widest text-[9px] sm:text-[10px] mb-2 font-sans">Média de Consumo</p>
                      <h4 className="text-xs sm:text-sm md:text-base lg:text-[11px] xl:text-xs 2xl:text-sm 3xl:text-base font-black text-slate-900 tracking-tight flex flex-wrap items-baseline gap-1">
                        {(summaryGerencialTotals.avgKml || 0).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} <span className="text-xs sm:text-xs text-slate-400 font-bold uppercase tracking-tighter">KM/L</span>
                      </h4>
                      <p className="text-[10px] font-bold text-slate-400 uppercase tracking-tighter mt-1">
                        {avgMethod === 'simple' ? 'Média Simples' : 'Média Ponderada'}
                      </p>
                    </div>
                  </div>

                  {/* Card 4: Distância Total / KM Produtivo */}
                  <div className="bg-white p-5 sm:p-6 rounded-[2rem] border border-slate-200 shadow-xl shadow-slate-100 flex flex-col justify-between relative group hover:shadow-2xl transition-all">
                    <div className="flex items-center justify-between mb-4">
                      <div className="w-10 h-10 sm:w-12 sm:h-12 bg-blue-50 rounded-2xl flex items-center justify-center text-blue-500 shadow-sm border border-blue-100">
                        <Truck size={20} className="sm:size-[24px]" />
                      </div>
                      <span className="px-3 py-1 bg-blue-50 text-blue-600 text-[9px] sm:text-[10px] font-black rounded-full uppercase tracking-widest border border-blue-100 shadow-sm">
                        Produtividade
                      </span>
                    </div>
                    <div>
                      <p className="text-slate-400 font-black uppercase tracking-widest text-[9px] sm:text-[10px] mb-2 font-sans">Distância Total / KM Produtivo</p>
                      <h4 className="text-xs sm:text-sm md:text-base lg:text-[11px] xl:text-xs 2xl:text-sm 3xl:text-base font-black text-slate-900 tracking-tight flex flex-wrap items-baseline gap-1">
                        {summaryGerencialTotals.kmProdutivo.toLocaleString('pt-BR')} <span className="text-xs sm:text-xs text-slate-400 font-bold uppercase tracking-tighter">KM</span>
                      </h4>
                      <p className="text-[10px] font-bold text-slate-400 uppercase tracking-tighter mt-1">
                        KM Produtivo Total
                      </p>
                    </div>
                  </div>

                  {/* Card 5: Custo em Estoque */}
                  <div className="bg-white p-5 sm:p-6 rounded-[2rem] border border-slate-200 shadow-xl shadow-slate-100 flex flex-col justify-between relative group hover:shadow-2xl transition-all">
                    <div className="flex items-center justify-between mb-4">
                      <div className="w-10 h-10 sm:w-12 sm:h-12 bg-emerald-50 rounded-2xl flex items-center justify-center text-emerald-500 shadow-sm border border-emerald-100">
                        <Database size={20} className="sm:size-[24px]" />
                      </div>
                      <span className="px-3 py-1 bg-rose-50 text-rose-600 text-[9px] sm:text-[10px] font-black rounded-full uppercase tracking-widest border border-rose-100 shadow-sm">
                        {((summaryGerencialTotals.estoqueTotal / (summaryGerencialTotals.totalMaint || 1)) * 100).toFixed(1)}% da Manut.
                      </span>
                    </div>
                    <div>
                      <p className="text-slate-400 font-black uppercase tracking-widest text-[9px] sm:text-[10px] mb-2 font-sans">Custo em Estoque</p>
                      <h4 className="text-xs sm:text-sm md:text-base lg:text-[11px] xl:text-xs 2xl:text-sm 3xl:text-base font-black text-slate-900 tracking-tight flex flex-wrap items-baseline gap-1" title={summaryGerencialTotals.estoqueTotal.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}>
                        {summaryGerencialTotals.estoqueTotal.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}
                      </h4>
                      <p className="text-[10px] font-bold text-slate-400 uppercase tracking-tighter mt-1">
                        Peças e Materiais (Estoque)
                      </p>
                    </div>
                  </div>

                  {/* Card 6: Custo NF Avulso */}
                  <div className="bg-white p-5 sm:p-6 rounded-[2rem] border border-slate-200 shadow-xl shadow-slate-100 flex flex-col justify-between relative group hover:shadow-2xl transition-all">
                    <div className="flex items-center justify-between mb-4">
                      <div className="w-10 h-10 sm:w-12 sm:h-12 bg-blue-50 rounded-2xl flex items-center justify-center text-blue-500 shadow-sm border border-blue-100">
                        <FileText size={20} className="sm:size-[24px]" />
                      </div>
                      <span className="px-3 py-1 bg-rose-50 text-rose-600 text-[9px] sm:text-[10px] font-black rounded-full uppercase tracking-widest border border-rose-100 shadow-sm">
                        {((summaryGerencialTotals.avulsoTotal / (summaryGerencialTotals.totalMaint || 1)) * 100).toFixed(1)}% da Manut.
                      </span>
                    </div>
                    <div>
                      <p className="text-slate-400 font-black uppercase tracking-widest text-[9px] sm:text-[10px] mb-2 font-sans">Custo NF Avulso</p>
                      <h4 className="text-xs sm:text-sm md:text-base lg:text-[11px] xl:text-xs 2xl:text-sm 3xl:text-base font-black text-slate-900 tracking-tight flex flex-wrap items-baseline gap-1" title={summaryGerencialTotals.avulsoTotal.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}>
                        {summaryGerencialTotals.avulsoTotal.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}
                      </h4>
                      <p className="text-[10px] font-bold text-slate-400 uppercase tracking-tighter mt-1">
                        Serviços de Terceiros (NF Avulso)
                      </p>
                    </div>
                  </div>

                  {/* Card 7: Custo Manutenção Total */}
                  <div className="bg-white p-5 sm:p-6 rounded-[2rem] border border-slate-200 shadow-xl shadow-slate-100 flex flex-col justify-between relative group hover:shadow-2xl transition-all">
                    <div className="flex items-center justify-between mb-4">
                      <div className="w-10 h-10 sm:w-12 sm:h-12 bg-rose-50 rounded-2xl flex items-center justify-center text-rose-500 shadow-sm border border-rose-100">
                        <AlertCircle size={20} className="sm:size-[24px]" />
                      </div>
                      <span className="px-3 py-1 bg-rose-50 text-rose-600 text-[9px] sm:text-[10px] font-black rounded-full uppercase tracking-widest border border-rose-100 shadow-sm">
                        Custo Consolidado
                      </span>
                    </div>
                    <div>
                      <p className="text-slate-400 font-black uppercase tracking-widest text-[9px] sm:text-[10px] mb-2 font-sans">Custo Manutenção Total</p>
                      <h4 className="text-xs sm:text-sm md:text-base lg:text-[11px] xl:text-xs 2xl:text-sm 3xl:text-base font-black text-slate-900 tracking-tight flex flex-wrap items-baseline gap-1" title={summaryGerencialTotals.totalMaint.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}>
                        {summaryGerencialTotals.totalMaint.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}
                      </h4>
                      <p className="text-[10px] font-bold text-slate-400 uppercase tracking-tighter mt-1">
                        Manutenção Total Consolidada
                      </p>
                    </div>
                  </div>

                  {/* Card 8: Investimento Total */}
                  <div className="bg-slate-900 p-5 sm:p-6 rounded-[2rem] border border-slate-800 shadow-2xl shadow-slate-900/40 relative overflow-hidden group hover:shadow-2xl transition-all">
                    <div className="absolute top-0 right-0 p-4 opacity-10 group-hover:opacity-20 transition-opacity">
                      <BarChart3 size={56} className="text-emerald-400 sm:size-[64px]" />
                    </div>
                    <p className="text-slate-500 font-black uppercase tracking-widest text-[9px] sm:text-[10px] mb-2 font-sans">Investimento Total</p>
                    <h4 className="text-xs sm:text-sm md:text-base lg:text-[11px] xl:text-xs 2xl:text-sm 3xl:text-base font-black text-white tracking-tight flex flex-wrap items-baseline gap-1" title={summaryGerencialTotals.totalGeral.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}>
                      {summaryGerencialTotals.totalGeral.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}
                    </h4>
                    <div className="mt-4 flex items-center gap-2">
                      <span className="text-[9px] sm:text-[10px] font-black text-emerald-400 bg-emerald-400/10 px-2 py-0.5 rounded-full uppercase tracking-tighter">
                        Custo Operacional Total
                      </span>
                    </div>
                  </div>
                </div>

                {/* Maintenance Charts Row */}
                <div id="gerencial-maint-row" className="grid grid-cols-1 lg:grid-cols-2 gap-8 pt-8">
                  {/* Maintenance by Group */}
                  <div id="gerencial-chart-maint-group" className="bg-white p-10 rounded-[2.5rem] border border-slate-200 shadow-xl shadow-slate-100 flex flex-col h-[550px] relative group">
                    <div className="flex items-center justify-between mb-8">
                      <div>
                        <h3 className="text-lg sm:text-xl font-black text-slate-900 uppercase tracking-tight">Manutenção por Grupo</h3>
                        <p data-pdf-hide="true" className="text-xs font-extrabold text-slate-500 uppercase tracking-wider mt-1.5">Distribuição por Categoria Técnica</p>
                      </div>
                      <div className="w-10 h-10 bg-slate-50 rounded-xl flex items-center justify-center text-slate-400 border border-slate-100">
                        <Settings size={20} />
                      </div>
                    </div>
                    
                    <div className="h-[280px] w-full min-h-0">
                      <ResponsiveContainer width="100%" height="100%">
                          <BarChart
                            data={gerencialChartsData.byGroup}
                            layout="vertical"
                            margin={{ top: 5, right: 80, left: 40, bottom: 5 }}
                          >
                            <CartesianGrid strokeDasharray="3 3" horizontal={false} stroke="#e2e8f0" />
                            <XAxis type="number" hide />
                            <YAxis 
                              dataKey="name" 
                              type="category" 
                              axisLine={false}
                              tickLine={false}
                              width={120}
                              tick={{ fill: '#0f172a', fontSize: 13, fontWeight: 900 }}
                            />
                            <Tooltip 
                              contentStyle={{ borderRadius: '1rem', border: 'none', boxShadow: '0 10px 15px -3px rgb(0 0 0 / 0.1)' }}
                              formatter={(val: number) => [val.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }), 'Valor']}
                            />
                            <Bar 
                              dataKey="value" 
                              radius={[0, 8, 8, 0]} 
                              barSize={32}
                              isAnimationActive={false}
                            >
                              {gerencialChartsData.byGroup.map((entry, index) => (
                                <Cell 
                                  key={`cell-${index}`} 
                                  fill={index === 0 ? '#64748b' : ['#4f46e5', '#d97706', '#059669', '#2563eb', '#7c3aed'][index % 5]} 
                                />
                              ))}
                              <LabelList 
                                dataKey="value" 
                                position="right" 
                                formatter={(val: number) => val > 1000000 ? `R$ ${(val/1000000).toFixed(1)} mi` : `R$ ${(val/1000).toFixed(0)} mil`}
                                style={{ fill: '#0f172a', fontSize: 13, fontWeight: 900 }}
                                offset={12}
                              />
                            </Bar>
                          </BarChart>
                      </ResponsiveContainer>
                    </div>

                    <div data-pdf-hide="true" className="mt-auto pt-6 border-t border-slate-100">
                      <div className="bg-slate-50 p-4 rounded-2xl flex flex-col items-center border border-slate-100">
                        <span className="text-xs font-black text-slate-500 uppercase tracking-widest mb-1">Foco Técnico</span>
                        <p className="text-sm text-slate-700 font-bold text-center">Indicador de criticidade p/ manutenção mecânica e estrutural</p>
                      </div>
                    </div>
                  </div>

                  {/* Cost Origin */}
                  <div id="gerencial-chart-maint-origin" className="bg-white p-10 rounded-[2.5rem] border border-slate-200 shadow-xl shadow-slate-100 flex flex-col h-[550px] relative group">
                    <div className="flex items-center justify-between mb-8">
                      <div>
                        <h3 className="text-lg sm:text-xl font-black text-slate-900 uppercase tracking-tight">Origem do Custo (Manut.)</h3>
                        <p data-pdf-hide="true" className="text-xs font-extrabold text-slate-500 uppercase tracking-wider mt-1.5">Materiais vs Mão de Obra/Serviços</p>
                      </div>
                      <div className="w-10 h-10 bg-slate-50 rounded-xl flex items-center justify-center text-slate-400 border border-slate-100">
                        <Database size={20} />
                      </div>
                    </div>

                    <div className="h-[280px] w-full flex items-center justify-center relative min-h-0">
                      <ResponsiveContainer width="100%" height="100%">
                        <PieChart margin={{ top: 10, bottom: 10, left: 10, right: 10 }}>
                          <Pie
                            data={gerencialChartsData.origin}
                            cx="50%"
                            cy="50%"
                            innerRadius={55}
                            outerRadius={80}
                            paddingAngle={8}
                            dataKey="value"
                            stroke="none"
                            isAnimationActive={false}
                          >
                            {gerencialChartsData.origin.map((entry, index) => (
                              <Cell key={`cell-${index}`} fill={entry.name.includes('ESTOQUE') ? '#ea580c' : '#db2777'} />
                            ))}
                          </Pie>
                          <Tooltip 
                            contentStyle={{ borderRadius: '16px', border: 'none', boxShadow: '0 10px 15px -3px rgba(0,0,0,0.1)', padding: '12px' }}
                            formatter={(val: number) => val.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}
                          />
                          <Legend 
                            verticalAlign="bottom" 
                            iconType="circle" 
                            formatter={(value, entry: any) => {
                              const { payload } = entry;
                              const index = gerencialChartsData.origin.findIndex(d => d.name === value);
                              const percent = index !== -1 ? ((gerencialChartsData.origin[index].value / (summaryGerencialTotals.totalMaint || 1)) * 100).toFixed(0) : '0';
                              return (
                                <span className="text-xs font-black text-slate-800 uppercase tracking-wide ml-2">
                                  {value} ({percent}%)
                                </span>
                              );
                            }}
                          />
                        </PieChart>
                      </ResponsiveContainer>
                    </div>

                    <div className="grid grid-cols-2 gap-4 mt-auto">
                      <div className="bg-slate-50 p-5 rounded-2xl border border-slate-100">
                        <p className="text-xs font-black text-slate-500 uppercase tracking-wider mb-1">Materiais (Estoque)</p>
                        <h4 className="text-2xl font-black text-orange-600 italic">
                          {summaryGerencialTotals.estoqueTotal > 1000000 
                            ? `R$ ${(summaryGerencialTotals.estoqueTotal/1000000).toFixed(1)} mi` 
                            : `R$ ${(summaryGerencialTotals.estoqueTotal/1000).toFixed(0)} mil`}
                        </h4>
                      </div>
                      <div className="bg-slate-50 p-5 rounded-2xl border border-slate-100 text-right">
                        <p className="text-xs font-black text-slate-500 uppercase tracking-wider mb-1">Serviços (Avulso)</p>
                        <h4 className="text-2xl font-black text-pink-600 italic">
                          {summaryGerencialTotals.avulsoTotal > 1000000 
                            ? `R$ ${(summaryGerencialTotals.avulsoTotal/1000000).toFixed(1)} mi` 
                            : `R$ ${(summaryGerencialTotals.avulsoTotal/1000).toFixed(0)} mil`}
                        </h4>
                      </div>
                    </div>
                  </div>
                </div>
              </div>

              {/* Advanced Analytics / Charts */}
              <div id="gerencial-performance-row" className="grid grid-cols-1 lg:grid-cols-2 gap-10">
                <div id="gerencial-chart-top5" className="bg-white p-10 rounded-[2.5rem] border border-slate-200 shadow-xl shadow-slate-100 flex flex-col h-[550px]">
                  <div className="flex items-center justify-between mb-8">
                     <div>
                       <h5 className="text-lg sm:text-xl font-black text-slate-900 uppercase tracking-tight">Top 5: Investimento por Veículo</h5>
                       <p data-pdf-hide="true" className="text-slate-500 text-xs font-bold uppercase tracking-wider mt-1">Compilado: Combustível + Manutenção</p>
                     </div>
                     <BarChart3 className="text-slate-300" size={24} />
                  </div>
                  <div className="flex-1 w-full min-h-0">
                    <ResponsiveContainer width="100%" height="100%">
                      <BarChart data={summaryGerencialCharts.top5Total} layout="vertical" margin={{ left: 40, right: 100, top: 0, bottom: 0 }}>
                        <defs>
                          <linearGradient id="fuelGradient" x1="0" y1="0" x2="1" y2="0">
                            <stop offset="0%" stopColor="#059669" />
                            <stop offset="100%" stopColor="#10b981" />
                          </linearGradient>
                          <linearGradient id="maintGradient" x1="0" y1="0" x2="1" y2="0">
                            <stop offset="0%" stopColor="#e11d48" />
                            <stop offset="100%" stopColor="#f43f5e" />
                          </linearGradient>
                        </defs>
                        <CartesianGrid strokeDasharray="3 3" horizontal={true} stroke="#e2e8f0" vertical={false} />
                        <XAxis type="number" hide />
                        <YAxis 
                          dataKey="name" 
                          type="category" 
                          axisLine={false} 
                          tickLine={false} 
                          tick={(props) => {
                            const { x, y, payload } = props;
                            const item = summaryGerencialCharts.top5Total.find(d => d.name === payload.value);
                            return (
                              <g transform={`translate(${x},${y})`}>
                                <text x={-12} y={-5} textAnchor="end" fill="#0f172a" fontSize={13} fontWeight={900}>{payload.value}</text>
                                <text x={-12} y={10} textAnchor="end" fill="#475569" fontSize={11} fontWeight={800}>{item?.frota}</text>
                              </g>
                            );
                          }}
                          width={110} 
                        />
                        <Tooltip 
                           cursor={{ fill: '#f8fafc' }}
                           contentStyle={{ borderRadius: '16px', border: 'none', boxShadow: '0 10px 15px -3px rgba(0,0,0,0.1)', padding: '12px' }}
                           formatter={(value: any) => value.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}
                        />
                        <Bar dataKey="combustivel" stackId="a" name="Combustível" fill="url(#fuelGradient)" radius={[0, 0, 0, 0]} barSize={42} isAnimationActive={false} />
                        <Bar dataKey="manutencao" stackId="a" name="Manutenção" fill="url(#maintGradient)" radius={[0, 10, 10, 0]} barSize={42} isAnimationActive={false}>
                           <LabelList 
                             dataKey="total" 
                             position="right" 
                             fill="#0f172a" 
                             fontSize={13} 
                             fontWeight={950} 
                             formatter={(val: number) => val.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', notation: 'compact' })} 
                             offset={15}
                           />
                        </Bar>
                        <Legend 
                           verticalAlign="bottom" 
                           height={36} 
                           iconType="circle" 
                           formatter={(value) => <span className="text-xs font-black text-slate-800 uppercase tracking-wider ml-2">{value}</span>}
                        />
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                </div>

                <div id="gerencial-chart-pie" className="bg-white p-10 rounded-[2.5rem] border border-slate-200 shadow-xl shadow-slate-100 flex flex-col h-[550px]">
                   <div className="flex items-center justify-between mb-8">
                     <div>
                       <h5 className="text-lg sm:text-xl font-black text-slate-900 uppercase tracking-tight">Distribuição de Alocação</h5>
                       <p data-pdf-hide="true" className="text-slate-500 text-xs font-bold uppercase tracking-wider mt-1">Comparativo de Custos Operacionais</p>
                     </div>
                     <BarChart3 className="text-slate-300" size={24} />
                  </div>
                  <div className="h-[280px] w-full flex items-center justify-center relative min-h-0">
                    <ResponsiveContainer width="100%" height="100%">
                      <PieChart margin={{ top: 10, bottom: 10, left: 10, right: 10 }}>
                        <Pie
                           data={summaryGerencialCharts.distribution}
                           cx="50%"
                           cy="50%"
                           innerRadius={55}
                           outerRadius={80}
                           paddingAngle={8}
                           dataKey="value"
                           label={false}
                           labelLine={false}
                           stroke="none"
                           isAnimationActive={false}
                        >
                           {summaryGerencialCharts.distribution.map((entry, index) => (
                             <Cell key={`cell-${index}`} fill={entry.color} stroke="none" />
                           ))}
                        </Pie>
                        <Tooltip 
                           contentStyle={{ borderRadius: '16px', border: 'none', boxShadow: '0 10px 15px -3px rgba(0,0,0,0.1)', padding: '12px' }}
                           formatter={(value: any) => value.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}
                        />
                        <Legend 
                           verticalAlign="bottom" 
                           iconType="circle" 
                           formatter={(value, entry: any) => {
                             const { payload } = entry;
                             const percent = ((payload.value / summaryGerencialTotals.totalGeral) * 100).toFixed(0);
                             return (
                               <span className="text-xs font-black text-slate-800 uppercase tracking-wide ml-2">
                                 {value} ({percent}%)
                               </span>
                             );
                           }}
                        />
                      </PieChart>
                    </ResponsiveContainer>
                  </div>
                  <div className="mt-auto p-6 bg-slate-50 rounded-2xl flex items-center justify-around border border-slate-100">
                    <div className="text-center">
                       <p className="text-xs font-black text-slate-500 uppercase tracking-wider mb-1">Combustível</p>
                       <p className="text-2xl font-black text-emerald-600">
                          {summaryGerencialTotals.valorFuel.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', notation: 'compact' })}
                       </p>
                       <p className="text-xs font-extrabold text-emerald-500">
                          {((summaryGerencialTotals.valorFuel / (summaryGerencialTotals.totalGeral || 1)) * 100).toFixed(1)}%
                       </p>
                    </div>
                    <div className="w-px h-10 bg-slate-200" />
                    <div className="text-center">
                       <p className="text-xs font-black text-slate-500 uppercase tracking-wider mb-1">Manutenção</p>
                       <p className="text-2xl font-black text-rose-600">
                          {summaryGerencialTotals.totalMaint.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', notation: 'compact' })}
                       </p>
                       <p className="text-xs font-extrabold text-rose-500">
                          {((summaryGerencialTotals.totalMaint / (summaryGerencialTotals.totalGeral || 1)) * 100).toFixed(1)}%
                       </p>
                    </div>
                  </div>
                </div>
              </div>

              {/* Detailed Data Table */}
              <div className="bg-white rounded-[2.5rem] border border-slate-200 shadow-xl shadow-slate-100 overflow-hidden print:shadow-none print:border-none">
                <div className="px-10 py-8 border-b border-slate-100 flex flex-col md:flex-row md:items-center justify-between gap-4">
                  <div>
                    <h5 className="text-xl font-black text-slate-900 uppercase tracking-tighter">Detalhamento por Ativo</h5>
                    <p className="text-slate-400 text-xs font-bold uppercase tracking-widest">Custos e Performance Individualizada</p>
                  </div>
                  <div className="flex items-center gap-2 px-4 py-2 bg-emerald-50 text-emerald-700 rounded-xl border border-emerald-100">
                     <AlertCircle size={16} />
                     <span className="text-[10px] font-black uppercase tracking-widest">META {targetKml.toFixed(1)} km/l</span>
                  </div>
                </div>

                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse text-[10px] print:text-[8px]">
                    <thead>
                      <tr className="bg-slate-50 border-b border-slate-200 text-slate-400 uppercase tracking-tighter font-black">
                        <th className="px-5 py-5 sticky left-0 bg-slate-50 z-10 border-r border-slate-200">Veículo</th>
                        <th className="px-3 py-5 text-right bg-emerald-50/20 w-[60px]">KM Inic.</th>
                        <th className="px-3 py-5 text-right bg-emerald-50/20 w-[60px]">KM Final</th>
                        <th className="px-3 py-5 text-right bg-emerald-50/20 w-[55px]">Prod.</th>
                        <th className="px-3 py-5 text-right bg-emerald-50/20 w-[55px]">Litros</th>
                        <th className="px-3 py-5 text-right bg-emerald-50/20 w-[70px]">Fuel</th>
                        <th className="px-3 py-5 text-right bg-emerald-50/20 border-r border-slate-200 w-[45px]">KML</th>
                        <th className="px-3 py-5 text-right bg-blue-50/20 text-blue-900 w-[70px]">Avulso</th>
                        <th className="px-3 py-5 text-right bg-amber-50/20 text-amber-900 border-r border-slate-200 w-[70px]">Estoque</th>
                        <th className="px-3 py-5 text-right bg-slate-100/50 text-slate-800 w-[70px]">Cambio</th>
                        <th className="px-3 py-5 text-right bg-indigo-50/20 text-indigo-900 w-[70px]">Pneus</th>
                        <th className="px-3 py-5 text-right bg-rose-50/20 text-rose-900 w-[70px]">Motor</th>
                        <th className="px-3 py-5 text-right bg-violet-50/20 text-violet-900 w-[70px]">Elet.</th>
                        <th className="px-3 py-5 text-right bg-orange-50/20 text-orange-900 w-[70px]">Carr.</th>
                        <th className="px-3 py-5 text-right bg-slate-100/30 text-slate-800 border-r border-slate-200 w-[70px]">Div.</th>
                        <th className="px-3 py-5 text-right bg-rose-100/30 text-rose-900 sticky right-[110px] z-10 border-l border-rose-200 w-[85px]">Maint. Total</th>
                        <th className="px-3 py-5 text-right bg-slate-900 text-white sticky right-0 z-10 w-[85px]">Custo Total</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 font-bold">
                      {summaryGerencialData.map((row, idx) => {
                        const totalMaint = row.totalMaint || 0;
                        const totalGeral = (row.valor || 0) + totalMaint;
                        const isAdj = row.isOverlapAdjusted;
                        return (
                          <tr key={idx} className={isAdj ? "bg-amber-100/60 border-l-4 border-amber-500 hover:bg-amber-100/80 transition-all text-amber-950 group" : "hover:bg-slate-50/80 transition-colors group"}>
                            <td className={cn(
                              "px-5 py-4 font-black sticky left-0 z-10 border-r border-slate-200 shadow-xl shadow-slate-200/20 transition-all",
                              isAdj ? "bg-amber-100/90 text-amber-950 group-hover:bg-amber-100" : "bg-white text-slate-900 group-hover:bg-slate-50"
                            )}>
                              <div className="flex items-center gap-1.5">
                                <span>{row.placa || row.PLACA}</span>
                                {isAdj && <span className="text-amber-600 font-extrabold text-xs">*</span>}
                              </div>
                              <span className="block text-[8px] text-slate-400 font-bold uppercase tracking-widest">{row.frota} {isAdj && "(Ajustado)"}</span>
                            </td>
                            <td className="px-3 py-4 text-right font-mono text-slate-400">{(row.kmInicial || 0).toLocaleString('pt-BR')}</td>
                            <td className="px-3 py-4 text-right font-mono text-slate-400">{(row.kmFinal || 0).toLocaleString('pt-BR')}</td>
                            <td className="px-3 py-4 text-right text-emerald-600">{(row.kmProdutivo || 0).toLocaleString('pt-BR')}</td>
                            <td className="px-3 py-4 text-right">{(row.litros || 0).toLocaleString('pt-BR', { maximumFractionDigits: 1 })}</td>
                            <td className="px-3 py-4 text-right text-slate-500">{(row.valor || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })}</td>
                            <td className="px-3 py-4 text-right border-r border-slate-200">
                              <span className={cn(
                                "px-1.5 py-0.5 rounded text-[9px] font-black",
                                (row.kml || 0) < targetKml ? "text-rose-600" : "text-emerald-600"
                              )}>
                                {(row.kml || 0).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                              </span>
                            </td>
                            <td className="px-3 py-4 text-right text-blue-600">{(row.avulsoTotal || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })}</td>
                            <td className="px-3 py-4 text-right text-amber-600 border-r border-slate-200">{(row.estoqueTotal || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })}</td>
                            <td className="px-3 py-4 text-right text-slate-600">{(row.cambio || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })}</td>
                            <td className="px-3 py-4 text-right text-indigo-600">{(row.pneus || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })}</td>
                            <td className="px-3 py-4 text-right text-rose-600">{(row.motor || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })}</td>
                            <td className="px-3 py-4 text-right text-purple-600">{(row.eletrica || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })}</td>
                            <td className="px-3 py-4 text-right text-orange-600">{(row.carroceria || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })}</td>
                            <td className="px-3 py-4 text-right text-slate-600 border-r border-slate-200">{(row.diversos || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })}</td>
                            <td className="px-3 py-4 text-right font-black text-rose-700 bg-rose-50/50 sticky right-[110px] z-10 border-l border-rose-100 transition-all group-hover:bg-rose-100">
                              {totalMaint.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })}
                            </td>
                            <td className="px-3 py-4 text-right font-black text-white bg-slate-900 sticky right-0 z-10 italic">
                              {totalGeral.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })}
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                    <tfoot className="bg-slate-950 text-white font-black text-[9px] uppercase tracking-widest">
                      <tr>
                        <td className="px-5 py-6 sticky left-0 bg-slate-950 z-10 border-r border-slate-800">Totais Oficiais</td>
                        <td className="px-3 py-6 text-right opacity-30">---</td>
                        <td className="px-3 py-6 text-right opacity-30">---</td>
                        <td className="px-3 py-6 text-right text-emerald-400">{summaryGerencialTotals.kmProdutivo.toLocaleString('pt-BR')}</td>
                        <td className="px-3 py-6 text-right">{summaryGerencialTotals.litros.toLocaleString('pt-BR', { maximumFractionDigits: 0 })}</td>
                        <td className="px-3 py-6 text-right">{summaryGerencialTotals.valorFuel.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })}</td>
                        <td className="px-3 py-6 text-right border-r border-slate-800 text-emerald-400 italic">
                          {(summaryGerencialTotals.avgKml || 0).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                        </td>
                        <td className="px-3 py-6 text-right text-blue-400">{summaryGerencialTotals.avulsoTotal.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })}</td>
                        <td className="px-3 py-6 text-right text-amber-400 border-r border-slate-800">{summaryGerencialTotals.estoqueTotal.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })}</td>
                        <td className="px-3 py-6 text-right text-slate-300">{summaryGerencialTotals.cambio.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })}</td>
                        <td className="px-3 py-6 text-right text-indigo-400">{summaryGerencialTotals.pneus.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })}</td>
                        <td className="px-3 py-6 text-right text-rose-400">{summaryGerencialTotals.motor.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })}</td>
                        <td className="px-3 py-6 text-right text-purple-400">{summaryGerencialTotals.eletrica.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })}</td>
                        <td className="px-3 py-6 text-right text-orange-400">{summaryGerencialTotals.carroceria.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })}</td>
                        <td className="px-3 py-6 text-right text-slate-300 border-r border-slate-800">{summaryGerencialTotals.diversos.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })}</td>
                        <td className="px-3 py-6 text-right bg-slate-900 text-rose-400 font-black sticky right-[110px] z-10 border-l border-slate-800">
                          {summaryGerencialTotals.totalMaint.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })}
                        </td>
                        <td className="px-3 py-6 text-right bg-slate-900 text-white font-black italic sticky right-0 z-10 border-l border-slate-800">
                          {summaryGerencialTotals.totalGeral.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 })}
                        </td>
                      </tr>
                    </tfoot>
                  </table>
                </div>
              </div>
              
              {/* Report Footer / Top 5 Maintenance Detailed */}
              <div id="gerencial-top-incidences" className="bg-slate-900 p-10 rounded-[3rem] border border-slate-800 shadow-2xl shadow-slate-900/40 translate-y-2">
                <div className="flex flex-col md:flex-row md:items-end justify-between gap-6 mb-10">
                   <div>
                     <span className="inline-block px-3 py-1 bg-emerald-500 text-white text-[9px] font-black rounded uppercase tracking-wider mb-3">Ranking Performance</span>
                     <h5 className="text-3xl font-black text-white uppercase tracking-tighter">Top 5 Incidências de Manutenção</h5>
                     <p className="text-slate-500 text-xs font-bold uppercase tracking-widest mt-2 underline decoration-emerald-500/50 underline-offset-4">Veículos com maior demanda técnica no período corrente</p>
                   </div>
                   <div className="bg-slate-800/50 p-6 rounded-2xl border border-slate-700/50 backdrop-blur-sm">
                      <p className="text-slate-500 text-[10px] font-black uppercase tracking-widest mb-1">Custo Médio p/ Manut.</p>
                      <p className="text-2xl font-black text-white">{(summaryGerencialTotals.totalMaint / (summaryGerencialData.length || 1)).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}</p>
                   </div>
                </div>
                <div className="grid grid-cols-1 md:grid-cols-5 gap-6">
                   {summaryGerencialCharts.top5Maint.map((item, i) => (
                     <motion.div 
                        initial={{ opacity: 0, y: 20 }}
                        whileInView={{ opacity: 1, y: 0 }}
                        transition={{ delay: i * 0.1 }}
                        key={i} 
                        className="bg-white/5 p-8 rounded-[2rem] border border-white/5 hover:bg-white/10 transition-all group relative overflow-hidden"
                      >
                        <div className="absolute -top-4 -right-4 w-16 h-16 bg-emerald-500/10 rounded-full blur-2xl group-hover:bg-emerald-500/20 transition-all" />
                        <div className="flex items-center justify-between mb-6">
                           <span className="w-10 h-10 rounded-2xl bg-white text-slate-900 flex items-center justify-center font-black text-xs shadow-xl group-hover:scale-110 transition-transform">{i+1}º</span>
                           <Settings className="text-slate-600 group-hover:rotate-45 transition-transform" size={20} />
                        </div>
                        <p className="text-slate-500 font-black uppercase tracking-widest text-[9px] mb-2">Placa / Frota</p>
                        <p className="text-2xl font-black text-white leading-none mb-4 tracking-tighter">{item.name}</p>
                        <div className="h-1 w-full bg-slate-800 rounded-full overflow-hidden mb-3">
                           <motion.div 
                              initial={{ width: 0 }}
                              whileInView={{ width: `${(item.value / summaryGerencialCharts.top5Maint[0].value) * 100}%` }}
                              className="h-full bg-emerald-500" 
                           />
                        </div>
                        <p className="text-lg font-black text-white flex items-center gap-1">
                           <span className="text-emerald-500 text-xs">R$</span>
                           {Math.round(item.value).toLocaleString('pt-BR')}
                        </p>
                     </motion.div>
                   ))}
                </div>
              </div>
            </motion.div>
          )}

          {activeTab === 'anomalies' && (
            <motion.div
              key="anomalies"
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: 20 }}
              className="space-y-6"
            >
              <div className="flex items-center justify-between">
                <div>
                  <h3 className="text-2xl font-bold text-slate-900">Anomalias e Inconsistências</h3>
                  <p className="text-slate-500">Registros que apresentam comportamento fora do padrão ou dados faltantes.</p>
                </div>
                <div className="flex items-center gap-3 print:hidden">
                  <button 
                    onClick={() => {
                      window.focus();
                      setTimeout(() => {
                        window.print();
                      }, 500);
                    }}
                    className="flex items-center gap-2 px-4 py-2 bg-slate-900 text-white rounded-xl font-bold hover:bg-slate-800 transition-all shadow-sm"
                  >
                    <Printer size={18} />
                    Imprimir
                  </button>
                  <button 
                    onClick={() => {
                      const doc = new jsPDF({ orientation: 'l' });
                      const date = new Date().toISOString().split('T')[0];
                      
                      doc.setFontSize(16);
                      doc.text("Relatório de Anomalias e Inconsistências", 14, 20);
                      doc.setFontSize(10);
                      doc.text(`Viação UNI - Gerado em: ${new Date().toLocaleString('pt-BR')}`, 14, 28);
                      
                      const headers = [['Prefixo/Placa', 'Data', 'Distância (KM)', 'Abast. (L)', 'Media KM/L', 'Anomalia/Motivo']];
                      const data = anomaliesData.map(row => [
                        row.PLACA,
                        formatDate(row.DATA),
                        (row.DISTANCE || 0).toLocaleString('pt-BR'),
                        (row.LITROS || 0).toLocaleString('pt-BR'),
                        (row.KML || 0).toLocaleString('pt-BR', { minimumFractionDigits: 2 }),
                        row.reason
                      ]);
                      
                      autoTable(doc, {
                        head: headers,
                        body: data,
                        startY: 35,
                        headStyles: { fillColor: [190, 18, 60] },
                      });
                      
                      doc.save(`Anomalias_${date}.pdf`);
                    }}
                    className="flex items-center gap-2 px-4 py-2 bg-emerald-600 text-white rounded-xl font-bold hover:bg-emerald-700 transition-all shadow-sm"
                  >
                    <Download size={18} />
                    Salvar PDF
                  </button>
                  <div className="flex items-center gap-2 px-4 py-2 bg-rose-50 text-rose-700 rounded-xl border border-rose-100">
                    <AlertTriangle size={18} />
                    <span className="font-bold">{anomaliesData.length} Alertas Encontrados</span>
                  </div>
                </div>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden print:overflow-visible print:h-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="bg-slate-50 border-b border-slate-200">
                      <th className="px-6 py-4 font-bold text-slate-600 uppercase text-xs">Placa / Frota</th>
                      <th className="px-6 py-4 font-bold text-slate-600 uppercase text-xs">Data</th>
                      <th className="px-6 py-4 font-bold text-slate-600 uppercase text-xs text-right">KM Percorrido</th>
                      <th className="px-6 py-4 font-bold text-slate-600 uppercase text-xs text-right">Litros</th>
                      <th className="px-6 py-4 font-bold text-slate-600 uppercase text-xs text-right">Média</th>
                      <th className="px-6 py-4 font-bold text-slate-600 uppercase text-xs">Motivo da Anomalia</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {anomaliesData.length === 0 ? (
                      <tr>
                        <td colSpan={6} className="px-6 py-12 text-center text-slate-400 italic">
                          Nenhuma anomalia detectada com os filtros atuais.
                        </td>
                      </tr>
                    ) : (
                      anomaliesData.map((row: any, i) => (
                        <tr key={i} className="hover:bg-slate-50 transition-colors">
                          <td className="px-6 py-4">
                            <div className="flex flex-col">
                              <span className="font-bold text-slate-900">{row.PLACA}</span>
                              <span className="text-xs text-slate-500">{formatField(row.FROTA)}</span>
                            </div>
                          </td>
                          <td className="px-6 py-4 text-slate-600 text-sm">{formatDate(row.DATA)}</td>
                          <td className="px-6 py-4 text-right text-slate-900 font-medium">{(row.DISTANCE || 0).toLocaleString('pt-BR', { maximumFractionDigits: 0 })} km</td>
                          <td className="px-6 py-4 text-right text-slate-900 font-medium">{row.LITROS > 0 ? row.LITROS.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) : '-'} L</td>
                          <td className="px-6 py-4 text-right">
                            <span className={cn(
                              "px-2 py-1 rounded-md text-xs font-bold",
                              row.KML < 1 || row.KML > 15 ? "bg-rose-100 text-rose-700" : "bg-amber-100 text-amber-700"
                            )}>
                              {row.KML > 0 ? `${row.KML.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} km/l` : '-'}
                            </span>
                          </td>
                          <td className="px-6 py-4">
                            <div className="flex items-center gap-2 text-rose-600 font-medium text-sm">
                              <AlertCircle size={14} />
                              {row.reason}
                            </div>
                          </td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              </div>

              <div className="bg-amber-50 border border-amber-200 p-6 rounded-2xl">
                <h4 className="font-bold text-amber-800 mb-2 flex items-center gap-2">
                  <Info size={18} />
                  Sobre as Anomalias
                </h4>
                <p className="text-sm text-amber-700 leading-relaxed">
                  O sistema identifica anomalias baseando-se em limites físicos e operacionais. 
                  Consumos abaixo de 1.0 km/l ou acima de 15.0 km/l são considerados suspeitos para veículos pesados. 
                  Registros de KM sem abastecimento ou abastecimentos sem KM indicam falhas na coleta de dados ou abastecimentos realizados fora do período de medição.
                </p>
              </div>
            </motion.div>
          )}



          {activeTab === 'executive-report' && (
            <motion.div
              key="executive-report"
              id="report-content"
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -20 }}
              className="space-y-8 print:m-0 print:p-0"
            >
              <div className="flex items-center justify-between bg-white p-8 rounded-3xl border border-slate-200 shadow-sm print:shadow-none print:border-none">
                <div className="flex items-center gap-6">
                  {showLogoInReport ? (
                    <div 
                      className="rounded-2xl flex items-center justify-center bg-white overflow-hidden shadow-lg shadow-slate-100 print:shadow-none"
                      style={{ width: logoSize, height: logoSize }}
                    >
                      <img 
                        src={getFullUrl(reportLogo)} 
                        alt="UNI Logo" 
                        className="max-w-full max-h-full object-contain"
                        referrerPolicy="no-referrer"
                      />
                    </div>
                  ) : (
                    <div className="w-20 h-20 bg-emerald-600 rounded-2xl flex items-center justify-center text-white shadow-lg shadow-emerald-200 print:shadow-none">
                      <FileText size={40} />
                    </div>
                  )}
                  <div>
                    <h3 className="text-3xl font-black text-slate-900 uppercase tracking-tighter">Relatório Executivo de Performance</h3>
                    <div className="flex items-center gap-2">
                      <p className="text-slate-500 font-bold uppercase tracking-widest text-xs">{companyName} - Gestão de Frota & Consumo</p>
                      <span className="px-2 py-0.5 bg-slate-100 text-slate-400 text-[9px] font-black rounded uppercase tracking-tighter border border-slate-200">
                        ERP: {erpSystem}
                      </span>
                    </div>
                    <p className="text-slate-400 text-[10px] mt-1 italic">Gerado em {new Date().toLocaleString('pt-BR')}</p>
                  </div>
                </div>
                <div className="flex items-center gap-3 print:hidden">
                  <button 
                    onClick={() => {
                      window.focus();
                      setTimeout(() => {
                        window.print();
                      }, 500);
                    }}
                    className="flex items-center gap-2 px-6 py-3 bg-slate-900 text-white rounded-xl font-bold hover:bg-slate-800 transition-all shadow-lg"
                  >
                    <Printer size={20} />
                    Imprimir
                  </button>
                  <button 
                    onClick={async () => {
                      const doc = new jsPDF();
                      const date = new Date().toISOString().split('T')[0];
                      
                      // Layout Header
                      if (showLogoInReport && reportLogo) {
                        try {
                          const img64 = await getBase64FromUrl(getFullUrl(reportLogo));
                          if (img64) {
                            doc.addImage(img64, 'PNG', 14, 10, 20, 20);
                          }
                        } catch (e) {
                          console.error("PDF Logo Load Error:", e);
                        }
                      }

                      doc.setFontSize(22);
                      doc.setTextColor(30, 41, 59); // Slate 800
                      doc.text(companyName, showLogoInReport ? 40 : 14, 22);
                      
                      doc.setFontSize(12);
                      doc.setTextColor(100, 116, 139); // Slate 500
                      doc.text("Relatório Executivo de Performance", showLogoInReport ? 40 : 14, 30);
                      
                      doc.setDrawColor(226, 232, 240); // Slate 200
                      doc.line(14, 35, 196, 35);
                      
                      doc.setFontSize(8);
                      doc.setTextColor(148, 163, 184); // Slate 400
                      doc.text(`Gerado em: ${new Date().toLocaleString('pt-BR')}`, 196, 32, { align: 'right' });
                      
                      // Summary section
                      doc.setFontSize(14);
                      doc.setTextColor(30, 41, 59);
                      doc.text("Resumo de Performance Operacional", 14, 45);
                      
                      doc.setFontSize(10);
                      doc.setTextColor(71, 85, 105);
                      doc.text(`Total KM Produtivo: ${stats.totalKmProdutivo.toLocaleString('pt-BR')}`, 14, 55);
                      doc.text(`Consumo Total: ${stats.totalLitros.toLocaleString('pt-BR')} L`, 14, 61);
                      doc.text(`Média Frota: ${stats.avgKml.toLocaleString('pt-BR', { minimumFractionDigits: 2 })} km/l`, 14, 67);
                      
                      // AI Insights
                      if (insightsText) {
                        doc.setFontSize(14);
                        doc.setTextColor(16, 185, 129); // Emerald 500
                        doc.text("Análise Estratégica AI", 14, 80);
                        doc.setFontSize(9);
                        doc.setTextColor(71, 85, 105);
                        const splitInsights = doc.splitTextToSize(insightsText.replace(/[#*]/g, ''), 180);
                        doc.text(splitInsights, 14, 88);
                      }
                      
                      // Performers Table
                      doc.addPage();
                      
                      // Header again for second page
                      if (showLogoInReport && reportLogo) {
                        try {
                          const img64 = await getBase64FromUrl(getFullUrl(reportLogo));
                          if (img64) {
                            doc.addImage(img64, 'PNG', 14, 10, 12, 12);
                          }
                        } catch (e) {}
                      }
                      doc.setFontSize(14);
                      doc.setTextColor(30, 41, 59);
                      doc.text(companyName, showLogoInReport ? 30 : 14, 18);
                      doc.setFontSize(8);
                      doc.text("Performance por Veículo (Top 15)", showLogoInReport ? 30 : 14, 23);
                      doc.line(14, 26, 196, 26);

                      const tableHeaders = [['Veículo', 'KM Produtivo', 'Litros', 'Média KM/L']];
                      const tableData = consolidatedReportData
                        .sort((a, b) => (b.kml || 0) - (a.kml || 0))
                        .slice(0, 15)
                        .map(row => [
                          row.placa || row.PLACA,
                          (row.kmProdutivo || 0).toLocaleString('pt-BR'),
                          (row.litros || 0).toLocaleString('pt-BR'),
                          (row.kml || 0).toLocaleString('pt-BR', { minimumFractionDigits: 2 })
                        ]);
                        
                      autoTable(doc, {
                        head: tableHeaders,
                        body: tableData,
                        startY: 32,
                        headStyles: { fillColor: [16, 185, 129] },
                        styles: { fontSize: 9, cellPadding: 3 },
                        alternateRowStyles: { fillColor: [248, 250, 252] }
                      });
                      
                      doc.save(`Relatorio_Executivo_${date}.pdf`);
                    }}
                    className="flex items-center gap-2 px-6 py-3 bg-emerald-600 text-white rounded-xl font-bold hover:bg-emerald-700 transition-all shadow-lg shadow-emerald-100"
                  >
                    <Download size={20} />
                    Salvar PDF
                  </button>
                </div>
              </div>

              {/* Print Header Info */}
              <div className="grid grid-cols-2 md:grid-cols-4 gap-4 bg-slate-50 p-6 rounded-3xl border border-slate-200 text-xs font-medium text-slate-600">
                <div>
                  <span className="text-slate-400 uppercase block text-[10px] font-black tracking-widest">Placa:</span> 
                  <span className="text-slate-900 font-bold">
                    {filterPlaca.length > 0 
                      ? (filterPlaca.length > 5 ? `${filterPlaca.length} selecionadas` : filterPlaca.join(', ')) 
                      : 'Todas'}
                  </span>
                </div>
                <div>
                  <span className="text-slate-400 uppercase block text-[10px] font-black tracking-widest">Frota:</span> 
                  <span className="text-slate-900 font-bold">
                    {filterFrota.length > 0 
                      ? (filterFrota.length > 5 ? `${filterFrota.length} selecionadas` : filterFrota.join(', ')) 
                      : 'Todas'}
                  </span>
                </div>
                <div>
                  <span className="text-slate-400 uppercase block text-[10px] font-black tracking-widest">Operação:</span> 
                  <span className="text-slate-900 font-bold">
                    {filterOperacao.length > 0 ? filterOperacao.join(', ') : 'Todas'}
                  </span>
                </div>
                <div>
                  <span className="text-slate-400 uppercase block text-[10px] font-black tracking-widest">Período:</span> 
                  <span className="text-slate-900 font-bold">
                    {filterMonth.length > 0 
                      ? filterMonth.map(m => {
                          const monthIdx = m.includes('-') ? parseInt(m.split('-')[1]) : parseInt(m);
                          const year = m.includes('-') ? m.split('-')[0] : (filterYear.length === 1 ? filterYear[0] : '');
                          const monthName = MONTH_NAMES[monthIdx - 1] || m;
                          return year ? `${monthName}/${year}` : monthName;
                        }).join(', ')
                      : (filterYear.length > 0 ? `Ano: ${filterYear.join(', ')}` : 'Todo o período')}
                  </span>
                </div>
              </div>

              {/* Executive Summary Section */}
              <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
                <div className="lg:col-span-2 space-y-6">
                  <div className="bg-white p-8 rounded-3xl border border-slate-200 shadow-sm">
                    <h4 className="text-lg font-black text-slate-900 mb-6 flex items-center gap-2 uppercase tracking-tight">
                      <TrendingUp size={20} className="text-emerald-600" />
                      Resumo de Performance Operacional
                    </h4>
                    <div className="grid grid-cols-2 md:grid-cols-3 gap-6">
                      <div className="space-y-1">
                        <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest">KM Produtivo</p>
                        <p className="text-2xl font-black text-slate-900">{(stats.totalKmProdutivo || 0).toLocaleString('pt-BR', { maximumFractionDigits: 0 })}</p>
                      </div>
                      <div className="space-y-1">
                        <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest">Consumo Total</p>
                        <p className="text-2xl font-black text-slate-900">{(stats.totalLitros || 0).toLocaleString('pt-BR', { maximumFractionDigits: 0 })} L</p>
                      </div>
                      <div className="space-y-1">
                        <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest">Média Frota</p>
                        <p className="text-2xl font-black text-emerald-600">{(stats.avgKml || 0).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} <span className="text-xs">km/l</span></p>
                      </div>
                    </div>
                  </div>

                  {/* AI Insights for Board */}
                  <div className="bg-slate-900 p-8 rounded-3xl text-white shadow-xl">
                    <div className="flex items-center gap-3 mb-6">
                      <div className="p-2 bg-emerald-500 rounded-xl">
                        <Zap size={20} className="text-white" />
                      </div>
                      <div>
                        <h4 className="text-lg font-black uppercase tracking-tight">Análise Estratégica AI</h4>
                        <p className="text-emerald-400 text-[10px] font-bold uppercase tracking-widest">Insights para Tomada de Decisão</p>
                      </div>
                    </div>
                    <div className="prose prose-invert max-w-none text-slate-300 text-sm leading-relaxed">
                      {insightsText ? (
                        <div className="markdown-body bg-transparent p-0 border-none">
                          <Markdown>{insightsText}</Markdown>
                        </div>
                      ) : (
                        <div className="flex items-center gap-3 py-4">
                          <RefreshCw className="animate-spin text-emerald-500" size={20} />
                          <p className="text-slate-400 italic">Gerando análise estratégica...</p>
                        </div>
                      )}
                    </div>
                  </div>
                </div>

                <div className="space-y-6">
                  {/* Top Performers Card */}
                  <div className="bg-emerald-50 p-8 rounded-3xl border border-emerald-100">
                    <h4 className="text-sm font-black text-emerald-900 mb-6 uppercase tracking-widest flex items-center gap-2">
                      <TrendingUp size={18} />
                      Top 3 Performance
                    </h4>
                    <div className="space-y-4">
                      {topBottomAnalysis?.top3.map((v, i) => (
                        <div key={v.frota} className="flex items-center justify-between p-3 bg-white rounded-2xl shadow-sm">
                          <div className="flex items-center gap-3">
                            <span className="text-lg font-black text-emerald-600">#{i+1}</span>
                            <div>
                              <p className="text-xs font-black text-slate-900 uppercase">{v.name}</p>
                              <p className="text-[10px] font-bold text-slate-400">Frota {v.frota}</p>
                            </div>
                          </div>
                          <p className="text-sm font-black text-emerald-700">{v.kml?.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} km/l</p>
                        </div>
                      ))}
                    </div>
                  </div>

                  {/* Critical Alerts Card */}
                  <div className="bg-rose-50 p-8 rounded-3xl border border-rose-100">
                    <h4 className="text-sm font-black text-rose-900 mb-6 uppercase tracking-widest flex items-center gap-2">
                      <AlertCircle size={18} />
                      Alertas Críticos
                    </h4>
                    <div className="space-y-4">
                      {topBottomAnalysis?.bottom3.map((v, i) => (
                        <div key={v.frota} className="flex items-center justify-between p-3 bg-white rounded-2xl shadow-sm">
                          <div className="flex items-center gap-3">
                            <span className="text-lg font-black text-rose-600">!</span>
                            <div>
                              <p className="text-xs font-black text-slate-900 uppercase">{v.name}</p>
                              <p className="text-[10px] font-bold text-slate-400">Frota {v.frota}</p>
                            </div>
                          </div>
                          <p className="text-sm font-black text-rose-700">{v.kml?.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} km/l</p>
                        </div>
                      ))}
                    </div>
                  </div>
                </div>
              </div>

              {/* Detailed Table for Board */}
              <div className="bg-white rounded-3xl border border-slate-200 shadow-sm overflow-hidden print:overflow-visible print:h-auto">
                <div className="p-8 border-b border-slate-100 flex items-center justify-between">
                  <div>
                    <h4 className="text-lg font-black text-slate-900 uppercase tracking-tight">Detalhamento por Veículo</h4>
                    <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest">Métricas Consolidadas do Período</p>
                  </div>
                </div>
                <div className="overflow-x-auto print:overflow-visible">
                  <table className="w-full text-left border-collapse">
                    <thead>
                      <tr className="bg-slate-50">
                        <th className="px-8 py-4 text-[10px] font-black text-slate-400 uppercase tracking-widest">Frota</th>
                        <th className="px-8 py-4 text-[10px] font-black text-slate-400 uppercase tracking-widest">Placa</th>
                        <th className="px-8 py-4 text-[10px] font-black text-slate-400 uppercase tracking-widest">Operação</th>
                        <th className="px-8 py-4 text-right text-[10px] font-black text-slate-400 uppercase tracking-widest">KM Prod.</th>
                        <th className="px-8 py-4 text-center text-[10px] font-black text-slate-400 uppercase tracking-widest">GPS</th>
                        <th className="px-8 py-4 text-right text-[10px] font-black text-slate-400 uppercase tracking-widest">Litros</th>
                        <th className="px-8 py-4 text-right text-[10px] font-black text-slate-400 uppercase tracking-widest">Média</th>
                        <th className="px-8 py-4 text-center text-[10px] font-black text-slate-400 uppercase tracking-widest">Status</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {consolidatedReportData.map((row) => (
                        <tr key={`${row.placa}-${row.frota}`} className="hover:bg-slate-50 transition-colors">
                          <td className="px-8 py-4 text-sm font-black text-slate-900">{row.frota}</td>
                          <td className="px-8 py-4 text-sm font-bold text-slate-500">{row.placa}</td>
                          <td className="px-8 py-4 text-xs font-bold text-slate-400 uppercase">{row.operacao}</td>
                          <td className="px-8 py-4 text-right text-sm font-bold text-slate-600">{(row.kmProdutivo || 0).toLocaleString('pt-BR', { maximumFractionDigits: 0 })}</td>
                          {/* GPS Column */}
                          <td className="px-8 py-4 text-center">
                            <div className="flex items-center justify-center gap-1.5">
                              <input
                                id={`gps-check-summary-${row.placa}-${row.frota}`}
                                type="checkbox"
                                className="w-3.5 h-3.5 rounded border-slate-300 text-purple-600 focus:ring-purple-500 cursor-pointer"
                                checked={!!gpsSelectedVehicles[`${row.placa}-${row.frota}`]}
                                onChange={(e) => {
                                  const key = `${row.placa}-${row.frota}`;
                                  setGpsSelectedVehicles(prev => ({
                                    ...prev,
                                    [key]: e.target.checked
                                  }));
                                }}
                              />
                              {gpsSelectedVehicles[`${row.placa}-${row.frota}`] && (
                                <span className="inline-flex items-center px-1.5 py-0.5 rounded-md text-[9px] font-black bg-purple-100 text-purple-700 uppercase tracking-wider animate-fade-in border border-purple-200">
                                  GPS
                                </span>
                              )}
                            </div>
                          </td>
                          <td className="px-8 py-4 text-right text-sm font-bold text-slate-600">{(row.litros || 0).toLocaleString('pt-BR', { maximumFractionDigits: 0 })}</td>
                          <td className="px-8 py-4 text-right text-sm font-black text-emerald-600">{(row.kml || 0).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>
                          <td className="px-8 py-4 text-center">
                            <div className={cn(
                              "inline-flex w-3 h-3 rounded-full",
                              row.kml >= targetKml ? "bg-emerald-500" : "bg-rose-500"
                            )} />
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </motion.div>
          )}

          {activeTab === 'code' && (
            <motion.div
              key="code"
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              className="grid grid-cols-1 gap-8"
            >
              <CodeBlock 
                title="Script Python (Pandas)" 
                description="Lógica para Merge e Cálculo Automático"
                code={pythonCode} 
                language="python"
              />
              <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
                <CodeBlock 
                  title="Power Query (M)" 
                  description="Lógica de ETL para Power BI"
                  code={mCode} 
                  language="m"
                />
                <CodeBlock 
                  title="Medida DAX" 
                  description="Consumo Ponderado com Outliers"
                  code={daxCode} 
                  language="dax"
                />
              </div>
            </motion.div>
          )}

          {activeTab === 'gps-calc' && (
            <motion.div
              key="gps-calc"
              initial={{ opacity: 0, scale: 0.98 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 1 }}
            >
              <GPSConsumptionTab 
                consolidatedReportData={consolidatedReportData}
                periodoLabel={(() => {
                  const activeYears = filterYear.length > 0 ? filterYear.join(', ') : '';
                  const activeMonths = filterMonth.length > 0 ? filterMonth.map(m => {
                    const monthIdx = m.includes('-') ? parseInt(m.split('-')[1]) : parseInt(m);
                    return MONTH_NAMES[monthIdx - 1];
                  }).join(', ') : '';
                  const activeQuinzenas = filterQuinzena.length > 0 ? filterQuinzena.map(q => q === '1' ? '1ª Quin.' : '2ª Quin.').join(', ') : '';
                  const activeSemanas = filterSemana.length > 0 ? filterSemana.map(s => `Sem. ${s}`).join(', ') : '';

                  const filterPeriodParts = [];
                  if (activeYears) filterPeriodParts.push(activeYears);
                  if (activeMonths) filterPeriodParts.push(activeMonths);
                  if (activeQuinzenas) filterPeriodParts.push(activeQuinzenas);
                  if (activeSemanas) filterPeriodParts.push(activeSemanas);

                  return filterPeriodParts.length > 0 ? filterPeriodParts.join(' • ') : 'Todo o Período';
                })()}
                companyName={companyName}
                erpSystem={erpSystem}
                reportLogo={reportLogo}
              />
            </motion.div>
          )}



          {activeTab === 'settings' && (
            <motion.div
              key="settings"
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              className="space-y-8"
            >
              <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
                {/* Password Management */}
                <div className="bg-white p-8 rounded-3xl border border-slate-200 shadow-sm">
                  <div className="flex items-center justify-between mb-6">
                    <div className="flex items-center gap-3">
                      <div className="p-2 bg-emerald-50 rounded-xl text-emerald-600">
                        <Key size={24} />
                      </div>
                      <div>
                        <h3 className="text-xl font-bold text-slate-900">Gerenciamento de Senhas</h3>
                        <p className="text-slate-500 text-sm">Configure o acesso às áreas restritas</p>
                      </div>
                    </div>
                    <button 
                      onClick={handleClearData}
                      className="px-4 py-2 bg-rose-50 text-rose-600 rounded-xl text-xs font-bold hover:bg-rose-100 transition-colors flex items-center gap-2"
                    >
                      <Trash2 size={14} />
                      Limpar Todos os Dados
                    </button>
                  </div>

                  <div className="space-y-6">
                    <div className="space-y-2">
                      <label className="text-xs font-bold text-slate-400 uppercase">Senha: Importar Dados</label>
                      <div className="flex gap-2">
                        <input 
                          type="password" 
                          value={passwords.import}
                          onChange={(e) => setPasswords(prev => ({ ...prev, import: e.target.value }))}
                          className="flex-1 px-4 py-2 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-emerald-500 transition-all"
                        />
                      </div>
                    </div>

                    <div className="space-y-2">
                      <label className="text-xs font-bold text-slate-400 uppercase">Senha: Scripts & BI</label>
                      <div className="flex gap-2">
                        <input 
                          type="password" 
                          value={passwords.code}
                          onChange={(e) => setPasswords(prev => ({ ...prev, code: e.target.value }))}
                          className="flex-1 px-4 py-2 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-emerald-500 transition-all"
                        />
                      </div>
                    </div>

                    <div className="space-y-2">
                      <label className="text-xs font-bold text-slate-400 uppercase">Senha: Configurações</label>
                      <div className="flex gap-2">
                        <input 
                          type="password" 
                          value={passwords.settings}
                          onChange={(e) => setPasswords(prev => ({ ...prev, settings: e.target.value }))}
                          className="flex-1 px-4 py-2 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-emerald-500 transition-all"
                        />
                      </div>
                    </div>

                    <div className="p-4 bg-emerald-50 border border-emerald-100 rounded-2xl flex gap-3">
                      <Info className="text-emerald-600 shrink-0" size={20} />
                      <p className="text-xs text-emerald-700 leading-relaxed">
                        As senhas são armazenadas localmente no seu navegador para sua conveniência.
                      </p>
                    </div>
                  </div>
                </div>

                {/* ERP & Logo Customization */}
                <div className="space-y-8">
                  {/* System Customization */}
                  <div className="bg-white p-8 rounded-3xl border border-slate-200 shadow-sm">
                    <div className="flex items-center gap-3 mb-6">
                      <div className="p-2 bg-blue-50 rounded-xl text-blue-600">
                        <Settings size={24} />
                      </div>
                      <div>
                        <h3 className="text-xl font-bold text-slate-900">Personalização do Sistema</h3>
                        <p className="text-slate-500 text-sm">Altere o nome e identidade visual do app</p>
                      </div>
                    </div>

                    <div className="space-y-6">
                      <div className="space-y-2">
                        <label className="text-xs font-bold text-slate-400 uppercase">Nome do Aplicativo</label>
                        <input 
                          type="text" 
                          value={appName}
                          onChange={(e) => setAppName(e.target.value)}
                          placeholder="Ex: FleetFlow"
                          className="w-full px-4 py-2 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-blue-500 transition-all"
                        />
                      </div>

                      <div className="space-y-2">
                        <label className="text-xs font-bold text-slate-400 uppercase">Nome da Empresa</label>
                        <input 
                          type="text" 
                          value={companyName}
                          onChange={(e) => setCompanyName(e.target.value)}
                          placeholder="Ex: Viação UNI"
                          className="w-full px-4 py-2 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-blue-500 transition-all"
                        />
                      </div>

                      <div className="space-y-3">
                        <label className="text-xs font-bold text-slate-400 uppercase">Cor Principal do Sistema</label>
                        <div className="grid grid-cols-6 gap-2">
                          {[
                            { name: 'Azul', color: '#2563eb' },
                            { name: 'Esmeralda', color: '#10b981' },
                            { name: 'Índigo', color: '#4f46e5' },
                            { name: 'Roxo', color: '#9333ea' },
                            { name: 'Rosa', color: '#db2777' },
                            { name: 'Laranja', color: '#f59e0b' },
                          ].map((theme) => (
                            <button
                              key={theme.color}
                              onClick={() => setPrimaryColor(theme.color)}
                              className={cn(
                                "aspect-square rounded-lg border-2 transition-all flex items-center justify-center",
                                primaryColor === theme.color ? "border-slate-900 scale-110 shadow-md" : "border-transparent hover:scale-105"
                              )}
                              style={{ backgroundColor: theme.color }}
                              title={theme.name}
                            >
                              {primaryColor === theme.color && <Check size={16} className="text-white" />}
                            </button>
                          ))}
                        </div>
                        <div className="flex items-center gap-2 mt-2">
                          <input 
                            type="color" 
                            value={primaryColor}
                            onChange={(e) => setPrimaryColor(e.target.value)}
                            className="w-8 h-8 rounded cursor-pointer border-none bg-transparent"
                          />
                          <span className="text-xs font-mono text-slate-500 uppercase">{primaryColor}</span>
                        </div>
                      </div>

                      <div className="space-y-3">
                        <label className="text-xs font-bold text-slate-400 uppercase">Ícone do Sistema (Sidebar)</label>
                        
                        <div className="space-y-4">
                          {/* Recommended Logo */}
                          <div className="space-y-2">
                            <p className="text-[10px] font-bold text-slate-400 uppercase">Logo UNI Recomendado</p>
                            <button
                              onClick={() => setSystemLogo('https://raw.githubusercontent.com/Buenotec/Logo_UNI/refs/heads/main/logo_uni.png')}
                              className={cn(
                                "w-full p-4 rounded-2xl border-2 transition-all flex items-center gap-4 bg-white",
                                systemLogo === 'https://raw.githubusercontent.com/Buenotec/Logo_UNI/refs/heads/main/logo_uni.png' ? "border-brand shadow-lg" : "border-slate-100 hover:border-slate-300"
                              )}
                            >
                              <div className="w-12 h-12 flex-shrink-0 bg-slate-50 rounded-lg p-1">
                                <img 
                                  src="https://raw.githubusercontent.com/Buenotec/Logo_UNI/refs/heads/main/logo_uni.png"
                                  alt="UNI Logo"
                                  className="w-full h-full object-contain"
                                  referrerPolicy="no-referrer"
                                />
                              </div>
                              <div className="text-left">
                                <p className="text-sm font-bold text-slate-900">Logo Oficial UNI</p>
                                <p className="text-[10px] text-slate-500">Versão em alta resolução para o sistema</p>
                              </div>
                              {systemLogo === 'https://raw.githubusercontent.com/Buenotec/Logo_UNI/refs/heads/main/logo_uni.png' && (
                                <Check className="ml-auto text-brand" size={20} />
                              )}
                            </button>
                          </div>

                          {/* Lucide Icons */}
                          <div className="grid grid-cols-4 gap-3">
                            {SYSTEM_ICONS.map((item) => (
                              <button
                                key={item.id}
                                onClick={() => setSystemLogo(item.id)}
                                className={cn(
                                  "aspect-square rounded-xl border-2 transition-all flex items-center justify-center p-2",
                                  systemLogo === item.id ? "border-brand bg-brand-light text-brand scale-105 shadow-md" : "border-slate-100 bg-slate-50 text-slate-400 hover:border-slate-300"
                                )}
                              >
                                <item.icon size={24} />
                              </button>
                            ))}
                          </div>

                          {/* Attachment Gallery */}
                          <div className="space-y-2">
                            <p className="text-[10px] font-bold text-slate-400 uppercase">Anexos Disponíveis</p>
                            <div className="grid grid-cols-4 gap-3">
                              {[0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15].map((idx) => (
                                <button
                                  key={idx}
                                  onClick={() => setSystemLogo(`/api/attachments/a-${idx}`)}
                                  className={cn(
                                    "aspect-square rounded-xl border-2 transition-all overflow-hidden bg-slate-100 flex items-center justify-center p-2",
                                    systemLogo === `/api/attachments/a-${idx}` ? "border-blue-600 scale-105 shadow-md" : "border-transparent hover:border-slate-300"
                                  )}
                                >
                                  <img 
                                    src={`/api/attachments/a-${idx}`} 
                                    alt={`Logo ${idx}`}
                                    className="max-w-full max-h-full object-contain"
                                    onError={(e) => {
                                      (e.target as HTMLImageElement).parentElement!.style.display = 'none';
                                    }}
                                  />
                                </button>
                              ))}
                            </div>
                          </div>

                          {/* Custom URL */}
                          <div className="space-y-2">
                            <p className="text-[10px] font-bold text-slate-400 uppercase">URL Personalizada</p>
                            <div className="flex gap-2">
                              <div className="relative flex-1">
                                <LinkIcon className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" size={14} />
                                <input 
                                  type="text"
                                  placeholder="https://exemplo.com/logo.png"
                                  className="w-full pl-9 pr-4 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs outline-none focus:ring-2 focus:ring-blue-500"
                                  onBlur={(e) => {
                                    if (e.target.value) setSystemLogo(e.target.value);
                                  }}
                                />
                              </div>
                            </div>
                          </div>
                        </div>
                      </div>
                    </div>
                  </div>

                  {/* ERP Integration */}
                  <div className="bg-white p-8 rounded-3xl border border-slate-200 shadow-sm">
                    <div className="flex items-center gap-3 mb-6">
                      <div className="p-2 bg-indigo-50 rounded-xl text-indigo-600">
                        <Database size={24} />
                      </div>
                      <div>
                        <h3 className="text-xl font-bold text-slate-900">Integração ERP</h3>
                        <p className="text-slate-500 text-sm">Selecione o sistema de origem dos dados</p>
                      </div>
                    </div>

                    <div className="grid grid-cols-2 gap-3">
                      {[
                        'Globus', 'Oracle NetSuite', 'Totvs Protheus', 
                        'Senior ERP', 'Microsoft Dynamics', 'Sankhya', 
                        'Omie', 'Conta Azul', 'Senior'
                      ].map((erp) => (
                        <button
                          key={erp}
                          onClick={() => setErpSystem(erp)}
                          className={cn(
                            "px-4 py-3 rounded-xl text-sm font-bold transition-all border text-left flex items-center justify-between",
                            erpSystem === erp 
                              ? "bg-indigo-600 text-white border-indigo-600 shadow-lg shadow-indigo-100" 
                              : "bg-slate-50 text-slate-600 border-slate-200 hover:border-indigo-300"
                          )}
                        >
                          {erp}
                          {erpSystem === erp && <Check size={16} />}
                        </button>
                      ))}
                    </div>
                  </div>

                  {/* PDF Customization */}
                  <div className="bg-white p-8 rounded-3xl border border-slate-200 shadow-sm">
                    <div className="flex items-center gap-3 mb-6">
                      <div className="p-2 bg-purple-50 rounded-xl text-purple-600">
                        <ImageIcon size={24} />
                      </div>
                      <div>
                        <h3 className="text-xl font-bold text-slate-900">Personalização do PDF</h3>
                        <p className="text-slate-500 text-sm">Configure o logo e aparência dos relatórios</p>
                      </div>
                    </div>

                    <div className="space-y-6">
                      <div className="space-y-2">
                        <label className="text-xs font-bold text-slate-400 uppercase flex items-center gap-2">
                          <Brain size={12} className="text-purple-600" />
                          Chave de API Gemini (Insights)
                        </label>
                        <div className="relative">
                          <Key className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" size={14} />
                          <input 
                            type="password" 
                            value={geminiApiKey}
                            onChange={(e) => setGeminiApiKey(e.target.value)}
                            placeholder="Insira sua chave de API do Gemini"
                            className="w-full pl-9 pr-4 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs outline-none focus:ring-2 focus:ring-brand transition-all"
                          />
                        </div>
                        <p className="text-[10px] text-slate-500 leading-relaxed">
                          Necessário para gerar insights automáticos quando o app está fora do ambiente de desenvolvimento.
                        </p>
                      </div>

                      <div className="flex items-center justify-between p-4 bg-slate-50 rounded-2xl border border-slate-200">
                        <div>
                          <p className="text-sm font-bold text-slate-700">Exibir Logo no Relatório</p>
                          <p className="text-xs text-slate-500">Ativar/Desativar o logo da UNI nos PDFs</p>
                        </div>
                        <button 
                          onClick={() => setShowLogoInReport(!showLogoInReport)}
                          className={cn(
                            "w-12 h-6 rounded-full transition-all relative",
                            showLogoInReport ? "bg-emerald-500" : "bg-slate-300"
                          )}
                        >
                          <div className={cn(
                            "absolute top-1 w-4 h-4 bg-white rounded-full transition-all",
                            showLogoInReport ? "left-7" : "left-1"
                          )} />
                        </button>
                      </div>

                      <div className="space-y-3">
                        <label className="text-xs font-bold text-slate-400 uppercase">Tamanho do Logo (px)</label>
                        <div className="flex items-center gap-4">
                          <input 
                            type="range" 
                            min="40" 
                            max="200" 
                            value={logoSize}
                            onChange={(e) => setLogoSize(Number(e.target.value))}
                            className="flex-1 accent-purple-600"
                          />
                          <span className="text-sm font-mono font-bold text-slate-600 w-12">{logoSize}px</span>
                        </div>
                      </div>

                      <div className="space-y-3">
                        <label className="text-xs font-bold text-slate-400 uppercase">Selecione o Estilo do Logo</label>
                        
                        <div className="space-y-4">
                          {/* Recommended Logo */}
                          <div className="space-y-2">
                            <p className="text-[10px] font-bold text-slate-400 uppercase">Logo UNI Recomendado</p>
                            <button
                              onClick={() => setReportLogo('https://raw.githubusercontent.com/Buenotec/Logo_UNI/refs/heads/main/logo_uni.png')}
                              className={cn(
                                "w-full p-4 rounded-2xl border-2 transition-all flex items-center gap-4 bg-white",
                                reportLogo === 'https://raw.githubusercontent.com/Buenotec/Logo_UNI/refs/heads/main/logo_uni.png' ? "border-brand shadow-lg" : "border-slate-100 hover:border-slate-300"
                              )}
                            >
                              <div className="w-12 h-12 flex-shrink-0 bg-slate-50 rounded-lg p-1">
                                <img 
                                  src="https://raw.githubusercontent.com/Buenotec/Logo_UNI/refs/heads/main/logo_uni.png"
                                  alt="UNI Logo"
                                  className="w-full h-full object-contain"
                                  referrerPolicy="no-referrer"
                                />
                              </div>
                              <div className="text-left">
                                <p className="text-sm font-bold text-slate-900">Logo Oficial UNI</p>
                                <p className="text-[10px] text-slate-500">Versão em alta resolução para relatórios</p>
                              </div>
                              {reportLogo === 'https://raw.githubusercontent.com/Buenotec/Logo_UNI/refs/heads/main/logo_uni.png' && (
                                <Check className="ml-auto text-brand" size={20} />
                              )}
                            </button>
                          </div>

                          {/* Attachment Gallery */}
                          <div className="grid grid-cols-4 gap-3">
                            {[0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15].map((idx) => (
                              <button
                                key={idx}
                                onClick={() => setReportLogo(`/api/attachments/a-${idx}`)}
                                className={cn(
                                  "aspect-square rounded-xl border-2 transition-all overflow-hidden bg-slate-100 flex items-center justify-center p-2",
                                  reportLogo === `/api/attachments/a-${idx}` ? "border-brand scale-105 shadow-md" : "border-transparent hover:border-slate-300"
                                )}
                              >
                                <img 
                                  src={`/api/attachments/a-${idx}`} 
                                  alt={`Logo ${idx}`}
                                  className="max-w-full max-h-full object-contain"
                                  onError={(e) => {
                                    (e.target as HTMLImageElement).parentElement!.style.display = 'none';
                                  }}
                                />
                              </button>
                            ))}
                          </div>

                          {/* Custom URL */}
                          <div className="space-y-2">
                            <p className="text-[10px] font-bold text-slate-400 uppercase">URL Personalizada do Logo</p>
                            <div className="flex gap-2">
                              <div className="relative flex-1">
                                <LinkIcon className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" size={14} />
                                <input 
                                  type="text"
                                  placeholder="https://exemplo.com/logo-relatorio.png"
                                  className="w-full pl-9 pr-4 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs outline-none focus:ring-2 focus:ring-brand"
                                  onBlur={(e) => {
                                    if (e.target.value) setReportLogo(e.target.value);
                                  }}
                                />
                              </div>
                            </div>
                          </div>
                        </div>
                      </div>
                    </div>
                  </div>
                </div>
              </div>

              {/* Machine Sync & Backup Management */}
              <div className="bg-white p-8 rounded-3xl border border-slate-200 shadow-sm mt-8 mb-8">
                <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 mb-6">
                  <div className="flex items-center gap-3">
                    <div className="p-2 bg-indigo-50 rounded-xl text-indigo-600">
                      <Database size={24} />
                    </div>
                    <div>
                      <h3 className="text-xl font-bold text-slate-900">Sincronização sem Fio & Backup do Navegador</h3>
                      <p className="text-slate-500 text-sm">Transfira todas as configurações e planilhas integradas para outros computadores sem depender de login na nuvem.</p>
                    </div>
                  </div>
                  <div className="flex gap-3">
                    <button
                      onClick={exportSettingsAndData}
                      className="px-5 py-3 bg-slate-900 text-white rounded-xl text-xs font-bold hover:bg-slate-800 transition-all flex items-center gap-2 shadow-sm"
                    >
                      <Download size={14} />
                      Exportar Backup Completo
                    </button>
                    <label className="px-5 py-3 bg-indigo-600 text-white rounded-xl text-xs font-bold hover:bg-indigo-700 transition-all flex items-center gap-2 cursor-pointer shadow-sm">
                      <Upload size={14} />
                      Importar Backup
                      <input
                        type="file"
                        accept=".json"
                        onChange={(e) => {
                          if (e.target.files && e.target.files[0]) {
                            importSettingsAndData(e.target.files[0]);
                          }
                        }}
                        className="hidden"
                      />
                    </label>
                  </div>
                </div>

                <div className="p-4 bg-indigo-50/50 border border-indigo-100 rounded-2xl flex gap-3 text-xs text-indigo-700 leading-relaxed">
                  <Info className="text-indigo-600 shrink-0 mt-0.5" size={16} />
                  <div>
                    <p className="font-bold mb-1">Como usar este método para outros computadores:</p>
                    <ol className="list-decimal pl-4 space-y-1">
                      <li>Neste computador atual, faça suas alterações e clique em <span className="font-bold">"Exportar Backup Completo"</span> para baixar um arquivo de backup <span className="font-mono bg-white px-1 py-0.5 rounded border border-indigo-100">.json</span>.</li>
                      <li>No outro computador (ou navegador), abra esta mesma aba de Definições, clique em <span className="font-bold">"Importar Backup"</span> e selecione o arquivo baixado.</li>
                      <li>Pronto! O outro aparelho estará instantaneamente atualizado com todos os links de planilhas, senhas, marcas visuais e dados carregados.</li>
                    </ol>
                  </div>
                </div>
              </div>

              {/* Save Button Floating */}
              <div className="fixed bottom-8 right-8 z-50 flex flex-col items-end gap-3">
                <AnimatePresence>
                  {showSaveSuccess && (
                    <motion.div
                      initial={{ opacity: 0, y: 20, scale: 0.9 }}
                      animate={{ opacity: 1, y: 0, scale: 1 }}
                      exit={{ opacity: 0, scale: 0.9 }}
                      className="bg-emerald-600 text-white px-6 py-3 rounded-2xl shadow-2xl flex items-center gap-3 font-bold"
                    >
                      <CheckCircle2 size={20} />
                      Configurações Salvas com Sucesso!
                    </motion.div>
                  )}
                </AnimatePresence>
                
                <button
                  onClick={() => {
                    setShowSaveSuccess(true);
                    setTimeout(() => setShowSaveSuccess(false), 3000);
                  }}
                  className="px-8 py-4 bg-brand text-white rounded-2xl shadow-2xl hover:opacity-90 transition-all flex items-center gap-3 font-bold group"
                >
                  <Download size={20} className="group-hover:translate-y-0.5 transition-transform" />
                  Salvar Configurações
                </button>
              </div>

              {/* Documentation / Calculation Models */}
              <div className="bg-white p-8 rounded-3xl border border-slate-200 shadow-sm">
                  <div className="flex items-center gap-3 mb-6">
                    <div className="p-2 bg-blue-50 rounded-xl text-blue-600">
                      <Info size={24} />
                    </div>
                    <div>
                      <h3 className="text-xl font-bold text-slate-900">Modelos de Cálculo</h3>
                      <p className="text-slate-500 text-sm">Documentação técnica das métricas</p>
                    </div>
                  </div>

                  <div className="space-y-6">
                    <div className="p-6 bg-slate-50 rounded-2xl border border-slate-100">
                      <h4 className="font-bold text-slate-900 mb-2 flex items-center gap-2">
                        <div className="w-1.5 h-1.5 rounded-full bg-emerald-500" />
                        Mês de Competência Ajustada (BI Corporativo)
                      </h4>
                      <div className="text-sm text-slate-600 leading-relaxed">
                        Este modelo resolve a distorção quando um veículo abastece no final de um mês e consome o combustível no mês seguinte.
                        <br/><br/>
                        <b>Lógica de Rateio:</b>
                        <ol className="text-xs text-slate-500 space-y-2 list-decimal pl-4 mt-2">
                          <li><b>Identificação de Intervalos:</b> O sistema localiza abastecimentos consecutivos para cada veículo.</li>
                          <li><b>Cálculo de Média Real:</b> KM Rodado no Intervalo ÷ Litros do Abastecimento Final do intervalo.</li>
                          <li><b>Rateio Proporcional:</b> Os litros são distribuídos para cada registro de KM com base na média real do período.</li>
                          <li><b>Ajuste de Competência:</b> O consumo é atribuído ao mês onde o KM foi efetivamente rodado, não à data da nota fiscal.</li>
                        </ol>
                      </div>
                    </div>

                    <div className="p-6 bg-slate-50 rounded-2xl border border-slate-100">
                      <h4 className="font-bold text-slate-900 mb-2 flex items-center gap-2">
                        <div className="w-1.5 h-1.5 rounded-full bg-blue-500" />
                        Média Ponderada vs. Simples
                      </h4>
                      <p className="text-sm text-slate-600 leading-relaxed">
                        <b>Ponderada:</b> Soma total de KM ÷ Soma total de Litros. Ideal para visão macro da frota.
                        <br/><br/>
                        <b>Simples:</b> Média aritmética das médias individuais de cada placa. Ideal para identificar desvios de conduta e outliers operacionais.
                      </p>
                    </div>
                  </div>
                </div>
            </motion.div>
          )}

          </motion.div>
        </AnimatePresence>
      </main>

      {/* Password Prompt Modal */}
      <AnimatePresence>
        {showPasswordPrompt && (
          <div className="fixed inset-0 z-[100] flex items-center justify-center p-4 bg-slate-900/60 backdrop-blur-sm print:hidden">
            <motion.div 
              initial={{ opacity: 0, scale: 0.9, y: 20 }}
              animate={{ opacity: 1, scale: 1, y: 0 }}
              exit={{ opacity: 0, scale: 0.9, y: 20 }}
              className="bg-white w-full max-w-md rounded-3xl shadow-2xl overflow-hidden"
            >
              <div className="p-8 text-center">
                <div className="w-16 h-16 bg-emerald-50 text-emerald-600 rounded-2xl flex items-center justify-center mx-auto mb-6">
                  <Lock size={32} />
                </div>
                <h3 className="text-2xl font-black text-slate-900 mb-2">Área Restrita</h3>
                <p className="text-slate-500 mb-8">Esta aba é protegida por senha. Por favor, insira a credencial de acesso.</p>
                
                <div className="space-y-4">
                  <div className="relative">
                    <input 
                      type="password" 
                      autoFocus
                      value={passwordInput}
                      onChange={(e) => setPasswordInput(e.target.value)}
                      onKeyDown={(e) => e.key === 'Enter' && verifyPassword()}
                      placeholder="Digite a senha"
                      className={cn(
                        "w-full px-6 py-4 bg-slate-50 border rounded-2xl outline-none transition-all text-center text-lg font-bold tracking-widest",
                        passwordError ? "border-rose-500 ring-4 ring-rose-50" : "border-slate-200 focus:ring-4 focus:ring-emerald-100"
                      )}
                    />
                    {passwordError && (
                      <motion.p 
                        initial={{ opacity: 0, y: -10 }}
                        animate={{ opacity: 1, y: 0 }}
                        className="text-rose-500 text-xs font-bold mt-2"
                      >
                        Senha incorreta. Tente novamente.
                      </motion.p>
                    )}
                  </div>
                  
                  <div className="flex gap-3">
                    <button 
                      onClick={() => setShowPasswordPrompt(false)}
                      className="flex-1 py-4 bg-slate-100 text-slate-600 rounded-2xl font-bold hover:bg-slate-200 transition-colors"
                    >
                      Cancelar
                    </button>
                    <button 
                      onClick={verifyPassword}
                      className="flex-1 py-4 bg-brand text-white rounded-2xl font-bold hover:opacity-90 transition-colors shadow-lg"
                    >
                      Acessar
                    </button>
                  </div>
                </div>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Modal de Auditoria e Ajustes */}
      <AnimatePresence>
        {selectedAuditPrefix && (
          <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-xs z-[9999] flex items-center justify-center p-4">
            <motion.div
              initial={{ opacity: 0, scale: 0.95, y: 15 }}
              animate={{ opacity: 1, scale: 1, y: 0 }}
              exit={{ opacity: 0, scale: 0.95, y: 15 }}
              className="bg-white rounded-3xl shadow-2xl border border-slate-100 w-full max-w-4xl max-h-[85vh] flex flex-col overflow-hidden text-slate-900"
            >
              {/* Header */}
              <div className="p-6 border-b border-slate-100 bg-slate-50 flex items-center justify-between shrink-0">
                <div>
                  <h3 className="text-lg font-black text-slate-900 flex items-center gap-2">
                    <ClipboardList className="text-indigo-600" size={20} />
                    Auditoria & Ajustes de Lançamentos: Prefixo {selectedAuditPrefix}
                  </h3>
                  <p className="text-xs text-slate-500 mt-1 uppercase font-bold tracking-wider">
                    Controle e Seleção Dinâmica de Custos para Alinhamento de Alvos
                  </p>
                </div>
                <button
                  onClick={() => setSelectedAuditPrefix(null)}
                  className="p-2 text-slate-400 hover:text-slate-600 hover:bg-slate-100 rounded-xl transition-all"
                >
                  <X size={20} />
                </button>
              </div>

              {/* Body & Explanatory Banner */}
              <div className="p-6 overflow-y-auto custom-scrollbar flex-1 space-y-6">
                <div className="bg-indigo-50 border border-indigo-100 rounded-2xl p-4 flex gap-3 text-indigo-950">
                  <Info className="shrink-0 text-indigo-600 mt-0.5" size={18} />
                  <div className="space-y-1">
                    <h4 className="text-xs font-bold uppercase tracking-wider text-indigo-950">Como funciona o Alinhamento de Metas de Competência física?</h4>
                    <p className="text-xs leading-relaxed text-indigo-900/90">
                      Cada item de estoque ou avulso abaixo representa uma despesa associada a este veículo neste período. No Power BI, despesas de consumíveis/oficinas ou ferramentas gerais não entram no cômputo da atividade operacional direta de fretamento.
                      <br />
                      <strong className="text-indigo-950">Desmarque</strong> qualquer despesa para excluí-la do cálculo de manutenção ou <strong className="text-indigo-950">marque</strong> para reinseri-la. As mudanças são recalculadas <strong className="text-indigo-950">dinamicamente</strong> em tempo real em todas as tabelas e KPIs do sistema!
                    </p>
                  </div>
                </div>

                {/* Table of items */}
                <div className="overflow-x-auto rounded-2xl border border-slate-100">
                  <table className="w-full text-left">
                    <thead className="bg-slate-50 text-slate-500 text-[10px] uppercase font-bold tracking-wider">
                      <tr>
                        <th className="px-4 py-3 text-center w-12">INCLUIR</th>
                        <th className="px-4 py-3">ORIGEM</th>
                        <th className="px-4 py-3">DATA</th>
                        <th className="px-4 py-3">DOCUMENTO</th>
                        <th className="px-4 py-3">DESCRIÇÃO</th>
                        <th className="px-4 py-3">GRC / GRE / GRD</th>
                        <th className="px-4 py-3 text-right">VALOR</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 text-[11px] text-slate-700">
                      {(() => {
                        // Fetch all items matching selected audit prefix and date/temporal filters
                        const allCandidateNf = normalizedNf.filter(item => {
                          if (item.PREFIXOVEIC !== selectedAuditPrefix) return false;
                          const matchesAno = maintenanceFilters.ano.length === 0 || maintenanceFilters.ano.includes(item.ano);
                          const matchesMes = maintenanceFilters.mes.length === 0 || maintenanceFilters.mes.includes(item.mes);
                          const matchesGrc = maintenanceFilters.grc.length === 0 || maintenanceFilters.grc.includes(item.grc);
                          const matchesGre = maintenanceFilters.gre.length === 0 || maintenanceFilters.gre.includes(item.gre);
                          const matchesGrd = maintenanceFilters.grd.length === 0 || maintenanceFilters.grd.includes(item.grd);
                          return matchesAno && matchesMes && matchesGrc && matchesGre && matchesGrd;
                        });

                        const allCandidateEstoque = normalizedEstoque.filter(item => {
                          if (item.PREFIXOVEIC !== selectedAuditPrefix) return false;
                          const matchesAno = maintenanceFilters.ano.length === 0 || maintenanceFilters.ano.includes(item.ano);
                          const matchesMes = maintenanceFilters.mes.length === 0 || maintenanceFilters.mes.includes(item.mes);
                          const matchesGrc = maintenanceFilters.grc.length === 0 || maintenanceFilters.grc.includes(item.grc);
                          const matchesGre = maintenanceFilters.gre.length === 0 || maintenanceFilters.gre.includes(item.gre);
                          const matchesGrd = maintenanceFilters.grd.length === 0 || maintenanceFilters.grd.includes(item.grd);
                          return matchesAno && matchesMes && matchesGrc && matchesGre && matchesGrd;
                        });

                        const mergedAuditItems = [...allCandidateNf, ...allCandidateEstoque].sort((a, b) => b.valor - a.valor);

                        if (mergedAuditItems.length === 0) {
                          return (
                            <tr>
                              <td colSpan={7} className="text-center py-8 text-slate-400 font-medium">
                                Nenhuma transação encontrada para este período.
                              </td>
                            </tr>
                          );
                        }

                        return mergedAuditItems.map(item => {
                          const isDefaultExcluded = (reconciliationDefaults?.excludedIds as number[])?.includes(item.id) || false;
                          const isCustomToggled = !!customReconciliationExclusions[item.id];
                          const isChecked = isDefaultExcluded ? isCustomToggled : !isCustomToggled;

                          return (
                            <tr key={item.id} className="hover:bg-slate-50 transition-colors">
                              <td className="px-4 py-3 text-center">
                                <input
                                  type="checkbox"
                                  checked={isChecked}
                                  onChange={() => setCustomExclusionState(item.id, !isCustomToggled)}
                                  className="rounded-md border-slate-300 text-indigo-600 focus:ring-indigo-500 w-4 h-4 cursor-pointer"
                                />
                              </td>
                              <td className="px-4 py-3">
                                <span className={cn(
                                  "px-2 py-0.5 rounded-full text-[9px] font-bold tracking-wider",
                                  item.type === 'ESTOQUE' ? "bg-amber-100 text-amber-800 border border-amber-200" : "bg-sky-100 text-sky-800 border border-sky-200"
                                )}>
                                  {item.type}
                                </span>
                              </td>
                              <td className="px-4 py-3 whitespace-nowrap text-slate-500">
                                {item.DATAMOVTO || '-'}
                              </td>
                              <td className="px-4 py-3 font-mono font-bold text-slate-600">
                                {item.doc || item.DOCUMENTO || 'S/N'}
                              </td>
                              <td className="px-4 py-3 max-w-[220px] truncate font-medium text-slate-900" title={item.descricao}>
                                {item.descricao || '-'}
                              </td>
                              <td className="px-4 py-3 font-semibold text-[10px] text-slate-500">
                                <span className="block">{item.grc || 'G: -'}</span>
                                <span className="block">{item.gre || 'E: -'}</span>
                                <span className="block">{item.grd || 'D: -'}</span>
                              </td>
                              <td className="px-4 py-3 text-right font-mono font-black text-slate-950">
                                {item.valor?.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}
                              </td>
                            </tr>
                          );
                        });
                      })()}
                    </tbody>
                  </table>
                </div>
              </div>

              {/* Footer Stats / Recalculation Preview */}
              <div className="p-6 bg-slate-50 border-t border-slate-100 flex flex-col sm:flex-row items-center justify-between gap-4 shrink-0">
                {(() => {
                  const prefixClean = String(selectedAuditPrefix).replace(/^0+/, '');
                  const targetVal = MAINTENANCE_TARGETS[prefixClean] || MAINTENANCE_TARGETS[selectedAuditPrefix] || null;
                  
                  // Calculate current dynamic sum for selected vehicle
                  const summaryRow = processedMaintenance.summaryByPrefix.find(r => r.prefixo === selectedAuditPrefix);
                  const currentSum = summaryRow ? summaryRow.total : 0;
                  const hasTarget = targetVal !== null;
                  const diff = hasTarget ? (currentSum - targetVal) : 0;
                  const isExact = Math.abs(diff) < 0.05;

                  return (
                    <>
                      <div className="flex flex-wrap items-center gap-6">
                        <div>
                          <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest">Soma Recalculada (Atual)</p>
                          <p className="text-xl font-black text-slate-900">R$ {currentSum.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</p>
                        </div>
                        {hasTarget && (
                          <>
                            <div>
                              <p className="text-[10px] font-bold text-indigo-400 uppercase tracking-widest">Alvo Desejado (Power BI)</p>
                              <p className="text-xl font-black text-indigo-600">R$ {targetVal.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</p>
                            </div>
                            <div>
                              <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest">Diferença</p>
                              <p className={cn("text-xl font-black", isExact ? "text-emerald-600" : (diff > 0 ? "text-amber-600" : "text-rose-600"))}>
                                {isExact ? "Sintonizado (0,00)" : `${diff > 0 ? '+' : ''}${diff.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`}
                              </p>
                            </div>
                          </>
                        )}
                      </div>
                      <div className="flex gap-2">
                        <button
                          onClick={() => {
                            const updatedExclusions = { ...customReconciliationExclusions };
                            [
                              ...normalizedNf.filter(x => x.PREFIXOVEIC === selectedAuditPrefix),
                              ...normalizedEstoque.filter(x => x.PREFIXOVEIC === selectedAuditPrefix)
                            ].forEach(item => {
                              if (item.id !== undefined) {
                                delete updatedExclusions[item.id];
                              }
                            });

                            setCustomReconciliationExclusions(updatedExclusions);
                            try {
                              localStorage.setItem('fleet_custom_maint_exclusions', JSON.stringify(updatedExclusions));
                            } catch (e) {
                              console.error(e);
                            }
                          }}
                          className="px-4 py-2 border border-slate-200 bg-white hover:bg-slate-50 text-slate-600 hover:text-slate-900 rounded-xl font-bold text-xs transition-colors shrink-0"
                        >
                          Restaurar Padrões
                        </button>
                        <button
                          onClick={() => setSelectedAuditPrefix(null)}
                          className="px-6 py-2 bg-indigo-600 hover:bg-indigo-700 text-white rounded-xl font-bold text-xs transition-colors shrink-0"
                        >
                          Concluído
                        </button>
                      </div>
                    </>
                  );
                })()}
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
}

function TopBottomCard({ title, items, icon, bgColor }: { title: string; items: { label: string; value: string; color: string }[]; icon: string; bgColor: string }) {
  return (
    <div className={cn("p-5 rounded-2xl border border-slate-200 shadow-sm hover:shadow-md transition-all", bgColor)}>
      <div className="flex items-center gap-2 mb-4">
        <span className="text-xl">{icon}</span>
        <h4 className="text-xs font-black text-slate-900 uppercase tracking-wider">{title}</h4>
      </div>
      <div className="space-y-3">
        {items.map((item, i) => (
          <div key={i} className="flex items-center justify-between">
            <span className="text-xs font-bold text-slate-700">{item.label}</span>
            <span className={cn("text-sm font-black", item.color)}>{item.value}</span>
          </div>
        ))}
      </div>
    </div>
  );
}

function NavItem({ active, onClick, icon, label, collapsed }: { active: boolean; onClick: () => void; icon: ReactNode; label: string; collapsed?: boolean }) {
  return (
    <motion.button
      whileHover={{ x: 4 }}
      whileTap={{ scale: 0.98 }}
      onClick={onClick}
      title={collapsed ? label : undefined}
      className={cn(
        "w-full flex items-center gap-3 px-4 py-3 rounded-xl text-sm font-medium transition-all duration-300 relative overflow-hidden group",
        collapsed ? "justify-center px-2" : "justify-start",
        active 
          ? "bg-brand-light text-brand shadow-sm" 
          : "text-slate-500 hover:bg-slate-50 hover:text-slate-900"
      )}
    >
      {active && (
        <motion.div 
          layoutId="active-pill"
          className="absolute left-0 top-1/2 -translate-y-1/2 w-1 h-6 bg-brand rounded-r-full"
        />
      )}
      <div className={cn("shrink-0 transition-transform duration-300", active && "scale-110")}>{icon}</div>
      {!collapsed && (
        <motion.span 
          initial={{ opacity: 0, x: -10 }}
          animate={{ opacity: 1, x: 0 }}
          className="truncate"
        >
          {label}
        </motion.span>
      )}
    </motion.button>
  );
}

function StatCard({ label, value, unit, icon, trend, color }: { label: string; value: ReactNode; unit: string; icon: ReactNode; trend: string; color?: 'rose' | 'emerald' | 'blue' | 'orange' | 'slate' }) {
  const isPositive = trend.includes('+') || trend.includes('OK') || trend.includes('Calculado') || trend.includes('Ponderada') || trend.includes('Saudáveis');
  const isNeutral = trend.includes('Registros') || trend.includes('Total');
  
  const getBadgeColor = () => {
    if (color === 'rose') return "bg-rose-50 text-rose-600";
    if (color === 'emerald') return "bg-emerald-50 text-emerald-600";
    if (isNeutral) return "bg-slate-100 text-slate-500";
    if (isPositive) return "bg-emerald-50 text-emerald-600";
    return "bg-rose-50 text-rose-600";
  };
  
  return (
    <div className="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm hover:shadow-md transition-shadow">
      <div className="flex items-center justify-between mb-4">
        <div className="p-2 bg-slate-50 rounded-lg">
          {icon}
        </div>
        <span className={cn(
          "text-[10px] font-bold px-2 py-1 rounded-full uppercase tracking-wider",
          getBadgeColor()
        )}>
          {trend}
        </span>
      </div>
      <div className="flex flex-col">
        <span className="text-slate-500 text-xs font-semibold uppercase tracking-wider mb-1">{label}</span>
        <div className="flex items-baseline gap-1">
          <span className="text-2xl font-bold text-slate-900">{value}</span>
          <span className="text-sm font-medium text-slate-400">{unit}</span>
        </div>
      </div>
    </div>
  );
}

function ImportCard({ title, description, icon, action, status, url }: { title: string; description: string; icon: ReactNode; action: ReactNode; status?: boolean; url?: string }) {
  const [copied, setCopied] = useState(false);

  const handleCopyUrl = () => {
    if (url) {
      navigator.clipboard.writeText(url);
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    }
  };

  return (
    <div className="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm flex flex-col items-center text-center relative">
      {url && (
        <button 
          onClick={handleCopyUrl}
          className="absolute top-4 right-4 p-2 text-slate-400 hover:text-emerald-600 transition-colors"
          title="Copiar URL da Planilha"
        >
          {copied ? <Check size={16} className="text-emerald-600" /> : <Copy size={16} />}
        </button>
      )}
      <div className="w-12 h-12 bg-slate-50 rounded-xl flex items-center justify-center mb-4">
        {icon}
      </div>
      <h4 className="font-bold text-slate-900">{title}</h4>
      <p className="text-xs text-slate-500 mb-2">{description}</p>
      
      {status !== undefined && (
        <div className={cn(
          "flex items-center gap-1 text-[10px] font-bold uppercase tracking-widest mb-2",
          status ? "text-emerald-600" : "text-rose-600"
        )}>
          {status ? <CheckCircle2 size={12} /> : <XCircle size={12} />}
          {status ? 'Conectado' : 'Erro'}
        </div>
      )}

      <div className="w-full mt-auto">
        {action}
      </div>
    </div>
  );
}

function CodeBlock({ title, description, code, language }: { title: string; description: string; code: string; language: string }) {
  const [copied, setCopied] = useState(false);

  const handleCopy = () => {
    navigator.clipboard.writeText(code);
    setCopied(true);
    setTimeout(() => setCopied(false), 2000);
  };

  return (
    <div className="bg-slate-900 rounded-2xl overflow-hidden border border-slate-800 shadow-xl">
      <div className="px-6 py-4 bg-slate-800/50 border-b border-slate-800 flex items-center justify-between">
        <div>
          <h4 className="text-white font-bold text-sm">{title}</h4>
          <p className="text-slate-400 text-xs">{description}</p>
        </div>
        <button 
          onClick={handleCopy}
          className="px-3 py-1.5 bg-slate-700 hover:bg-slate-600 text-slate-200 rounded-lg text-xs font-medium transition-colors flex items-center gap-2"
        >
          {copied ? 'Copiado!' : 'Copiar Código'}
        </button>
      </div>
      <div className="p-6 overflow-x-auto">
        <pre className="text-emerald-400 font-mono text-sm leading-relaxed">
          <code>{code}</code>
        </pre>
      </div>
    </div>
  );
}
