
import express from "express";
import { createServer as createViteServer } from "vite";
import path from "path";

import fs from "fs";
import Database from "better-sqlite3";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import { GoogleGenAI } from "@google/genai";
import "dotenv/config";

const MONTH_NAMES = [
  'janeiro', 'fevereiro', 'março', 'abril', 'maio', 'junho',
  'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro'
];



// Database initialization with corruption/malformed file self-repair
const dbPath = path.join(process.cwd(), "maintenance.db");
let db: Database.Database;

function deleteDatabaseFile() {
  try {
    if (fs.existsSync(dbPath)) {
      console.warn(`[Database] Deleting malformed/corrupted database file at ${dbPath}`);
      fs.unlinkSync(dbPath);
    }
  } catch (unlinkErr) {
    console.error("[Database] Failed to delete database file:", unlinkErr);
  }
}

function initDb() {
  try {
    db = new Database(dbPath);
    // Dynamic schema migration: Drop maintenance table if it contains the old UNIQUE constraint
    const tblSchema = db.prepare("SELECT sql FROM sqlite_master WHERE type='table' AND name='maintenance'").get() as any;
    if (tblSchema && tblSchema.sql.includes('UNIQUE')) {
      console.log("[Migration] Old database table schema with UNIQUE constraint detected. Recreating table to preserve duplicate invoice lines...");
      db.exec("DROP TABLE IF EXISTS maintenance");
    }
  } catch (migError: any) {
    const isMalformed = migError.message && (
      migError.message.includes("malformed") || 
      migError.message.includes("corrupt") || 
      migError.message.includes("disk image") ||
      migError.code === "SQLITE_CORRUPT"
    );
    if (isMalformed) {
      console.error("[Database] Malformed database detected during setup. Recreating a fresh database file...", migError);
      deleteDatabaseFile();
      db = new Database(dbPath);
    } else {
      console.error("Failed to check or perform database schema migration:", migError);
      // Ensure we have a db instance anyway
      if (!db) {
        db = new Database(dbPath);
      }
    }
  }

  try {
    db.exec(`
      CREATE TABLE IF NOT EXISTS maintenance (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        type TEXT,
        prefix TEXT,
        date TEXT,
        document TEXT,
        quantity REAL,
        value REAL,
        discount REAL,
        nf TEXT,
        os TEXT,
        material_code TEXT,
        material_desc TEXT,
        grc_code TEXT,
        grc_desc TEXT,
        gre_code TEXT,
        gre_desc TEXT,
        grd_code TEXT,
        grd_desc TEXT,
        classification TEXT,
        month_year TEXT,
        month_year_order TEXT,
        year TEXT,
        month_name TEXT,
        company_code TEXT,
        branch_code TEXT,
        supplier_num TEXT,
        supplier_name TEXT,
        service TEXT,
        material_avulso_code TEXT,
        ncm_code TEXT,
        original_desc TEXT,
        historico TEXT,
        codigogrc TEXT,
        codigogre TEXT,
        codigogrd TEXT
      )
    `);
  } catch (schemaError: any) {
    console.error("Failed to execute database schema creation:", schemaError);
    const isMalformed = schemaError.message && (
      schemaError.message.includes("malformed") || 
      schemaError.message.includes("corrupt") || 
      schemaError.message.includes("disk image") ||
      schemaError.code === "SQLITE_CORRUPT"
    );
    if (isMalformed) {
      deleteDatabaseFile();
      db = new Database(dbPath);
      db.exec(`
        CREATE TABLE IF NOT EXISTS maintenance (
          id INTEGER PRIMARY KEY AUTOINCREMENT,
          type TEXT,
          prefix TEXT,
          date TEXT,
          document TEXT,
          quantity REAL,
          value REAL,
          discount REAL,
          nf TEXT,
          os TEXT,
          material_code TEXT,
          material_desc TEXT,
          grc_code TEXT,
          grc_desc TEXT,
          gre_code TEXT,
          gre_desc TEXT,
          grd_code TEXT,
          grd_desc TEXT,
          classification TEXT,
          month_year TEXT,
          month_year_order TEXT,
          year TEXT,
          month_name TEXT,
          company_code TEXT,
          branch_code TEXT,
          supplier_num TEXT,
          supplier_name TEXT,
          service TEXT,
          material_avulso_code TEXT,
          ncm_code TEXT,
          original_desc TEXT,
          historico TEXT,
          codigogrc TEXT,
          codigogre TEXT,
          codigogrd TEXT
        )
      `);
    }
  }
}

initDb();

// Config file for OneDrive/Google Sheets URLs
const CONFIG_FILE = path.join(process.cwd(), "app_config.json");
const DEFAULT_CONFIG = { 
  oneDriveUrl: "https://1drv.ms/f/c/993c15d8c13fa4d2/IgCPEFS-TLtST7TdOTygegK2AdVt7xbxCXRKjqzNX0_ZTGY?e=Dch8IB",
  estoqueUrl: "https://docs.google.com/spreadsheets/d/11USLGKuFlRBNlLTyhA4GShWNadS0dCjCfhsYeoRY6Kc/export?format=csv&gid=1738303277",
  nfAvulsoUrl: "https://docs.google.com/spreadsheets/d/1UYf0yEvWDZ-yvdvYyH-lR_dOIbAKE_bWUiUCHV47IKc/export?format=csv&gid=903833010"
};

if (!fs.existsSync(CONFIG_FILE)) {
  fs.writeFileSync(CONFIG_FILE, JSON.stringify(DEFAULT_CONFIG, null, 2));
}

function getAppConfig() {
  try {
    const config = JSON.parse(fs.readFileSync(CONFIG_FILE, 'utf8'));
    let migrated = false;
    
    // Auto-migrate old OneDrive URLs to standardized Google Sheets URLs if they are still configured
    if (config.estoqueUrl && (config.estoqueUrl.includes("1drv.ms") || config.estoqueUrl.includes("onedrive") || config.estoqueUrl === "https://1drv.ms/x/c/993c15d8c13fa4d2/IQCLJmHIruf-SpjNT-oYM0sUAQlbjWDjfqImPuarNKVw7tY?e=wmh0so")) {
      config.estoqueUrl = DEFAULT_CONFIG.estoqueUrl;
      migrated = true;
    }
    if (config.nfAvulsoUrl && (config.nfAvulsoUrl.includes("1drv.ms") || config.nfAvulsoUrl.includes("onedrive") || config.nfAvulsoUrl === "https://1drv.ms/x/c/993c15d8c13fa4d2/IQDyy5WliyRCR6EpL5HiOm9qAZ-3jCNe-kW7lT7vQFB-dqU?e=d1DGYs")) {
      config.nfAvulsoUrl = DEFAULT_CONFIG.nfAvulsoUrl;
      migrated = true;
    }
    
    // Auto-migrate old Gviz URLs to standardized export URLs for complete numeric data
    if (config.estoqueUrl && config.estoqueUrl.includes("gviz/tq")) {
      config.estoqueUrl = DEFAULT_CONFIG.estoqueUrl;
      migrated = true;
    }
    if (config.nfAvulsoUrl && config.nfAvulsoUrl.includes("gviz/tq")) {
      config.nfAvulsoUrl = DEFAULT_CONFIG.nfAvulsoUrl;
      migrated = true;
    }
    
    if (migrated) {
      fs.writeFileSync(CONFIG_FILE, JSON.stringify(config, null, 2));
      console.log("[Migration] Config file migrated to new Google Sheets URLs.");
    }
    
    return { ...DEFAULT_CONFIG, ...config };
  } catch (e) {
    return DEFAULT_CONFIG;
  }
}

function saveAppConfig(config: any) {
  fs.writeFileSync(CONFIG_FILE, JSON.stringify(config, null, 2));
}

// Auto boot-sync if DB is empty
try {
  const rowCountResult = db.prepare("SELECT COUNT(*) as total FROM maintenance").get() as { total: number };
  if (rowCountResult && rowCountResult.total === 0) {
    console.log("Banco de dados SQLite de manutenção vazio na inicialização. Iniciando sincronização em background...");
    setTimeout(async () => {
      try {
        const config = getAppConfig();
        if (config.estoqueUrl) {
          console.log("[Boot Sync] Iniciando download de Estoque...");
          const data = await fetchAndParseOneDrive(config.estoqueUrl);
          processMaintenanceData(data, 'estoque');
          console.log(`[Boot Sync] Carregados ${data.length} registros de estoque com sucesso!`);
        }
        if (config.nfAvulsoUrl) {
          console.log("[Boot Sync] Iniciando download de NF Avulso...");
          const data = await fetchAndParseOneDrive(config.nfAvulsoUrl);
          processMaintenanceData(data, 'nf');
          console.log(`[Boot Sync] Carregados ${data.length} registros de NF Avulso com sucesso!`);
        }
      } catch (bootErr: any) {
        console.error("[Boot Sync Error] Falha na sincronização inicial em background:", bootErr.message || bootErr);
      }
    }, 1000); // Wait 1 second after database structure initialization
  } else {
    console.log(`Banco de dados SQLite carregado. Contém ${rowCountResult?.total || 0} registros.`);
  }
} catch (cntErr: any) {
  console.error("Falha ao checar registros existentes no banco de dados:", cntErr);
}

async function getOneDriveDownloadBuffer(sharedUrl: string): Promise<Buffer> {
  const UA = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/114.0.0.0 Safari/537.36';
  
  try {
    const r1 = await fetch(sharedUrl, { 
      headers: { 'User-Agent': UA }, 
      redirect: 'manual' 
    });
    
    if (r1.status >= 400) {
      throw new Error(`OneDrive step 1 failed: ${r1.status} ${r1.statusText}`);
    }
    
    let loc1 = r1.headers.get("location");
    if (!loc1) {
      loc1 = sharedUrl;
    }
    
    if (loc1.includes('?')) {
      loc1 = loc1.replace('?', '?download=1&');
    } else {
      loc1 += '?download=1';
    }
    
    let cookie1 = r1.headers.get("set-cookie") || "";
    
    const r2 = await fetch(loc1, { 
      headers: { 'User-Agent': UA, 'Cookie': cookie1 }, 
      redirect: 'manual' 
    });
    
    if (r2.status === 200) {
      return Buffer.from(await r2.arrayBuffer());
    }
    
    if (r2.status >= 300 && r2.status < 400) {
      let loc2 = r2.headers.get("location") || "";
      if (loc2.startsWith("/")) {
         const u = new URL(loc1);
         loc2 = u.origin + loc2;
      }
      let cookie2 = (cookie1 + "; " + (r2.headers.get("set-cookie") || "")).replace(/;/g, '; ');
      const r3 = await fetch(loc2, { 
        headers: { 'User-Agent': UA, 'Cookie': cookie2 } 
      });
      
      if (!r3.ok) throw new Error(`OneDrive Download failed: ${r3.status} ${r3.statusText}`);
      return Buffer.from(await r3.arrayBuffer());
    }
    
    throw new Error(`OneDrive step 2 failed: ${r2.status} ${r2.statusText}`);
  } catch (error: any) {
    throw new Error(`OneDrive fetch failed: ${error.message}`);
  }
}

async function fetchUrlBuffer(url: string): Promise<Buffer> {
  const isGoogleSheets = url.includes("docs.google.com");
  const isOneDrive = url.includes("1drv.ms") || url.includes("sharepoint.com") || url.includes("onedrive.live.com");
  
  if (isGoogleSheets) {
    const separator = url.includes('?') ? '&' : '?';
    const cacheBustedUrl = `${url}${separator}_t=${Date.now()}`;
    console.log(`[Buffer Fetch] Fetching Google Sheets with cache buster: ${cacheBustedUrl}`);
    const res = await fetch(cacheBustedUrl);
    if (!res.ok) {
      throw new Error(`Google Sheets fetch failed: ${res.status} ${res.statusText}`);
    }
    return Buffer.from(await res.arrayBuffer());
  }
  
  if (isOneDrive) {
    return getOneDriveDownloadBuffer(url);
  }
  
  // Default/fallback direct fetch
  console.log(`[Buffer Fetch] Fetching URL directly: ${url}`);
  const res = await fetch(url);
  if (!res.ok) {
    throw new Error(`Fetch failed: ${res.status} ${res.statusText}`);
  }
  return Buffer.from(await res.arrayBuffer());
}

async function fetchAndParseOneDrive(url: string) {
  console.log(`Fetching from standardized URL: ${url}`);
  const buffer = await fetchUrlBuffer(url);
  
  // Try to parse as Excel first if it looks like one, or based on URL
  if (url.includes('/x/') || url.toLowerCase().endsWith('.xlsx') || url.includes('format=xlsx')) {
    const workbook = XLSX.read(buffer, { type: 'buffer' });
    const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
    return XLSX.utils.sheet_to_json(firstSheet);
  }
  
  // Fallback to CSV
  const content = buffer.toString('utf8');
  let results = Papa.parse(content, { header: true, skipEmptyLines: true, delimiter: ';' });
  if (results.data.length > 0 && !(results.data[0] as any).DATAMOVTO && !(results.data[0] as any).DOCUMENTO && !(results.data[0] as any).vlr_total) {
    results = Papa.parse(content, { header: true, skipEmptyLines: true, delimiter: ',' });
  }
  return results.data;
}

const insertMaintenanceStmt = db.prepare(`
  INSERT OR IGNORE INTO maintenance (
    type, prefix, date, document, quantity, value, discount, nf, os, 
    material_code, material_desc, grc_desc, gre_desc, grd_desc, classification, month_year, year, month_name, 
    month_year_order, company_code, branch_code, supplier_num, supplier_name, service, 
    material_avulso_code, ncm_code, original_desc, historico, codigogrc, codigogre, codigogrd
  ) VALUES (
    ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
  )
`);

function parseCorruptedNumeric(valStr: any): number {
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
}

const normalizeCompare = (str: string) => {
  return String(str || '')
    .trim()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "") // Remove accents
    .toUpperCase()
    .replace(/[^A-Z0-9]/g, ''); // Keep only letters and digits
};

function processMaintenanceData(data: any[], forcedType?: 'nf' | 'estoque') {
  if (forcedType) {
    db.prepare("DELETE FROM maintenance WHERE type = ?").run(forcedType);
    console.log(`[Database Clear] Deleted existing records of type '${forcedType}' before fresh sync.`);
    
    // Reset SQLite auto-increment sequence if table is empty to keep IDs stable
    try {
      const rowCountResult = db.prepare("SELECT COUNT(*) as total FROM maintenance").get() as { total: number };
      if (rowCountResult && rowCountResult.total === 0) {
        db.exec("DELETE FROM sqlite_sequence WHERE name = 'maintenance'");
        console.log("[Database Sequence Reset] sqlite_sequence cleared as database is now completely empty.");
      }
    } catch (seqError) {
      console.warn("Failed to reset sqlite_sequence:", seqError);
    }
  }

  const uniqueKeys = new Set<string>();

  const transaction = db.transaction((rows: any[]) => {
    rows.forEach(r => {
      const nfNum = r.NUMERONF || r.numeronf || r.nf || r.NUMERO_NF || '';
      let type = forcedType || ((nfNum && nfNum !== "") ? 'nf' : 'estoque');
      
      // SQL FILTERS
      if (type === 'nf') {
        const empCode = parseInt(r.codigoempresa || r.CODIGOEMPRESA || '0');
        if (empCode === 5 || empCode === 8) return;
      } else {
        const histKey = Object.keys(r).find(key => {
          return key.trim().normalize("NFD").replace(/[\u0300-\u036f]/g, "").toUpperCase() === 'HISTORICO';
        });
        const histVal = histKey ? String(r[histKey] || '').trim() : '';
        const hasHist = !!histKey;
        if (hasHist && histVal && normalizeCompare(histVal) !== normalizeCompare('Saida por Requisição')) return;
      }

      let valStr = '0';
      if (type === 'nf') {
        valStr = r.valornfservico || r.VALORNFSERVICO || r.vlr_total || r.VLR_TOTAL || r.VALOR_AVULSO || r.VALOR_NF_SERVICO || '0';
      } else {
        valStr = r.VALORITEM || r.valoritem || r['Valor Estoque'] || r.VALOR_ESTOQUE || r.VALOR_TOTAL || '0';
      }
      
      const val = parseCorruptedNumeric(valStr);
      let prefix = r.PREFIXOVEIC || r.prefixoveic || r.FROTA || r.pre || r.PREFIXO || '';
      if (!prefix && r.CODINTOS && String(r.CODINTOS).match(/^0+\d+$/)) {
        prefix = r.CODINTOS;
      }
      if (!prefix) prefix = 'N/A';

      const date = r.DATAMOVTO || r.DATAMOV_TO || r.DATAEMISSAONF || r.dataemissaonf || r.ENTRADASAIDANF || r.entradasaidanf || r.dat || r.DATA || r.data || '';
      const doc = r.DOCUMENTO || r.numeronf || r.numeroos || r.NUMERONF || r.doc || r.NUMERO_NF || '';
      const quantity = parseFloat(r.QTDEITEM || r.qtd || r.QUANTIDADE || '1') || 1;
      const discount = parseFloat(r.VALORDESCONTOITEM || r.dsc || '0') || 0;
      const os = r.NUMEROOS || r.numeroos || r.os || r.NUM_OS || '';
      const matCode = r.CODIGOINTERNOMATERIAL || r.CODIGOMATAVULSO || r.codigomatavulso || r.cod || r.COD_MATERIAL || '';

      // Deduplicate using unique key exactly matching frontend SQLite UNIQUE constraint
      const uniqueKey = [type, prefix, date, doc, matCode, quantity, val, os, nfNum].join('|');
      if (uniqueKeys.has(uniqueKey)) return;
      uniqueKeys.add(uniqueKey);

      insertMaintenanceStmt.run(
        type, prefix, date, doc, quantity, val, discount, 
        nfNum, os, matCode,
        r.DESCRICAOMAT || r.descricaonfservico || r.descricaomatavulso || r.mat || r.MATERIAL || '', 
        r.DESCRICAOGRC || r.descricaogrc || r.grupo_compra || r.grc || r.GRC || '', 
        r.DESCRICAOGRE || r.descricaogre || r.grupo_Estoque || r.gre || r.GRE || '', 
        r.DESCRICAOGRD || r.descricaogrd || r.grupo_despesa || r.grd || r.GRD || '', 
        r["Classificacao Despesa Estoque"] || r.cls || '',
        r['Mes/Ano'] || r.ma || '', r.Ano || r.ano || '', r['Nome do Mês'] || r.m || '', 
        r['Mes/Ano Ordem'] || r.mao || '', r.codigoempresa || r.CODIGOEMPRESA || '', r.codigofl || '', 
        r.nrforn || r.NRFORN || '', r.rsocialforn || r.RSOCIALFORN || '', r.servico || r.SERVICO || '', r.codigomatavulso || r.CODIGOMATAVULSO || '', 
        r.codncm || r.CODNCM || '', r.des_original || '',
        r.HISTORICO || r.historico || '',
        r.codigogrc || r.CODIGOGRC || '',
        r.codigogre || r.CODIGOGRE || '',
        r.codigogrd || r.CODIGOGRD || ''
      );
    });
  });
  transaction(data);
}

function seedDatabase() {
  const rootFiles = fs.readdirSync(process.cwd());
  
  const targetFiles = {
    estoque: 'dados_movimentos_estoque.csv',
    nf: 'dados_notas_fiscais.csv'
  };

  const csvFiles = rootFiles.filter(f => f.endsWith('.csv'));
  
  console.log(`Found ${csvFiles.length} local CSV files. Seeding database...`);

  csvFiles.forEach(file => {
    try {
      const content = fs.readFileSync(file, 'utf8');
      let results = Papa.parse(content, { header: true, skipEmptyLines: true, delimiter: ';' });
      if (results.data.length > 0 && !(results.data[0] as any).DATAMOVTO && !(results.data[0] as any).DOCUMENTO && !(results.data[0] as any)['Valor Estoque']) {
        results = Papa.parse(content, { header: true, skipEmptyLines: true, delimiter: ',' });
      }

      const isExactEstoque = file.toLowerCase() === targetFiles.estoque.toLowerCase();
      const isExactNf = file.toLowerCase() === targetFiles.nf.toLowerCase();
      const forcedType = isExactEstoque ? 'estoque' : (isExactNf ? 'nf' : undefined);

      processMaintenanceData(results.data as any[], forcedType);
    } catch (e) {
      console.error(`Error loading local CSV ${file}:`, e);
    }
  });

  const count = db.prepare("SELECT COUNT(*) as total FROM maintenance").get() as { total: number };
  console.log(`Database seeded with ${count.total} local records.`);

  // Auto-sync from OneDrive if configured after startup
  setTimeout(async () => {
    try {
      const config = getAppConfig();
      if (config.estoqueUrl) {
        const data = await fetchAndParseOneDrive(config.estoqueUrl);
        processMaintenanceData(data, 'estoque');
        console.log(`Auto-sync: Loaded ${data.length} records from Estoque OneDrive.`);
      }
      if (config.nfAvulsoUrl) {
        const data = await fetchAndParseOneDrive(config.nfAvulsoUrl);
        processMaintenanceData(data, 'nf');
        console.log(`Auto-sync: Loaded ${data.length} records from NF Avulso OneDrive.`);
      }
    } catch (e) {
      console.warn("Auto-sync at startup skipped or failed:", e);
    }
  }, 1000);
}

seedDatabase();

async function startServer() {
  try {
    const app = express();
    const PORT = 3000;

  app.use(express.json());

  app.use((req, res, next) => {
    res.setHeader('Access-Control-Allow-Origin', '*');
    res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS, PUT, PATCH, DELETE');
    res.setHeader('Access-Control-Allow-Headers', 'Origin, X-Requested-With, Content-Type, Accept, Authorization');
    if (req.method === 'OPTIONS') {
      return res.sendStatus(200);
    }
    next();
  });

  const generateMockKM = () => {
    const rows = db.prepare("SELECT DISTINCT prefix FROM maintenance").all() as { prefix: string }[];
    const prefixesData = [...new Set([...rows.map(r => r.prefix).filter(p => !!p), '45', '46', '47', '48', '73', '74', '75', '79', '107', '109', '110', '263', '264', '268', '270', '271', '274', '275', '276', '277', '350', '351', '903', '904', '906', '917', '918', '922', 'V1'])]; 
    
    const results: any[] = [];
    const years = [2025, 2026];
    const months = Array.from({ length: 12 }, (_, i) => i + 1);
    const TODAY = new Date("2026-05-11T16:43:22Z");

    years.forEach(year => {
      months.forEach(month => {
        prefixesData.forEach(id => {
          const day = 5 + Math.floor(Math.random() * 20);
          const date = new Date(year, month - 1, day);
          if (date > TODAY) return;
          const dateStr = date.toISOString().split('T')[0];
          results.push({
            PLACA: id,
            FROTA: id,
            DATA: dateStr,
            KM_INICIAL: 100000 + ((year - 2025) * 24000) + (month * 2000),
            KM_FINAL: 100000 + ((year - 2025) * 24000) + (month * 2000) + 500,
            OPERACAO: 'URBANO',
            TIPO_COMBUSTIVEL: 'DIESEL S10'
          });
        });
      });
    });
    return results;
  };

  const generateMockFuel = () => {
    const rows = db.prepare("SELECT DISTINCT prefix FROM maintenance").all() as { prefix: string }[];
    const prefixesData = [...new Set([...rows.map(r => r.prefix).filter(p => !!p), '45', '46', '47', '48', '73', '74', '75', '79', '107', '109', '110', '263', '264', '268', '270', '271', '274', '275', '276', '277', '350', '351', '903', '904', '906', '917', '918', '922', 'V1'])]; 

    const results: any[] = [];
    const years = [2025, 2026];
    const months = Array.from({ length: 12 }, (_, i) => i + 1);
    const TODAY = new Date("2026-05-11T16:43:22Z");

    years.forEach(year => {
      months.forEach(month => {
        prefixesData.forEach(id => {
          const day = 5 + Math.floor(Math.random() * 20);
          const date = new Date(year, month - 1, day);
          if (date > TODAY) return;
          const dateStr = date.toISOString().split('T')[0];
          results.push({
            PLACA: id,
            FROTA: id,
            DATA: dateStr,
            LITROS: 100 + Math.random() * 50,
            VALOR: 600 + Math.random() * 300,
            TIPO_COMBUSTIVEL: 'DIESEL S10',
            CARTAO: '123456789'
          });
        });
      });
    });
    return results;
  };

    app.get("/api/performance/km", (req, res) => {
      res.json(generateMockKM());
    });

    app.get("/api/proxy", async (req, res) => {
      const targetUrl = req.query.url as string;
      if (!targetUrl) {
        return res.status(400).json({ error: "Parâmetro 'url' é obrigatório." });
      }
      try {
        console.log(`[Proxy] Proxying URL fetch: ${targetUrl}`);
        const buffer = await fetchUrlBuffer(targetUrl);
        
        // Disable browser caching completely for proxy requests
        res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate, proxy-revalidate, max-age=0');
        res.setHeader('Pragma', 'no-cache');
        res.setHeader('Expires', '0');

        const isXls = targetUrl.includes('/x/') || targetUrl.toLowerCase().endsWith('.xlsx') || targetUrl.includes('format=xlsx') || targetUrl.includes('format=xls');
        if (isXls) {
          res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        } else {
          res.setHeader('Content-Type', 'text/csv; charset=utf-8');
        }
        res.send(buffer);
      } catch (error: any) {
        console.error("[Proxy Error] Sync failed for url:", targetUrl, error);
        res.status(500).json({ error: "Falha ao ler dados remotos via proxy do servidor", details: error.message });
      }
    });

    app.get("/api/performance/combustivel", (req, res) => {
      res.json(generateMockFuel());
    });

    app.get("/api/config/onedrive", (req, res) => {
      res.json(getAppConfig());
    });

    app.post("/api/config/onedrive", (req, res) => {
      const { oneDriveUrl, estoqueUrl, nfAvulsoUrl } = req.body;
      const config = getAppConfig();
      if (oneDriveUrl !== undefined) config.oneDriveUrl = oneDriveUrl;
      if (estoqueUrl !== undefined) config.estoqueUrl = estoqueUrl;
      if (nfAvulsoUrl !== undefined) config.nfAvulsoUrl = nfAvulsoUrl;
      saveAppConfig(config);
      res.json({ success: true, config });
    });

    app.post("/api/manutencao/sync", async (req, res) => {
      try {
        const config = getAppConfig();
        const results = [];
        
        if (config.estoqueUrl) {
          try {
            const data = await fetchAndParseOneDrive(config.estoqueUrl);
            processMaintenanceData(data, 'estoque');
            results.push({ type: 'estoque', success: true, count: data.length });
          } catch (e: any) {
            results.push({ type: 'estoque', success: false, error: e.message });
          }
        }
        
        if (config.nfAvulsoUrl) {
          try {
            const data = await fetchAndParseOneDrive(config.nfAvulsoUrl);
            processMaintenanceData(data, 'nf');
            results.push({ type: 'nf', success: true, count: data.length });
          } catch (e: any) {
            results.push({ type: 'nf', success: false, error: e.message });
          }
        }
        
        const count = db.prepare("SELECT COUNT(*) as total FROM maintenance").get() as { total: number };
        res.json({ success: true, results, totalRecords: count.total });
      } catch (error: any) {
        res.status(500).json({ success: false, error: error.message });
      }
    });

    app.get("/api/manutencao/nf-avulso", async (req, res) => {
      try {
        const rows = db.prepare("SELECT * FROM maintenance WHERE type = 'nf' ORDER BY id ASC").all();
        const normalized = rows.map((r: any) => ({
            id: r.id + 100000,
            PREFIXOVEIC: r.prefix,
            DATAMOVTO: r.date,
            DOCUMENTO: r.document,
            QTDEITEM: r.quantity,
            VALORITEM: r.value,
            "Valor Avulso": r.value,
            VALOR_AVULSO: r.value,
            VALORDESCONTOITEM: r.discount,
            NUMERONF: r.nf,
            NUMEROOS: r.os,
            CODIGOINTERNOMATERIAL: r.material_code,
            DESCRICAOMAT: r.material_desc,
            DESCRICAOGRC: r.grc_desc,
            DESCRICAOGRE: r.gre_desc,
            DESCRICAOGRD: r.grd_desc,
            "Mes/Ano": r.month_year,
            "Mes/Ano Ordem": r.month_year_order,
            Ano: r.year,
            "Nome do Mês": r.month_name,
            codigoempresa: r.company_code,
            codigofl: r.branch_code,
            nrforn: r.supplier_num,
            rsocialforn: r.supplier_name,
            servico: r.service,
            codigomatavulso: r.material_avulso_code,
            codncm: r.ncm_code,
            des_original: r.original_desc
        }));
        res.json(normalized);
      } catch (dbError) {
        res.status(500).json({ error: "Failed to fetch data" });
      }
    });

    app.get("/api/manutencao/estoque", async (req, res) => {
      try {
        const rows = db.prepare("SELECT * FROM maintenance WHERE type = 'estoque' ORDER BY id ASC").all();
        const normalized = rows.map((r: any) => ({
            id: r.id,
            PREFIXOVEIC: r.prefix,
            DATAMOVTO: r.date,
            DOCUMENTO: r.document,
            QTDEITEM: r.quantity,
            VALORITEM: r.value,
            "Valor Estoque": r.value,
            VALORDESCONTOITEM: r.discount,
            NUMERONF: r.nf,
            NUMEROOS: r.os,
            CODIGOINTERNOMATERIAL: r.material_code,
            DESCRICAOMAT: r.material_desc,
            DESCRICAOGRC: r.grc_desc,
            DESCRICAOGRE: r.gre_desc,
            DESCRICAOGRD: r.grd_desc,
            "Classificacao Despesa Estoque": r.classification || "Estoque",
            "Mes/Ano": r.month_year,
            "Mes/Ano Ordem": r.month_year_order,
            Ano: r.year,
            "Nome do Mês": r.month_name
        }));
        res.json(normalized);
      } catch (dbError) {
        res.status(500).json({ error: "Failed to fetch data" });
      }
    });

    // Vite middleware for development
    if (process.env.NODE_ENV !== "production") {
      const vite = await createViteServer({
        server: { middlewareMode: true },
        appType: "spa",
      });
      app.use(vite.middlewares);
    } else {
      const distPath = path.join(process.cwd(), "dist");
      app.use(express.static(distPath));
      app.get("*", (req, res) => {
        res.sendFile(path.join(distPath, "index.html"));
      });
    }

    app.listen(PORT, "0.0.0.0", () => {
      console.log(`Server running on http://localhost:${PORT}`);
    });
  } catch (error) {
    console.error("Failed to start server:", error);
    process.exit(1);
  }
}

startServer();
