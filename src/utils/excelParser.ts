import * as XLSX from 'xlsx';
import type {
  AggregatedRow,
  PlantCalculations,
  PlantDemandMap,
  StockMap,
  TabKey,
} from '../types/dashboard';

export const DEFAULT_WEEK_DATES: string[] = [
  '10/3/2026',
  '10/10/2026',
  '10/17/2026',
  '10/24/2026',
  '10/31/2026',
  '11/7/2026',
  '11/14/2026',
  '11/21/2026',
];

/**
 * Strips leading/trailing spaces, non-breaking spaces (\u00A0),
 * collapses multiple internal spaces into one, and uppercases.
 */
export function normalizeCode(value: unknown): string {
  if (value === null || value === undefined) return '';
  return String(value)
    .replace(/\u00A0/g, ' ')
    .trim()
    .replace(/\s+/g, ' ')
    .toUpperCase();
}

export function readWorkbookRows(buffer: ArrayBuffer): unknown[][] {
  const data = new Uint8Array(buffer);
  const workbook = XLSX.read(data, { type: 'array' });
  const firstSheetName = workbook.SheetNames[0];
  const sheet = workbook.Sheets[firstSheetName];
  return XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: '' });
}

export function parseStockRows(rows: unknown[][]): StockMap {
  if (!rows || rows.length < 1) return {};
  const stockMap: StockMap = {};

  let nameCol = 0;
  let rawCol = 1;
  let stockCol = 2;
  let startRow = 1;

  for (let r = 0; r < Math.min(5, rows.length); r++) {
    const row = rows[r];
    if (!row) continue;
    let foundHeader = false;
    row.forEach((cell, idx) => {
      const str = String(cell).toLowerCase().trim();
      if (str === 'name' || str.includes('material name')) {
        nameCol = idx;
        foundHeader = true;
      }
      if (str === 'raw' || str.includes('raw code') || str.includes('item code')) {
        rawCol = idx;
        foundHeader = true;
      }
      if (str.includes('stock') || str.includes('qty') || str.includes('balance')) {
        stockCol = idx;
        foundHeader = true;
      }
    });
    if (foundHeader) {
      startRow = r + 1;
      break;
    }
  }

  for (let i = startRow; i < rows.length; i++) {
    const row = rows[i];
    if (!row || row.length === 0) continue;

    const rawCodeRaw = row[rawCol];
    const rawCodeNorm = normalizeCode(rawCodeRaw);
    if (!rawCodeNorm) continue;

    const name = row[nameCol] ? String(row[nameCol]).trim() : 'Unmapped Item';
    const stockStr = String(row[stockCol] ?? '0').replace(/,/g, '').trim();
    const stockVal = parseFloat(stockStr) || 0;

    stockMap[rawCodeNorm] = {
      displayCode: String(rawCodeRaw).trim(),
      name,
      stock: Math.round(stockVal),
    };
  }

  return stockMap;
}

export function parsePlantRows(rows: unknown[][]): {
  demandMap: PlantDemandMap;
  detectedWeekDates: string[] | null;
} {
  if (!rows || rows.length < 1) {
    return { demandMap: {}, detectedWeekDates: null };
  }

  let rawCol = 1;
  let consumptionCol = 2;
  let headerRowIndex = 0;

  for (let r = 0; r < Math.min(5, rows.length); r++) {
    const row = rows[r];
    if (!row) continue;
    let found = false;
    row.forEach((cell, idx) => {
      const str = String(cell).toLowerCase().trim();
      if (str === 'raw' || str.includes('raw code')) {
        rawCol = idx;
        found = true;
      }
      if (str === 'consumption' || str.includes('cons')) {
        consumptionCol = idx;
        found = true;
      }
    });
    if (found) {
      headerRowIndex = r;
      break;
    }
  }

  const weekStartCol = Math.max(consumptionCol + 1, 3);
  const headerRow = rows[headerRowIndex];
  let detectedWeekDates: string[] | null = null;

  if (headerRow && headerRow.length > weekStartCol) {
    const dates: string[] = [];
    for (let c = weekStartCol; c < headerRow.length; c++) {
      if (headerRow[c] !== undefined && headerRow[c] !== '') {
        let dateStr = String(headerRow[c]).trim();
        const numericVal = Number(dateStr);
        if (!Number.isNaN(numericVal) && numericVal > 40000) {
          const dateObj = XLSX.SSF.parse_date_code(numericVal);
          dateStr = `${dateObj.m}/${dateObj.d}/${dateObj.y}`;
        }
        dates.push(dateStr);
      }
    }
    if (dates.length >= 8) {
      detectedWeekDates = dates.slice(0, 8);
    }
  }

  const aggregatedPlantRaw: PlantDemandMap = {};

  for (let i = headerRowIndex + 1; i < rows.length; i++) {
    const row = rows[i];
    if (!row || row.length <= rawCol) continue;

    const rawCodeNorm = normalizeCode(row[rawCol]);
    if (!rawCodeNorm) continue;

    const consStr = String(row[consumptionCol] ?? '0').replace(/,/g, '').trim();
    const consumption = parseFloat(consStr) || 0;

    if (!aggregatedPlantRaw[rawCodeNorm]) {
      aggregatedPlantRaw[rawCodeNorm] = new Array(8).fill(0);
    }

    for (let w = 0; w < 8; w++) {
      const colIdx = weekStartCol + w;
      const cellVal = row[colIdx];
      const qtyStr = String(cellVal ?? '0').replace(/,/g, '').trim();
      const qty = parseFloat(qtyStr) || 0;
      aggregatedPlantRaw[rawCodeNorm][w] += qty * consumption;
    }
  }

  for (const code of Object.keys(aggregatedPlantRaw)) {
    aggregatedPlantRaw[code] = aggregatedPlantRaw[code].map((v) => Math.round(v));
  }

  return { demandMap: aggregatedPlantRaw, detectedWeekDates };
}

export function buildDemoDataset(): {
  stockMap: StockMap;
  plantCalculations: PlantCalculations;
  weekDates: string[];
} {
  const stockMap: StockMap = {
    [normalizeCode('TKFA05 0000000')]: { displayCode: 'TKFA05 0000000', name: 'Raw', stock: 39092 },
    [normalizeCode('TKFA05 0001000')]: { displayCode: 'TKFA05 0001000', name: 'White', stock: 6065 },
    [normalizeCode('TKFA05 0006000')]: { displayCode: 'TKFA05 0006000', name: 'Black', stock: 15294 },
    [normalizeCode('TKFA05 1194000')]: { displayCode: 'TKFA05 1194000', name: 'Seta', stock: 4102 },
    [normalizeCode('TKFA05 2044000')]: { displayCode: 'TKFA05 2044000', name: 'Skin', stock: 0 },
    [normalizeCode('TKFA05 2271000')]: { displayCode: 'TKFA05 2271000', name: 'Talco', stock: 4448 },
    [normalizeCode('TKFA05 2467000')]: { displayCode: 'TKFA05 2467000', name: 'BLU INTENSO', stock: 2026 },
    [normalizeCode('TKFA05 J037000')]: { displayCode: 'TKFA05 J037000', name: 'MEDIUM BEIGE', stock: 0 },
    [normalizeCode('TKFA05 2473000')]: { displayCode: 'TKFA05 2473000', name: 'ROSSO NATALE', stock: 1822 },
    [normalizeCode('TKFA05 J324000')]: { displayCode: 'TKFA05 J324000', name: 'MOCHA', stock: 1412 },
    [normalizeCode('TKFA05 0018000')]: { displayCode: 'TKFA05 0018000', name: 'MARRONE', stock: 1172 },
  };

  const plantCalculations: PlantCalculations = {
    plant1: {
      [normalizeCode('TKFA05 0000000')]: [116, 595, 1005, 1790, 2123, 1760, 2215, 1786],
      [normalizeCode('TKFA05 0001000')]: [0, 148, 163, 256, 333, 119, 94, 84],
      [normalizeCode('TKFA05 0006000')]: [170, 565, 852, 1018, 869, 556, 416, 268],
      [normalizeCode('TKFA05 1194000')]: [0, 29, 24, 52, 91, 82, 54, 19],
      [normalizeCode('TKFA05 2044000')]: [0, 17, 2, 46, 50, 35, 28, 19],
      [normalizeCode('TKFA05 2271000')]: [24, 136, 163, 247, 214, 165, 147, 110],
      [normalizeCode('TKFA05 2467000')]: [0, 0, 7, 93, 135, 69, 48, 0],
      [normalizeCode('TKFA05 J037000')]: [0, 0, 0, 0, 22, 2, 0, 0],
      [normalizeCode('TKFA05 2473000')]: [0, 0, 0, 0, 0, 0, 0, 0],
      [normalizeCode('TKFA05 J324000')]: [0, 0, 0, 0, 0, 0, 0, 0],
      [normalizeCode('TKFA05 0018000')]: [10, 25, 40, 80, 120, 90, 50, 30],
    },
    plant2: {
      [normalizeCode('TKFA05 0000000')]: [500, 1200, 1500, 2100, 2500, 2000, 2400, 2100],
      [normalizeCode('TKFA05 0001000')]: [100, 300, 400, 500, 600, 450, 300, 200],
      [normalizeCode('TKFA05 0006000')]: [800, 1200, 1600, 2000, 1800, 1500, 1100, 900],
      [normalizeCode('TKFA05 1194000')]: [50, 120, 180, 220, 300, 210, 150, 100],
      [normalizeCode('TKFA05 2044000')]: [10, 30, 80, 120, 150, 100, 80, 50],
      [normalizeCode('TKFA05 2271000')]: [150, 300, 450, 600, 500, 400, 350, 250],
      [normalizeCode('TKFA05 2467000')]: [20, 80, 150, 250, 310, 180, 120, 60],
      [normalizeCode('TKFA05 J037000')]: [0, 10, 25, 50, 80, 40, 20, 10],
      [normalizeCode('TKFA05 2473000')]: [100, 250, 300, 400, 350, 200, 150, 100],
      [normalizeCode('TKFA05 J324000')]: [80, 150, 220, 300, 280, 180, 120, 90],
      [normalizeCode('TKFA05 0018000')]: [50, 80, 120, 160, 200, 140, 100, 60],
    },
    plant3: {
      [normalizeCode('TKFA05 0000000')]: [300, 800, 1100, 1400, 1800, 1500, 1700, 1300],
      [normalizeCode('TKFA05 0001000')]: [200, 450, 600, 750, 900, 700, 500, 350],
      [normalizeCode('TKFA05 0006000')]: [1200, 2100, 2800, 3500, 3200, 2600, 2000, 1600],
      [normalizeCode('TKFA05 1194000')]: [80, 200, 350, 480, 550, 400, 300, 200],
      [normalizeCode('TKFA05 2044000')]: [5, 20, 40, 90, 110, 80, 60, 40],
      [normalizeCode('TKFA05 2271000')]: [100, 220, 380, 490, 420, 310, 260, 180],
      [normalizeCode('TKFA05 2467000')]: [10, 50, 110, 180, 220, 140, 90, 40],
      [normalizeCode('TKFA05 J037000')]: [0, 5, 15, 30, 45, 25, 10, 5],
      [normalizeCode('TKFA05 2473000')]: [50, 180, 240, 310, 280, 170, 110, 80],
      [normalizeCode('TKFA05 J324000')]: [40, 100, 160, 220, 210, 130, 90, 60],
      [normalizeCode('TKFA05 0018000')]: [30, 60, 90, 130, 150, 110, 70, 40],
    },
  };

  return {
    stockMap,
    plantCalculations,
    weekDates: [...DEFAULT_WEEK_DATES],
  };
}

export function exportSummaryToExcel(
  data: AggregatedRow[],
  weekDates: string[],
  activeTab: TabKey
): void {
  const exportRows = data.map((item) => {
    const row: Record<string, string | number> = {
      'Raw Code': item.displayCode,
      'Material Name': item.name,
      'Available Stock (m)': item.stock,
    };

    item.weeklyDemand.forEach((qty, idx) => {
      const dateHeader = weekDates[idx] || `Week ${idx + 1}`;
      row[dateHeader] = qty;
    });

    row['Total 8-Wk Demand (m)'] = item.totalDemand;
    row['Net Shortage (m)'] = item.netShortage;
    row['Stock Status'] =
      item.stockoutWeekIndex !== -1
        ? `Out on ${weekDates[item.stockoutWeekIndex] || `Week ${item.stockoutWeekIndex + 1}`}`
        : 'Sufficient';

    return row;
  });

  const worksheet = XLSX.utils.json_to_sheet(exportRows);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, `Material_Plan_${activeTab}`);
  XLSX.writeFile(workbook, `Raw_Material_Planning_Summary_${activeTab}_2026.xlsx`);
}
