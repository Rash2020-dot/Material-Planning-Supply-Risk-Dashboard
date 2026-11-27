export type PlantKey = 'plant1' | 'plant2' | 'plant3';
export type TabKey = 'ALL' | PlantKey;
export type UploadKey = PlantKey | 'stock';
export type StatusFilter = 'ALL' | 'SHORTAGE' | 'SUFFICIENT';

export interface StockItem {
  displayCode: string;
  name: string;
  stock: number;
}

export type StockMap = Record<string, StockItem>;
export type PlantDemandMap = Record<string, number[]>;

export interface PlantCalculations {
  plant1: PlantDemandMap;
  plant2: PlantDemandMap;
  plant3: PlantDemandMap;
}

export interface UploadedFileNames {
  plant1: string | null;
  plant2: string | null;
  plant3: string | null;
  stock: string | null;
}

export interface AggregatedRow {
  rawCodeNorm: string;
  displayCode: string;
  name: string;
  isMapped: boolean;
  stock: number;
  weeklyDemand: number[];
  totalDemand: number;
  netShortage: number;
  stockoutWeekIndex: number;
}

export type ToastType = 'info' | 'success' | 'error';

export interface ToastItem {
  id: number;
  message: string;
  type: ToastType;
}
