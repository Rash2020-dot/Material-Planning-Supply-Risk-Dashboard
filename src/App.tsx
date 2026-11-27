import React, { useMemo, useRef, useState } from 'react';
import type {
  AggregatedRow,
  PlantCalculations,
  PlantKey,
  StatusFilter,
  StockMap,
  TabKey,
  ToastItem,
  ToastType,
  UploadedFileNames,
  UploadKey,
} from './types/dashboard';
import {
  buildDemoDataset,
  DEFAULT_WEEK_DATES,
  exportSummaryToExcel,
  parsePlantRows,
  parseStockRows,
  readWorkbookRows,
} from './utils/excelParser';

export default function App() {
  const [activeTab, setActiveTab] = useState<TabKey>('ALL');
  const [weekDates, setWeekDates] = useState<string[]>(DEFAULT_WEEK_DATES);
  const [rawStockMap, setRawStockMap] = useState<StockMap>({});
  const [plantCalculations, setPlantCalculations] = useState<PlantCalculations>({
    plant1: {},
    plant2: {},
    plant3: {},
  });
  const [uploadedFiles, setUploadedFiles] = useState<UploadedFileNames>({
    plant1: null,
    plant2: null,
    plant3: null,
    stock: null,
  });
  const [searchQuery, setSearchQuery] = useState('');
  const [statusFilter, setStatusFilter] = useState<StatusFilter>('ALL');
  const [toasts, setToasts] = useState<ToastItem[]>([]);
  const toastIdRef = useRef(0);

  const showToast = (message: string, type: ToastType = 'info') => {
    const id = ++toastIdRef.current;
    setToasts((prev) => [...prev, { id, message, type }]);
    window.setTimeout(() => {
      setToasts((prev) => prev.filter((t) => t.id !== id));
    }, 3500);
  };

  const handleFileUpload = (
    event: React.ChangeEvent<HTMLInputElement>,
    fileKey: UploadKey
  ) => {
    const file = event.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const buffer = e.target?.result;
        if (!(buffer instanceof ArrayBuffer)) {
          throw new Error('Invalid file buffer');
        }
        const jsonRows = readWorkbookRows(buffer);

        if (fileKey === 'stock') {
          const parsedStock = parseStockRows(jsonRows);
          setRawStockMap(parsedStock);
          setUploadedFiles((prev) => ({ ...prev, stock: file.name }));
        } else {
          const { demandMap, detectedWeekDates } = parsePlantRows(jsonRows);
          setPlantCalculations((prev) => ({
            ...prev,
            [fileKey]: demandMap,
          }));
          if (detectedWeekDates) {
            setWeekDates(detectedWeekDates);
          }
          setUploadedFiles((prev) => ({ ...prev, [fileKey]: file.name }));
        }

        showToast(`Successfully processed ${file.name}`, 'success');
      } catch (err) {
        console.error(err);
        showToast(
          `Error reading file ${file.name}. Please ensure valid Excel format.`,
          'error'
        );
      }
    };
    reader.readAsArrayBuffer(file);
    // Allow re-uploading the same file if modified
    event.target.value = '';
  };

  const handleLoadDemoData = () => {
    const demo = buildDemoDataset();
    setRawStockMap(demo.stockMap);
    setPlantCalculations(demo.plantCalculations);
    setWeekDates(demo.weekDates);
    setUploadedFiles({
      plant1: 'Plant_1_Demo.xlsx',
      plant2: 'Plant_2_Demo.xlsx',
      plant3: 'Plant_3_Demo.xlsx',
      stock: 'Master_Stock_Demo.xlsx',
    });
    showToast('Loaded sample dataset for Plants & Stock File', 'success');
  };

  const loadedCount = useMemo(() => {
    let count = 0;
    if (Object.keys(plantCalculations.plant1).length) count++;
    if (Object.keys(plantCalculations.plant2).length) count++;
    if (Object.keys(plantCalculations.plant3).length) count++;
    if (Object.keys(rawStockMap).length) count++;
    return count;
  }, [plantCalculations, rawStockMap]);

  const aggregatedData = useMemo<AggregatedRow[]>(() => {
    const rawSet = new Set<string>([
      ...Object.keys(rawStockMap),
      ...Object.keys(plantCalculations.plant1),
      ...Object.keys(plantCalculations.plant2),
      ...Object.keys(plantCalculations.plant3),
    ]);

    const result: AggregatedRow[] = [];

    rawSet.forEach((normCode) => {
      const stockInfo = rawStockMap[normCode];
      const displayName = stockInfo ? stockInfo.name : 'Unmapped Item';
      const displayCode = stockInfo ? stockInfo.displayCode : normCode;
      const stockVal = stockInfo ? stockInfo.stock : 0;

      let weeklyDemand = new Array<number>(8).fill(0);

      if (activeTab === 'ALL') {
        for (let w = 0; w < 8; w++) {
          weeklyDemand[w] =
            (plantCalculations.plant1[normCode]?.[w] || 0) +
            (plantCalculations.plant2[normCode]?.[w] || 0) +
            (plantCalculations.plant3[normCode]?.[w] || 0);
        }
      } else {
        const plantData = plantCalculations[activeTab] || {};
        weeklyDemand = plantData[normCode]
          ? [...plantData[normCode]]
          : new Array<number>(8).fill(0);
      }

      const totalDemand = weeklyDemand.reduce((a, b) => a + b, 0);
      const netShortage = Math.max(0, totalDemand - stockVal);

      let runningBalance = stockVal;
      let stockoutWeekIndex = -1;

      for (let w = 0; w < 8; w++) {
        runningBalance -= weeklyDemand[w];
        if (runningBalance < 0 && stockoutWeekIndex === -1) {
          stockoutWeekIndex = w;
        }
      }

      result.push({
        rawCodeNorm: normCode,
        displayCode,
        name: displayName,
        isMapped: !!stockInfo,
        stock: stockVal,
        weeklyDemand,
        totalDemand,
        netShortage,
        stockoutWeekIndex,
      });
    });

    return result;
  }, [rawStockMap, plantCalculations, activeTab]);

  const filteredData = useMemo(() => {
    const query = searchQuery.toLowerCase().trim();
    return aggregatedData.filter((item) => {
      const matchesSearch =
        item.displayCode.toLowerCase().includes(query) ||
        item.name.toLowerCase().includes(query);
      let matchesStatus = true;
      if (statusFilter === 'SHORTAGE') {
        matchesStatus = item.netShortage > 0 || item.stockoutWeekIndex !== -1;
      } else if (statusFilter === 'SUFFICIENT') {
        matchesStatus = item.netShortage === 0 && item.stockoutWeekIndex === -1;
      }
      return matchesSearch && matchesStatus;
    });
  }, [aggregatedData, searchQuery, statusFilter]);

  const kpis = useMemo(() => {
    let sumTotalStock = 0;
    let sumTotalDemand = 0;
    let sumNetShortage = 0;
    let stockoutCount = 0;

    aggregatedData.forEach((item) => {
      sumTotalStock += item.stock;
      sumTotalDemand += item.totalDemand;
      sumNetShortage += item.netShortage;
      if (item.stockoutWeekIndex !== -1 || item.netShortage > 0) {
        stockoutCount++;
      }
    });

    return {
      totalItems: aggregatedData.length,
      sumTotalStock,
      sumTotalDemand,
      sumNetShortage,
      stockoutCount,
    };
  }, [aggregatedData]);

  const handleExportToExcel = () => {
    if (aggregatedData.length === 0) {
      showToast('No data available to export.', 'error');
      return;
    }
    exportSummaryToExcel(aggregatedData, weekDates, activeTab);
    showToast('Exported summary Excel file successfully!', 'success');
  };

  const plantUploadCards: { key: PlantKey; title: string; placeholder: string }[] = [
    { key: 'plant1', title: 'Plant 1 File', placeholder: 'Click or drag Plant 1 Excel' },
    { key: 'plant2', title: 'Plant 2 File', placeholder: 'Click or drag Plant 2 Excel' },
    { key: 'plant3', title: 'Plant 3 File', placeholder: 'Click or drag Plant 3 Excel' },
  ];

  const tabs: { key: TabKey; label: string }[] = [
    { key: 'ALL', label: 'ALL Plants (Combined)' },
    { key: 'plant1', label: 'Plant 1' },
    { key: 'plant2', label: 'Plant 2' },
    { key: 'plant3', label: 'Plant 3' },
  ];

  return (
    <div className="bg-slate-100 text-slate-800 min-h-screen flex flex-col antialiased">
      {/* TOP NAVIGATION HEADER */}
      <header className="bg-slate-900 text-white shadow-lg sticky top-0 z-50 border-b border-slate-800">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-16 flex items-center justify-between gap-3">
          <div className="flex items-center space-x-3 min-w-0">
            <div className="p-2 bg-brand-600 rounded-lg text-white shadow-md shrink-0">
              <i className="fa-solid font-bold fa-boxes-stacked text-xl" />
            </div>
            <div className="min-w-0">
              <h1 className="text-base sm:text-lg font-bold tracking-tight text-white flex items-center gap-2 truncate">
                <span className="truncate">Material Planning &amp; Supply Risk Dashboard</span>
                <span className="hidden sm:inline-flex text-xs font-semibold px-2.5 py-0.5 rounded-full bg-emerald-500/20 text-emerald-300 border border-emerald-500/30 shrink-0">
                  Live Engine
                </span>
              </h1>
              <p className="text-xs text-slate-400 truncate">
                Plant Demand Aggregation &amp; 8-Week Stock Run-Out Analysis
              </p>
            </div>
          </div>

          {/* Quick Action Header Buttons */}
          <div className="flex items-center space-x-2 sm:space-x-3 shrink-0">
            <button
              type="button"
              onClick={handleLoadDemoData}
              className="px-3 sm:px-3.5 py-2 text-xs font-semibold rounded-lg bg-amber-500 hover:bg-amber-600 text-slate-950 transition-all shadow-md flex items-center gap-2 cursor-pointer"
            >
              <i className="fa-solid fa-wand-magic-sparkles" />
              <span className="hidden sm:inline">Load Sample Data</span>
              <span className="sm:hidden">Sample</span>
            </button>
            <button
              type="button"
              onClick={handleExportToExcel}
              className="px-3 sm:px-3.5 py-2 text-xs font-semibold rounded-lg bg-slate-800 hover:bg-slate-700 text-slate-200 border border-slate-700 transition-all flex items-center gap-2 cursor-pointer"
            >
              <i className="fa-solid fa-file-excel text-emerald-400" />
              <span className="hidden sm:inline">Export Summary</span>
              <span className="sm:hidden">Export</span>
            </button>
          </div>
        </div>
      </header>

      {/* MAIN CONTAINER */}
      <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-6 flex-grow w-full space-y-6">
        {/* FILE UPLOAD SECTION */}
        <section className="bg-white rounded-2xl shadow-sm border border-slate-200 p-5">
          <div className="flex flex-wrap items-center justify-between gap-2 mb-4">
            <div>
              <h2 className="text-base font-bold text-slate-900 flex items-center gap-2">
                <i className="fa-solid fa-cloud-arrow-up text-brand-600" /> Excel Upload Section (3
                Plants + 1 Stock File)
              </h2>
              <p className="text-xs text-slate-500">
                Upload Plant weekly files &amp; Stock Master file. Code normalizer will automatically
                map spaces &amp; raw codes.
              </p>
            </div>
            <span
              className={
                loadedCount === 4
                  ? 'text-xs font-semibold px-3 py-1 rounded-full bg-emerald-100 text-emerald-800 border border-emerald-300'
                  : 'text-xs font-medium px-3 py-1 rounded-full bg-slate-100 text-slate-600 border border-slate-200'
              }
            >
              {loadedCount} / 4 Files Loaded
            </span>
          </div>

          {/* Upload Grid (3 Plants + 1 Stock File) */}
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
            {plantUploadCards.map((card) => {
              const fileName = uploadedFiles[card.key];
              const isLoaded = Boolean(fileName);
              return (
                <div
                  key={card.key}
                  className="border-2 border-dashed border-slate-300 rounded-xl p-4 text-center hover:border-brand-500 hover:bg-brand-50/30 transition-all relative group bg-slate-50/50"
                >
                  <input
                    type="file"
                    accept=".xlsx, .xls, .csv"
                    className="absolute inset-0 w-full h-full opacity-0 cursor-pointer"
                    onChange={(e) => handleFileUpload(e, card.key)}
                  />
                  <div className="space-y-2 pointer-events-none">
                    <div
                      className={
                        isLoaded
                          ? 'w-10 h-10 rounded-full bg-emerald-500 text-white flex items-center justify-center mx-auto shadow-sm transition-colors'
                          : 'w-10 h-10 rounded-full bg-slate-200 text-slate-600 flex items-center justify-center mx-auto transition-colors'
                      }
                    >
                      <i
                        className={`fa-solid ${isLoaded ? 'fa-check' : 'fa-industry'} text-lg`}
                      />
                    </div>
                    <div>
                      <p className="text-xs font-bold text-slate-800">{card.title}</p>
                      <p
                        className={`text-[11px] truncate px-1 ${
                          isLoaded ? 'text-emerald-600 font-bold' : 'text-slate-500'
                        }`}
                      >
                        {fileName || card.placeholder}
                      </p>
                    </div>
                  </div>
                </div>
              );
            })}

            {/* Master Stock File Upload */}
            <div className="border-2 border-dashed border-amber-300 rounded-xl p-4 text-center hover:border-amber-500 hover:bg-amber-50/30 transition-all relative group bg-amber-50/20">
              <input
                type="file"
                accept=".xlsx, .xls, .csv"
                className="absolute inset-0 w-full h-full opacity-0 cursor-pointer"
                onChange={(e) => handleFileUpload(e, 'stock')}
              />
              <div className="space-y-2 pointer-events-none">
                <div
                  className={
                    uploadedFiles.stock
                      ? 'w-10 h-10 rounded-full bg-emerald-500 text-white flex items-center justify-center mx-auto shadow-sm transition-colors'
                      : 'w-10 h-10 rounded-full bg-amber-100 text-amber-700 flex items-center justify-center mx-auto transition-colors'
                  }
                >
                  <i
                    className={`fa-solid ${
                      uploadedFiles.stock ? 'fa-check' : 'fa-warehouse'
                    } text-lg`}
                  />
                </div>
                <div>
                  <p className="text-xs font-bold text-slate-800">Master Stock File</p>
                  <p
                    className={`text-[11px] truncate px-1 ${
                      uploadedFiles.stock ? 'text-emerald-600 font-bold' : 'text-slate-500'
                    }`}
                  >
                    {uploadedFiles.stock || 'Click or drag Stock File'}
                  </p>
                </div>
              </div>
            </div>
          </div>
        </section>

        {/* EXECUTIVE SUMMARY KPI METRICS */}
        <section className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4">
          <div className="bg-white p-4 rounded-xl shadow-sm border border-slate-200 flex items-center space-x-3">
            <div className="p-3 bg-slate-100 text-slate-700 rounded-lg">
              <i className="fa-solid fa-tags text-lg" />
            </div>
            <div>
              <p className="text-xs font-medium text-slate-500 uppercase tracking-wider">
                Raw Material Items
              </p>
              <p className="text-xl font-extrabold text-slate-900">{kpis.totalItems}</p>
            </div>
          </div>

          <div className="bg-white p-4 rounded-xl shadow-sm border border-slate-200 flex items-center space-x-3">
            <div className="p-3 bg-blue-50 text-blue-600 rounded-lg">
              <i className="fa-solid fa-boxes-packing text-lg" />
            </div>
            <div>
              <p className="text-xs font-medium text-slate-500 uppercase tracking-wider">
                Total Stock On-Hand
              </p>
              <p className="text-xl font-extrabold text-slate-900">
                {kpis.sumTotalStock.toLocaleString()} m
              </p>
            </div>
          </div>

          <div className="bg-white p-4 rounded-xl shadow-sm border border-slate-200 flex items-center space-x-3">
            <div className="p-3 bg-indigo-50 text-indigo-600 rounded-lg">
              <i className="fa-solid fa-chart-line text-lg" />
            </div>
            <div>
              <p className="text-xs font-medium text-slate-500 uppercase tracking-wider">
                8-Wk Total Demand
              </p>
              <p className="text-xl font-extrabold text-slate-900">
                {kpis.sumTotalDemand.toLocaleString()} m
              </p>
            </div>
          </div>

          <div className="bg-white p-4 rounded-xl shadow-sm border border-slate-200 flex items-center space-x-3">
            <div className="p-3 bg-red-50 text-red-600 rounded-lg">
              <i className="fa-solid fa-triangle-exclamation text-lg" />
            </div>
            <div>
              <p className="text-xs font-medium text-slate-500 uppercase tracking-wider">
                Net Shortage (Req.)
              </p>
              <p className="text-xl font-extrabold text-red-600">
                {kpis.sumNetShortage.toLocaleString()} m
              </p>
            </div>
          </div>

          <div className="bg-white p-4 rounded-xl shadow-sm border border-slate-200 flex items-center space-x-3">
            <div className="p-3 bg-amber-50 text-amber-600 rounded-lg">
              <i className="fa-solid fa-clock-rotate-left text-lg" />
            </div>
            <div>
              <p className="text-xs font-medium text-slate-500 uppercase tracking-wider">
                Stockout Items
              </p>
              <p className="text-xl font-extrabold text-amber-600">{kpis.stockoutCount}</p>
            </div>
          </div>
        </section>

        {/* FILTER & TAB CONTROLS */}
        <section className="bg-white rounded-2xl shadow-sm border border-slate-200 p-4 space-y-4">
          <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 pb-2 border-b border-slate-100">
            {/* Navigation Tabs */}
            <nav className="flex space-x-1 bg-slate-100 p-1 rounded-xl w-full md:w-auto">
              {tabs.map((tab) => {
                const isActive = activeTab === tab.key;
                return (
                  <button
                    key={tab.key}
                    type="button"
                    onClick={() => setActiveTab(tab.key)}
                    className={
                      isActive
                        ? 'flex-1 md:flex-none px-4 py-2 text-xs font-bold rounded-lg bg-white text-slate-900 shadow-sm transition-all flex items-center justify-center gap-2 cursor-pointer'
                        : 'flex-1 md:flex-none px-4 py-2 text-xs font-semibold rounded-lg text-slate-600 hover:text-slate-900 transition-all cursor-pointer'
                    }
                  >
                    {tab.key === 'ALL' && (
                      <i className="fa-solid fa-layer-group text-brand-600" />
                    )}
                    <span>{tab.label}</span>
                  </button>
                );
              })}
            </nav>

            {/* Search and Status Filter */}
            <div className="flex items-center space-x-3 w-full md:w-auto">
              <div className="relative flex-1 md:w-64">
                <i className="fa-solid fa-magnifying-glass absolute left-3 top-2.5 text-xs text-slate-400" />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  placeholder="Search Raw Code or Name..."
                  className="w-full pl-9 pr-3 py-1.5 text-xs border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-brand-500"
                />
              </div>

              <select
                value={statusFilter}
                onChange={(e) => setStatusFilter(e.target.value as StatusFilter)}
                className="px-3 py-1.5 text-xs border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-brand-500 bg-white font-medium text-slate-700"
              >
                <option value="ALL">All Statuses</option>
                <option value="SHORTAGE">Critical Stockout Only</option>
                <option value="SUFFICIENT">Sufficient Stock Only</option>
              </select>
            </div>
          </div>

          {/* VISUAL LEGEND BAR */}
          <div className="flex flex-wrap items-center justify-between text-xs text-slate-600 gap-2 bg-slate-50 p-2.5 rounded-lg border border-slate-200">
            <span className="font-bold text-slate-700 flex items-center gap-1.5">
              <i className="fa-solid fa-circle-info text-brand-600" />
              Legend &amp; Help:
            </span>
            <div className="flex flex-wrap items-center gap-4">
              <span className="flex items-center gap-1.5">
                <span className="w-3 h-3 rounded bg-red-100 border-2 border-red-500 inline-block" />
                <span className="font-medium">Red Highlight:</span> First Run-out Week (Stock ≤ 0)
              </span>
              <span className="flex items-center gap-1.5">
                <span className="w-3 h-3 rounded bg-rose-50 border border-rose-200 inline-block" />
                <span>Post-Depletion Weeks</span>
              </span>
              <span className="flex items-center gap-1.5">
                <span className="font-bold text-red-600">Net Shortage:</span> Extra meters required
                for 8 Wks
              </span>
            </div>
          </div>
        </section>

        {/* MAIN PLANNING DATA TABLE */}
        <section className="bg-white rounded-2xl shadow-sm border border-slate-200 overflow-hidden">
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="bg-slate-900 text-slate-200 border-b border-slate-800 uppercase tracking-wider text-[11px]">
                  <th className="py-3.5 px-4 font-bold sticky left-0 bg-slate-900 z-10">
                    Raw Code
                  </th>
                  <th className="py-3.5 px-3 font-bold">Material Name</th>
                  <th className="py-3.5 px-3 font-bold text-right bg-slate-800">Stock (m)</th>
                  {weekDates.slice(0, 8).map((dateLabel, idx) => (
                    <th key={idx} className="py-3.5 px-3 text-center">
                      {dateLabel || `W${idx + 1}`}
                    </th>
                  ))}
                  <th className="py-3.5 px-3 font-bold text-right bg-slate-800">
                    Total 8-Wk Demand
                  </th>
                  <th className="py-3.5 px-4 font-bold text-right bg-slate-800">Net Shortage</th>
                  <th className="py-3.5 px-4 text-center font-bold">Stock Status</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200 font-mono">
                {aggregatedData.length === 0 ? (
                  <tr>
                    <td colSpan={14} className="py-12 text-center text-slate-400 font-sans">
                      <i className="fa-solid fa-folder-open text-3xl mb-2 text-slate-300" />
                      <p className="text-sm font-medium">No data loaded yet.</p>
                      <p className="text-xs text-slate-400 mt-1">
                        Upload the Plant &amp; Stock Excel files or click &quot;Load Sample
                        Data&quot; above.
                      </p>
                    </td>
                  </tr>
                ) : filteredData.length === 0 ? (
                  <tr>
                    <td colSpan={14} className="py-12 text-center text-slate-400 font-sans">
                      <i className="fa-solid fa-circle-exclamation text-2xl mb-2 text-slate-300" />
                      <p className="text-xs font-semibold">No matching records found.</p>
                    </td>
                  </tr>
                ) : (
                  filteredData.map((item) => {
                    const isShortage = item.netShortage > 0;
                    const weekLabel =
                      item.stockoutWeekIndex !== -1
                        ? weekDates[item.stockoutWeekIndex] || `W${item.stockoutWeekIndex + 1}`
                        : '';

                    return (
                      <tr key={item.rawCodeNorm} className="hover:bg-slate-50 transition-colors">
                        {/* Raw Code Column */}
                        <td className="py-3 px-4 font-bold text-slate-900 sticky left-0 bg-white z-10 border-r border-slate-100 whitespace-nowrap">
                          {item.displayCode}
                        </td>

                        {/* Material Name Column */}
                        {item.isMapped ? (
                          <td className="py-3 px-3 font-sans font-semibold text-slate-800 whitespace-nowrap">
                            {item.name}
                          </td>
                        ) : (
                          <td
                            className="py-3 px-3 font-sans text-amber-700 font-medium whitespace-nowrap"
                            title="Code not present in Stock File"
                          >
                            <span className="inline-flex items-center gap-1.5">
                              <i className="fa-solid fa-triangle-exclamation text-amber-500" />
                              Unmapped Item
                            </span>
                          </td>
                        )}

                        {/* Stock On Hand Column */}
                        <td className="py-3 px-3 text-right font-bold text-slate-900 bg-slate-50">
                          {item.stock.toLocaleString()}
                        </td>

                        {/* 8 Weekly Columns with Run-out Highlights */}
                        {item.weeklyDemand.map((qty, wIdx) => {
                          const isDepletionWeek =
                            item.stockoutWeekIndex !== -1 && wIdx === item.stockoutWeekIndex;
                          const isPostDepletion =
                            item.stockoutWeekIndex !== -1 && wIdx > item.stockoutWeekIndex;

                          let cellClass = 'py-3 px-3 text-center border-l border-slate-100';
                          if (isDepletionWeek) {
                            cellClass += ' depleted-cell';
                          } else if (isPostDepletion) {
                            cellClass += ' post-depleted-cell';
                          }

                          return (
                            <td key={wIdx} className={cellClass}>
                              {qty > 0 ? qty.toLocaleString() : '-'}
                              {isDepletionWeek && (
                                <div className="text-[9px] text-red-600 uppercase font-extrabold tracking-tighter">
                                  Stockout
                                </div>
                              )}
                            </td>
                          );
                        })}

                        {/* Total 8-Week Demand */}
                        <td className="py-3 px-3 text-right font-extrabold text-slate-900 bg-slate-50">
                          {item.totalDemand.toLocaleString()}
                        </td>

                        {/* Net Shortage Column */}
                        {isShortage ? (
                          <td className="py-3 px-4 text-right font-extrabold text-red-600 bg-red-50/50 whitespace-nowrap">
                            +{item.netShortage.toLocaleString()} m
                          </td>
                        ) : (
                          <td className="py-3 px-4 text-right font-medium text-emerald-600 bg-emerald-50/30 whitespace-nowrap">
                            0 m
                          </td>
                        )}

                        {/* Overall Stock Status Badge */}
                        <td className="py-3 px-4 text-center font-sans whitespace-nowrap">
                          {item.stockoutWeekIndex !== -1 ? (
                            <span className="inline-flex items-center px-2.5 py-1 rounded-full text-[11px] font-bold bg-red-100 text-red-800 border border-red-300 gap-1">
                              <i className="fa-solid fa-triangle-exclamation text-xs" />
                              Out on {weekLabel}
                            </span>
                          ) : (
                            <span className="inline-flex items-center px-2.5 py-1 rounded-full text-[11px] font-semibold bg-emerald-100 text-emerald-800 border border-emerald-300 gap-1">
                              <i className="fa-solid fa-circle-check text-xs" />
                              Sufficient
                            </span>
                          )}
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>
        </section>
      </main>

      {/* FOOTER */}
      <footer className="bg-white border-t border-slate-200 mt-auto py-4 text-center text-xs text-slate-500">
        <p>© 2026 Raw Material Supply Risk Engine | Multi-Plant Demand Aggregation &amp; Stock Analysis</p>
      </footer>

      {/* TOAST NOTIFICATION CONTAINER */}
      <div className="fixed bottom-5 right-5 z-50 flex flex-col space-y-2 pointer-events-none">
        {toasts.map((toast) => {
          const bgColor =
            toast.type === 'success'
              ? 'bg-emerald-800'
              : toast.type === 'error'
              ? 'bg-red-800'
              : 'bg-slate-800';
          const icon =
            toast.type === 'success'
              ? 'fa-check-circle text-emerald-400'
              : toast.type === 'error'
              ? 'fa-triangle-exclamation text-red-400'
              : 'fa-info-circle text-sky-400';

          return (
            <div
              key={toast.id}
              className={`${bgColor} text-white px-4 py-3 rounded-xl shadow-xl flex items-center space-x-3 text-xs pointer-events-auto transition-all duration-300`}
            >
              <i className={`fa-solid ${icon} text-base`} />
              <span>{toast.message}</span>
            </div>
          );
        })}
      </div>
    </div>
  );
}
