import React, { useMemo, useState } from "react";
import { createRoot } from "react-dom/client";
import {
  AlertTriangle,
  BadgeCheck,
  ChevronLeft,
  ChevronRight,
  Download,
  Search,
  Upload
} from "lucide-react";
import * as XLSX from "xlsx";
import { parseWorkbookRows } from "./excelParser";
import "./styles.css";

const pageSize = 8;

const sampleRows = [
  row("GrabOn Fashion", "2026-05-01", 18400, 520, 76000, 84000, ""),
  row("CouponKart", "2026-05-01", 16300, 430, 64200, 70200, ""),
  row("DealMart", "2026-05-01", 15100, 395, 55800, 61100, ""),
  row("TravelSave", "2026-05-01", 22100, 185, 34600, 38200, "Revenue and conversion are weak; review campaign quality and coupon strength."),
  row("MegaStyle", "2026-05-01", 39200, 92, 28900, 33000, "High clicks but low sales; likely landing page friction or weak offer relevance."),
  row("HomeRush", "2026-05-01", 24000, 182, 29200, 31800, "Traffic is not converting well; check pricing, offers, and checkout completion."),
  row("GadgetHub", "2026-05-01", 26500, 61, 19500, 23100, "Severe traffic leakage; coupon mismatch or low purchase intent traffic suspected."),
  row("FreshCart", "2026-05-01", 18200, 415, 52000, 57500, "")
];

function row(brandName, date, clicks, sales, revenue, gmv, remarks) {
  return { "Brand Name": brandName, Date: date, Clicks: clicks, Sales: sales, Revenue: revenue, GMV: gmv, Remarks: remarks };
}

function App() {
  const [analysis, setAnalysis] = useState(() => analyzeRows(sampleRows));
  const [hasUploadedReport, setHasUploadedReport] = useState(false);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const [query, setQuery] = useState("");
  const [statusFilter, setStatusFilter] = useState("ALL");
  const [sortKey, setSortKey] = useState("performanceScore");
  const [page, setPage] = useState(1);
  const [opportunityPage, setOpportunityPage] = useState(1);
  const [wastePage, setWastePage] = useState(1);
  const [collapsePage, setCollapsePage] = useState(1);

  const topPerforming = useMemo(
    () => [...analysis.brands].sort((a, b) => b.performanceScore - a.performanceScore),
    [analysis]
  );
  const revenueOpportunity = useMemo(
    () => [...analysis.brands]
      .filter((item) => item.clicks > 0)
      .sort((a, b) => b.opportunityScore - a.opportunityScore || b.revenuePerClick - a.revenuePerClick),
    [analysis]
  );
  const opportunityTotalPages = Math.max(Math.ceil(revenueOpportunity.length / 5), 1);
  const currentOpportunityPage = Math.min(opportunityPage, opportunityTotalPages);
  const visibleOpportunity = revenueOpportunity.slice((currentOpportunityPage - 1) * 5, currentOpportunityPage * 5);
  const clickWaste = useMemo(
    () => [...analysis.brands]
      .filter((item) => item.clicks > 0)
      .sort((a, b) => b.wasteScore - a.wasteScore || b.clickStrength - a.clickStrength),
    [analysis]
  );
  const wasteTotalPages = Math.max(Math.ceil(clickWaste.length / 5), 1);
  const currentWastePage = Math.min(wastePage, wasteTotalPages);
  const visibleWaste = clickWaste.slice((currentWastePage - 1) * 5, currentWastePage * 5);
  const underperforming = useMemo(
    () => analysis.brands
      .filter((item) => item.status !== "GOOD" && (item.clickStrength >= 0.35 || item.severityScore >= 40))
      .sort((a, b) => b.severityScore - a.severityScore || b.clickStrength - a.clickStrength),
    [analysis]
  );
  const collapsing = useMemo(
    () => analysis.brands.filter((item) => item.isCollapsing).sort((a, b) => b.collapseSeverity - a.collapseSeverity),
    [analysis]
  );
  const collapseTotalPages = Math.max(Math.ceil(collapsing.length / 5), 1);
  const currentCollapsePage = Math.min(collapsePage, collapseTotalPages);
  const visibleCollapsing = collapsing.slice((currentCollapsePage - 1) * 5, currentCollapsePage * 5);

  const filteredBrands = useMemo(() => {
    const searched = analysis.brands.filter((item) => {
      const matchesQuery = item.brandName.toLowerCase().includes(query.toLowerCase());
      const matchesStatus = statusFilter === "ALL" || item.status === statusFilter;
      return matchesQuery && matchesStatus;
    });

    return [...searched].sort((a, b) => Number(b[sortKey]) - Number(a[sortKey]));
  }, [analysis, query, statusFilter, sortKey]);

  const totalPages = Math.max(Math.ceil(filteredBrands.length / pageSize), 1);
  const currentPage = Math.min(page, totalPages);
  const visibleRows = filteredBrands.slice((currentPage - 1) * pageSize, currentPage * pageSize);

  async function handleUpload(event) {
    const file = event.target.files?.[0];
    if (!file) return;

    setLoading(true);
    setError("");

    try {
      const buffer = await file.arrayBuffer();
      const workbook = XLSX.read(buffer, { type: "array", cellDates: true });
      const rows = parseWorkbookRows(workbook);

      if (!rows.length) {
        throw new Error("The uploaded sheet has no data.");
      }

      setAnalysis(analyzeRows(rows));
      setHasUploadedReport(true);
      setPage(1);
      setOpportunityPage(1);
      setWastePage(1);
      setCollapsePage(1);
    } catch (err) {
      setError(err.message || "Could not analyze this Excel file.");
    } finally {
      setLoading(false);
      event.target.value = "";
    }
  }

  return (
    <main className="min-h-screen bg-grabon-wash text-grabon-ink">
      <section className="mx-auto flex w-full max-w-7xl flex-col gap-6 px-4 py-5 sm:px-6 lg:px-8">
        <header className="flex flex-col gap-4 rounded-lg border border-grabon-line bg-white p-5 shadow-soft md:flex-row md:items-center md:justify-between">
          <div>
            <p className="text-xs font-black uppercase text-grabon-green">GrabOn Sales Intelligence Agent</p>
            <h1 className="mt-1 text-3xl font-black tracking-normal sm:text-4xl">Brand performance dashboard</h1>
            <p className="mt-2 max-w-2xl text-sm text-grabon-muted">
              Upload Excel data and analyze brand performance directly in the browser.
            </p>
          </div>
          <div className="flex flex-wrap gap-2">
            <button
              className="inline-flex h-11 items-center justify-center gap-2 rounded-lg border border-grabon-line bg-white px-4 text-sm font-extrabold text-grabon-ink"
              type="button"
              onClick={() => downloadReport(analysis)}
              disabled={!hasUploadedReport || !analysis.brands.length}
            >
              <Download size={18} />
              Download Report
            </button>
            <label className="inline-flex h-11 cursor-pointer items-center justify-center gap-2 rounded-lg bg-grabon-green px-4 text-sm font-extrabold text-white">
              <Upload size={18} />
              {loading ? "Analyzing..." : "Upload Excel"}
              <input className="hidden" type="file" accept=".xlsx,.xls,.csv" onChange={handleUpload} />
            </label>
          </div>
        </header>

        {error && (
          <div className="rounded-lg border border-red-200 bg-red-50 px-4 py-3 text-sm font-semibold text-grabon-red">
            {error}
          </div>
        )}

        <MetricBar summary={analysis.summary} />

        <section className="grid gap-4 lg:grid-cols-2">
          <Panel
            title="Top Performing Brands"
            subtitle="Top 5 highest scoring brands based on sales, clicks, and revenue."
            tone="green"
            hideAction
          >
            <div className="grid gap-3">
              {topPerforming.slice(0, 5).map((item) => (
                <PerformanceCard key={item.brandName} brand={item} />
              ))}
            </div>
          </Panel>

          <Panel
            title="Top Underperforming Brands"
            subtitle="Brands where traffic, sales, revenue, and efficiency are not balanced well."
            tone="red"
            hideAction
          >
            <div className="grid gap-3">
              {underperforming.slice(0, 5).map((item) => (
                <ProblemCard key={item.brandName} brand={item} />
              ))}
            </div>
          </Panel>
        </section>

        <section className="grid gap-4 lg:grid-cols-2">
          <Panel
            title="More Clicks Opportunity"
            subtitle="Top 5 brands where extra clicks are most likely to generate more revenue."
            tone="green"
            hideAction
          >
            <div className="grid gap-3">
              {visibleOpportunity.map((item) => (
                <OpportunityCard key={`${item.brandName}-opportunity`} brand={item} />
              ))}
            </div>
            {revenueOpportunity.length > 5 && (
              <div className="mt-4 flex items-center justify-between">
                <p className="text-sm font-semibold text-grabon-muted">Page {currentOpportunityPage} of {opportunityTotalPages}</p>
                <div className="flex gap-2">
                  <button
                    className="icon-button"
                    type="button"
                    onClick={() => setOpportunityPage((value) => Math.max(value - 1, 1))}
                    aria-label="Previous opportunity page"
                  >
                    <ChevronLeft size={18} />
                  </button>
                  <button
                    className="icon-button"
                    type="button"
                    onClick={() => setOpportunityPage((value) => Math.min(value + 1, opportunityTotalPages))}
                    aria-label="Next opportunity page"
                  >
                    <ChevronRight size={18} />
                  </button>
                </div>
              </div>
            )}
          </Panel>

          <Panel
            title="Click Wastage Brands"
            subtitle="Top 5 brands where clicks are currently being wasted."
            tone="red"
            hideAction
          >
            <div className="grid gap-3">
              {visibleWaste.map((item) => (
                <ProblemCard key={`${item.brandName}-waste`} brand={item} mode="waste" />
              ))}
            </div>
            {clickWaste.length > 5 && (
              <div className="mt-4 flex items-center justify-between">
                <p className="text-sm font-semibold text-grabon-muted">Page {currentWastePage} of {wasteTotalPages}</p>
                <div className="flex gap-2">
                  <button
                    className="icon-button"
                    type="button"
                    onClick={() => setWastePage((value) => Math.max(value - 1, 1))}
                    aria-label="Previous waste page"
                  >
                    <ChevronLeft size={18} />
                  </button>
                  <button
                    className="icon-button"
                    type="button"
                    onClick={() => setWastePage((value) => Math.min(value + 1, wasteTotalPages))}
                    aria-label="Next waste page"
                  >
                    <ChevronRight size={18} />
                  </button>
                </div>
              </div>
            )}
          </Panel>
        </section>

        <Panel
          title="Collapsing Brands"
          subtitle="Top 5 brands where sales and revenue are dropping over time."
          tone="red"
          hideAction
        >
          <div className="grid gap-3">
            {collapsing.length ? visibleCollapsing.map((item) => (
              <ProblemCard key={`${item.brandName}-collapse`} brand={item} mode="collapse" />
            )) : (
              <p className="text-sm font-semibold text-grabon-muted">No clear collapsing trend found from the uploaded date-wise data.</p>
            )}
          </div>
          {collapsing.length > 5 && (
            <div className="mt-4 flex items-center justify-between">
              <p className="text-sm font-semibold text-grabon-muted">Page {currentCollapsePage} of {collapseTotalPages}</p>
              <div className="flex gap-2">
                <button
                  className="icon-button"
                  type="button"
                  onClick={() => setCollapsePage((value) => Math.max(value - 1, 1))}
                  aria-label="Previous collapsing page"
                >
                  <ChevronLeft size={18} />
                </button>
                <button
                  className="icon-button"
                  type="button"
                  onClick={() => setCollapsePage((value) => Math.min(value + 1, collapseTotalPages))}
                  aria-label="Next collapsing page"
                >
                  <ChevronRight size={18} />
                </button>
              </div>
            </div>
          )}
        </Panel>

        <BrandTable
          brands={visibleRows}
          query={query}
          setQuery={(value) => {
            setQuery(value);
            setPage(1);
          }}
          statusFilter={statusFilter}
          setStatusFilter={(value) => {
            setStatusFilter(value);
            setPage(1);
          }}
          sortKey={sortKey}
          setSortKey={setSortKey}
          page={currentPage}
          totalPages={totalPages}
          onPrev={() => setPage((value) => Math.max(value - 1, 1))}
          onNext={() => setPage((value) => Math.min(value + 1, totalPages))}
        />
      </section>
    </main>
  );
}

function analyzeRows(rows) {
  const normalized = rows.map(normalizeRow).filter((item) => item.brandName);
  if (!normalized.length) {
    throw new Error("Missing data. Required columns: Brand Name, Clicks, Sales, Revenue, GMV.");
  }

  const groups = new Map();
  normalized.forEach((item) => {
    const current = groups.get(item.brandName) || {
      brandName: item.brandName,
      clicks: 0,
      sales: 0,
      revenue: 0,
      gmv: 0,
      revenueCurrencies: new Set(),
      gmvCurrencies: new Set(),
      timeline: []
    };

    current.clicks += item.clicks;
    current.sales += item.sales;
    current.revenue += item.revenue;
    current.gmv += item.gmv;
    if (item.revenueCurrency) current.revenueCurrencies.add(item.revenueCurrency);
    if (item.gmvCurrency) current.gmvCurrencies.add(item.gmvCurrency);
    if (item.date) {
      current.timeline.push({
        date: item.date,
        clicks: item.clicks,
        sales: item.sales,
        revenue: item.revenue
      });
    }
    groups.set(item.brandName, current);
  });

  const brands = [...groups.values()].map((item) => ({
    ...item,
    revenueCurrency: resolveCurrency(item.revenueCurrencies),
    gmvCurrency: resolveCurrency(item.gmvCurrencies)
  }));
  const clickBenchmark = buildRobustBenchmark(brands.map((item) => item.clicks));
  const salesBenchmark = buildRobustBenchmark(brands.map((item) => item.sales));
  const revenueBenchmark = buildRobustBenchmark(brands.map((item) => item.revenue));
  const conversionStats = buildConversionStats(brands);
  const revenuePerClickBenchmark = buildRobustBenchmark(
    brands.map((item) => safeDivide(item.revenue, item.clicks)).filter((value) => value > 0)
  );

  const scored = brands.map((item) => {
    const conversionRate = safeDivide(item.sales, item.clicks);
    const revenuePerClick = safeDivide(item.revenue, item.clicks);
    const clickStrength = robustStrength(item.clicks, clickBenchmark);
    const salesStrength = robustStrength(item.sales, salesBenchmark);
    const revenueStrength = robustStrength(item.revenue, revenueBenchmark);
    const conversionStrength = clamp(safeDivide(conversionRate, conversionStats.benchmark), 0, 1);
    const revenuePerClickStrength = robustStrength(revenuePerClick, revenuePerClickBenchmark);
    const performanceScore = Math.round(
      salesStrength * 35
      + revenueStrength * 30
      + conversionStrength * 25
      + clickStrength * 10
    );
    const severityScore = calculateSeverity(conversionRate, clickStrength, salesStrength, revenueStrength, conversionStats.benchmark);
    const wasteScore = calculateWasteScore(clickStrength, salesStrength, revenueStrength, conversionStrength);
    const opportunityScore = calculateOpportunityScore(revenuePerClickStrength, conversionStrength, salesStrength, revenueStrength);
    const status = classifyBrand(
      performanceScore,
      severityScore,
      clickStrength,
      salesStrength,
      revenueStrength,
      conversionRate,
      conversionStats.floor
    );
    const collapse = calculateCollapseTrend(item.timeline);

    return {
      ...item,
      conversionRate,
      clickToSaleDrop: 1 - Math.min(conversionRate, 1),
      clickStrength,
      salesStrength,
      revenueStrength,
      conversionStrength,
      revenuePerClick,
      revenuePerClickStrength,
      performanceScore: clamp(performanceScore, 0, 100),
      severityScore,
      wasteScore,
      opportunityScore,
      status,
      insight: buildInsight(status, performanceScore, clickStrength, salesStrength, revenueStrength, conversionRate),
      reason: buildReason(status, performanceScore, clickStrength, salesStrength, revenueStrength, conversionRate),
      possibleCauses: buildCauses(status, clickStrength, salesStrength, revenueStrength, conversionRate),
      opportunityReason: buildOpportunityReason(revenuePerClickStrength, conversionStrength, salesStrength, revenueStrength),
      wasteReason: buildWasteReason(clickStrength, salesStrength, revenueStrength, conversionRate),
      isCollapsing: collapse.isCollapsing,
      collapseSeverity: collapse.collapseSeverity,
      collapseReason: collapse.reason
    };
  });

  const ranked = scored.sort((a, b) => b.performanceScore - a.performanceScore).map((item, index) => ({ ...item, rank: index + 1 }));
  return { brands: ranked, summary: buildSummary(ranked) };
}

function normalizeRow(row) {
  return {
    brandName: stringValue(pick(row, ["Brand Name", "Brand", "Merchant", "Store", "Retailer", "Publisher", "Partner", "Advertiser", "Seller", "Vendor", "Campaign"])),
    date: stringValue(pick(row, ["Date", "Day", "Report Date", "Transaction Date", "Order Date"])),
    clicks: numberValue(pick(row, ["Clicks", "Click", "Total Clicks", "Visits", "Traffic", "Sessions", "Unique Clicks"])),
    sales: numberValue(pick(row, ["Sales", "Sale", "Orders", "Order", "Total Sales", "Transactions", "Conversions", "Approved Orders"])),
    revenue: numberValue(pick(row, ["Revenue", "Earnings", "Earning", "Commission", "Payout", "Income", "Net Revenue", "Total Revenue", "Amount", "Net Amount"])),
    revenueCurrency: detectCurrency(pick(row, ["Revenue", "Earnings", "Earning", "Commission", "Payout", "Income", "Net Revenue", "Total Revenue", "Amount", "Net Amount"])),
    gmv: numberValue(pick(row, ["GMV", "Gmv", "Gross Merchandise Value", "Gross Sales", "Order Value", "Sales Value", "Cart Value", "Basket Value"])),
    gmvCurrency: detectCurrency(pick(row, ["GMV", "Gmv", "Gross Merchandise Value", "Gross Sales", "Order Value", "Sales Value", "Cart Value", "Basket Value"])),
  };
}

function classifyBrand(performanceScore, severityScore, clickStrength, salesStrength, revenueStrength, conversionRate, conversionFloor) {
  if (((clickStrength > salesStrength * 2.5) && conversionRate < conversionFloor) || severityScore >= 65) {
    return "CRITICAL";
  }
  if (performanceScore >= 70 && conversionRate >= conversionFloor) {
    return "GOOD";
  }
  if (salesStrength < clickStrength * 0.7 || revenueStrength < clickStrength * 0.6) {
    return "WARNING";
  }
  return "WARNING";
}

function calculateSeverity(conversionRate, clickStrength, salesStrength, revenueStrength, conversionBenchmark) {
  const trafficWasteRisk = clamp(clickStrength - salesStrength, 0, 1) * 50;
  const revenueRisk = clamp(clickStrength - revenueStrength, 0, 1) * 30;
  const conversionRisk = clamp((conversionBenchmark - conversionRate) / conversionBenchmark, 0, 1) * 20;
  return Math.round(clamp(trafficWasteRisk + revenueRisk + conversionRisk, 0, 100));
}

function calculateWasteScore(clickStrength, salesStrength, revenueStrength, conversionStrength) {
  const trafficWaste = clamp(clickStrength - salesStrength, 0, 1) * 45;
  const revenueWaste = clamp(clickStrength - revenueStrength, 0, 1) * 30;
  const efficiencyWaste = clamp(1 - conversionStrength, 0, 1) * 25;
  return Math.round(clamp(trafficWaste + revenueWaste + efficiencyWaste, 0, 100));
}

function calculateOpportunityScore(revenuePerClickStrength, conversionStrength, salesStrength, revenueStrength) {
  return Math.round(clamp(
    revenuePerClickStrength * 40
    + conversionStrength * 30
    + salesStrength * 20
    + revenueStrength * 10,
    0,
    100
  ));
}

function buildConversionStats(brands) {
  const rates = brands
    .map((item) => safeDivide(item.sales, item.clicks))
    .filter((value) => Number.isFinite(value) && value > 0)
    .sort((a, b) => a - b);

  if (!rates.length) {
    return { benchmark: 0.03, floor: 0.02 };
  }

  return {
    benchmark: Math.max(percentile(rates, 0.6), 0.02),
    floor: Math.max(percentile(rates, 0.25), 0.01)
  };
}

function buildRobustBenchmark(values) {
  const clean = values
    .filter((value) => Number.isFinite(value) && value > 0)
    .sort((a, b) => a - b);

  if (!clean.length) return 1;
  return Math.max(percentile(clean, 0.9), average(clean), 1);
}

function calculateCollapseTrend(timeline) {
  const dated = timeline
    .map((item) => ({ ...item, sortValue: Date.parse(item.date) }))
    .filter((item) => Number.isFinite(item.sortValue))
    .sort((a, b) => a.sortValue - b.sortValue);

  if (dated.length < 4) {
    return { isCollapsing: false, collapseSeverity: 0, reason: "" };
  }

  const distinctMonths = new Set(dated.map((item) => monthKey(item.sortValue)));
  if (distinctMonths.size < 2) {
    return { isCollapsing: false, collapseSeverity: 0, reason: "" };
  }

  const midpoint = Math.floor(dated.length / 2);
  const previous = dated.slice(0, midpoint);
  const latest = dated.slice(midpoint);
  const previousSales = average(previous.map((item) => item.sales));
  const latestSales = average(latest.map((item) => item.sales));
  const previousRevenue = average(previous.map((item) => item.revenue));
  const latestRevenue = average(latest.map((item) => item.revenue));
  const previousClicks = average(previous.map((item) => item.clicks));
  const latestClicks = average(latest.map((item) => item.clicks));
  const salesDrop = safeDivide(latestSales, previousSales || 1);
  const revenueDrop = safeDivide(latestRevenue, previousRevenue || 1);
  const clicksDrop = safeDivide(latestClicks, previousClicks || 1);
  const isCollapsing = salesDrop <= 0.75 && revenueDrop <= 0.8;
  const collapseSeverity = Math.round(clamp((1 - salesDrop) * 55 + (1 - revenueDrop) * 35 + Math.max(0, 1 - clicksDrop) * 10, 0, 100));

  if (!isCollapsing) {
    return { isCollapsing: false, collapseSeverity: 0, reason: "" };
  }

  if (clicksDrop >= 0.9) {
    return {
      isCollapsing: true,
      collapseSeverity,
      reason: "Sales and revenue are falling even though clicks are staying near the earlier level."
    };
  }

  return {
    isCollapsing: true,
    collapseSeverity,
    reason: "Clicks, sales, and revenue are all falling over time, showing a collapsing trend."
  };
}

function buildInsight(status, performanceScore, clickStrength, salesStrength, revenueStrength, conversionRate) {
  if (status === "GOOD") {
    if (clickStrength >= 0.55 && salesStrength >= 0.55) return "This brand is performing well because it has both strong traffic and strong sales.";
    if (conversionRate >= 0.08) return "Sales efficiency is strong, so even moderate traffic is producing good business results.";
    return "This brand stays in the top group because its traffic, sales, and revenue are balanced well.";
  }
  if (clickStrength >= 0.7 && salesStrength <= 0.25) return "Traffic is very strong, but sales are too weak for that level of demand.";
  if (salesStrength < clickStrength * 0.7) return "Traffic is ahead of sales, so the brand is not converting enough of its visits.";
  if (revenueStrength < clickStrength * 0.6) return "Revenue is not keeping up with the traffic level, which weakens overall performance.";
  if (performanceScore < 50) return "Overall performance is weak because the brand is behind on multiple business signals.";
  return "This brand is not balanced enough across traffic, sales, and revenue.";
}

function buildReason(status, performanceScore, clickStrength, salesStrength, revenueStrength, conversionRate) {
  if (status === "GOOD") {
    if (clickStrength >= 0.55 && salesStrength >= 0.55) return "It ranks well because it has strong clicks, strong sales, and solid overall business volume.";
    if (conversionRate >= 0.08) return "It ranks well because its clicks are turning into sales efficiently.";
    return "It ranks well because sales, traffic, and revenue are balanced better than most brands in the file.";
  }
  if (clickStrength >= 0.7 && salesStrength <= 0.25) return "It ranks low because traffic is very high but sales are very low, so a lot of traffic is being wasted.";
  if (salesStrength < clickStrength * 0.7) return "It ranks low because sales are not matching traffic strongly enough.";
  if (revenueStrength < clickStrength * 0.6) return "It ranks low because revenue is weaker than the traffic and sales opportunity.";
  if (performanceScore < 50) return "It ranks low because its combined traffic, sales, revenue, and efficiency score is weak.";
  return "It ranks lower because its business signals are not strong enough overall.";
}

function buildCauses(status, clickStrength, salesStrength, revenueStrength, conversionRate) {
  if (status === "GOOD") return ["Strong sales", "Healthy traffic", "Good business mix"];
  if (clickStrength >= 0.7 && salesStrength <= 0.25) return ["High clicks", "Very low sales", "Traffic wasted"];
  if (salesStrength < clickStrength * 0.7) return ["Sales below traffic", "Weak conversion", "Opportunity loss"];
  if (revenueStrength < clickStrength * 0.6) return ["Low revenue", "Traffic mismatch", "Value not realized"];
  if (conversionRate < 0.03) return ["Low conversion", "Traffic inefficiency", "Sales weakness"];
  return ["Weak balance", "Sales lag", "Revenue lag"];
}

function buildOpportunityReason(revenuePerClickStrength, conversionStrength, salesStrength, revenueStrength) {
  if (revenuePerClickStrength >= 0.8 && conversionStrength >= 0.8) {
    return "Extra clicks are likely to create more revenue because this brand already earns strongly from each click and converts well.";
  }
  if (conversionStrength >= 0.8) {
    return "Extra clicks are promising here because the brand converts traffic into sales efficiently.";
  }
  if (revenueStrength >= 0.7) {
    return "Extra clicks can help because the brand already turns sales into strong revenue.";
  }
  return "This brand still has decent upside from more clicks because its revenue response is healthier than most brands.";
}

function buildWasteReason(clickStrength, salesStrength, revenueStrength, conversionRate) {
  if (clickStrength >= 0.7 && salesStrength <= 0.3) {
    return "Clicks are very high, but sales are very low, so a large share of traffic is being wasted.";
  }
  if (revenueStrength < clickStrength * 0.6) {
    return "Traffic is coming in, but revenue is not keeping pace with the click level.";
  }
  if (conversionRate < 0.03) {
    return "Clicks are being wasted because the conversion rate is too low.";
  }
  return "Sales and revenue are not matching the traffic strongly enough, so some clicks are being wasted.";
}

function buildSummary(brands) {
  const worst = [...brands].sort((a, b) => a.performanceScore - b.performanceScore)[0];
  const bestOpportunity = [...brands].sort((a, b) => b.opportunityScore - a.opportunityScore)[0];
  const biggestWaste = [...brands].sort((a, b) => b.wasteScore - a.wasteScore)[0];
  return {
    totalRevenue: brands.reduce((sum, item) => sum + item.revenue, 0),
    revenueCurrency: resolveCurrency(brands.map((item) => item.revenueCurrency).filter(Boolean)),
    totalSales: brands.reduce((sum, item) => sum + item.sales, 0),
    totalClicks: brands.reduce((sum, item) => sum + item.clicks, 0),
    criticalAlerts: brands.filter((item) => item.status === "CRITICAL").length,
    collapsingBrands: brands.filter((item) => item.isCollapsing).length,
    bestOpportunityBrand: bestOpportunity?.brandName || "-",
    biggestWasteBrand: biggestWaste?.brandName || "-",
    bestBrand: brands[0]?.brandName || "-",
    worstBrand: worst?.brandName || "-"
  };
}

function MetricBar({ summary }) {
  const metrics = [
    ["Total Revenue", money(summary.totalRevenue, summary.revenueCurrency)],
    ["Total Sales", number(summary.totalSales)],
    ["Total Clicks", number(summary.totalClicks)],
    ["Best Opportunity", summary.bestOpportunityBrand || "-"],
    ["Biggest Waste", summary.biggestWasteBrand || "-"],
    ["Best Brand", summary.bestBrand || "-"],
  ];

  return (
    <section className="grid gap-3 sm:grid-cols-2 lg:grid-cols-6">
      {metrics.map(([label, value]) => (
        <div key={label} className="rounded-lg border border-grabon-line bg-white p-4">
          <p className="text-xs font-black uppercase text-grabon-muted">{label}</p>
          <p className="mt-2 break-words text-xl font-black">{value}</p>
        </div>
      ))}
    </section>
  );
}

function Panel({ title, subtitle, tone, actionLabel, onAction, hideAction, children }) {
  const color = tone === "green" ? "text-grabon-green" : "text-grabon-red";
  return (
    <section className="rounded-lg border border-grabon-line bg-white p-4 shadow-soft">
      <div className="mb-4 flex flex-col gap-3 sm:flex-row sm:items-end sm:justify-between">
        <div>
          <h2 className={`text-xl font-black ${color}`}>{title}</h2>
          <p className="text-sm text-grabon-muted">{subtitle}</p>
        </div>
        {!hideAction && (
          <button className="h-10 rounded-lg border border-grabon-line px-3 text-sm font-extrabold" type="button" onClick={onAction}>
            {actionLabel}
          </button>
        )}
      </div>
      {children}
    </section>
  );
}

function PerformanceCard({ brand }) {
  return (
    <article className="rounded-lg border border-green-200 bg-green-50 p-4">
      <div className="flex items-start justify-between gap-3">
        <div>
          <h3 className="text-lg font-black">{brand.brandName}</h3>
          <p className="mt-1 text-sm text-grabon-muted">{brand.insight}</p>
        </div>
        <BadgeCheck className="shrink-0 text-grabon-green" size={24} />
      </div>
      <CardStats
        items={[
          ["Clicks", number(brand.clicks)],
          ["Sales", number(brand.sales)],
          ["Revenue", money(brand.revenue, brand.revenueCurrency)],
          ["Conversion", percent(brand.conversionRate)],
          ["Score", brand.performanceScore]
        ]}
      />
      <div className="mt-3 rounded-lg border border-green-200 bg-white p-3">
        <p className="text-xs font-black uppercase text-grabon-muted">Why High</p>
        <p className="mt-1 text-sm font-semibold text-grabon-ink">{brand.reason}</p>
      </div>
    </article>
  );
}

function OpportunityCard({ brand }) {
  return (
    <article className="rounded-lg border border-green-200 bg-green-50 p-4">
      <div className="flex items-start justify-between gap-3">
        <div>
          <h3 className="text-lg font-black">{brand.brandName}</h3>
          <p className="mt-1 text-sm text-grabon-muted">{brand.opportunityReason}</p>
        </div>
        <BadgeCheck className="shrink-0 text-grabon-green" size={24} />
      </div>
      <CardStats
        items={[
          ["Clicks", number(brand.clicks)],
          ["Sales", number(brand.sales)],
          ["Revenue", money(brand.revenue, brand.revenueCurrency)],
          ["Rev/Click", money(brand.revenuePerClick, brand.revenueCurrency)],
          ["Upside", brand.opportunityScore]
        ]}
      />
      <div className="mt-3 rounded-lg border border-green-200 bg-white p-3">
        <p className="text-xs font-black uppercase text-grabon-muted">Why More Clicks</p>
        <p className="mt-1 text-sm font-semibold text-grabon-ink">{brand.opportunityReason}</p>
      </div>
    </article>
  );
}

function ProblemCard({ brand, mode = "underperforming" }) {
  const whyTitle = mode === "collapse" ? "Why Collapsing" : mode === "waste" ? "Why Clicks Are Wasting" : "Why Low";
  const whyText = mode === "collapse" ? brand.collapseReason : mode === "waste" ? brand.wasteReason : brand.reason;
  const statLabel = mode === "collapse" ? "Collapse" : mode === "waste" ? "Waste" : "Severity";
  const statValue = mode === "collapse" ? brand.collapseSeverity : mode === "waste" ? brand.wasteScore : brand.severityScore;

  return (
    <article className="rounded-lg border border-red-200 bg-red-50 p-4">
      <div className="flex items-start justify-between gap-3">
        <div>
          <h3 className="text-lg font-black">{brand.brandName}</h3>
          <p className="mt-1 text-sm text-grabon-muted">{brand.insight}</p>
        </div>
        <AlertTriangle className="shrink-0 text-grabon-red" size={24} />
      </div>
      <CardStats
        items={[
          ["Clicks", number(brand.clicks)],
          ["Sales", number(brand.sales)],
          ["Revenue", money(brand.revenue, brand.revenueCurrency)],
          ["Conversion", percent(brand.conversionRate)],
          [statLabel, statValue]
        ]}
      />
      <div className="mt-3 rounded-lg border border-red-200 bg-white p-3">
        <p className="text-xs font-black uppercase text-grabon-muted">{whyTitle}</p>
        <p className="mt-1 text-sm font-semibold text-grabon-ink">{whyText}</p>
      </div>
      <div className="mt-3 flex flex-wrap gap-2">
        {brand.possibleCauses.map((cause) => (
          <span key={cause} className="rounded-full border border-red-200 bg-white px-2 py-1 text-xs font-bold text-grabon-red">
            {cause}
          </span>
        ))}
      </div>
    </article>
  );
}

function CardStats({ items }) {
  return (
    <div className="mt-4 grid grid-cols-2 gap-2 sm:grid-cols-5">
      {items.map(([label, value]) => (
        <div key={label} className="rounded-lg border border-white/80 bg-white p-3">
          <p className="text-xs font-black uppercase text-grabon-muted">{label}</p>
          <p className="mt-1 text-base font-black">{value}</p>
        </div>
      ))}
    </div>
  );
}

function BrandTable(props) {
  const {
    brands,
    query,
    setQuery,
    statusFilter,
    setStatusFilter,
    sortKey,
    setSortKey,
    page,
    totalPages,
    onPrev,
    onNext
  } = props;

  return (
    <section className="rounded-lg border border-grabon-line bg-white p-4 shadow-soft">
      <div className="mb-4 flex flex-col gap-3 lg:flex-row lg:items-end lg:justify-between">
        <div>
          <h2 className="text-xl font-black">All Brands Table</h2>
          <p className="text-sm text-grabon-muted">Search, filter, sort, and review every brand.</p>
        </div>
        <div className="flex flex-col gap-2 sm:flex-row">
          <label className="flex h-10 items-center gap-2 rounded-lg border border-grabon-line px-3">
            <Search size={16} className="text-grabon-muted" />
            <input
              className="w-44 outline-none"
              value={query}
              onChange={(event) => setQuery(event.target.value)}
              placeholder="Search brand"
            />
          </label>
          <select className="h-10 rounded-lg border border-grabon-line px-3" value={statusFilter} onChange={(event) => setStatusFilter(event.target.value)}>
            <option value="ALL">All status</option>
            <option value="GOOD">GOOD</option>
            <option value="WARNING">WARNING</option>
            <option value="CRITICAL">CRITICAL</option>
          </select>
          <select className="h-10 rounded-lg border border-grabon-line px-3" value={sortKey} onChange={(event) => setSortKey(event.target.value)}>
            <option value="revenue">Revenue</option>
            <option value="sales">Sales</option>
            <option value="clicks">Clicks</option>
            <option value="conversionRate">Conversion Rate</option>
            <option value="performanceScore">Score</option>
          </select>
        </div>
      </div>
      <div className="overflow-x-auto">
        <table className="w-full min-w-[920px] border-collapse">
          <thead>
            <tr className="border-b border-grabon-line text-left text-xs font-black uppercase text-grabon-muted">
              <th className="px-3 py-3">Rank</th>
              <th className="px-3 py-3">Brand</th>
              <th className="px-3 py-3">Status</th>
              <th className="px-3 py-3">Clicks</th>
              <th className="px-3 py-3">Sales</th>
              <th className="px-3 py-3">Revenue</th>
              <th className="px-3 py-3">Conversion</th>
              <th className="px-3 py-3">Score</th>
              <th className="px-3 py-3">Why</th>
            </tr>
          </thead>
          <tbody>
            {brands.map((brand) => (
              <tr key={brand.brandName} className="border-b border-grabon-line last:border-0">
                <td className="px-3 py-3 font-black">{brand.rank}</td>
                <td className="px-3 py-3 font-black">{brand.brandName}</td>
                <td className="px-3 py-3"><StatusBadge status={brand.status} /></td>
                <td className="px-3 py-3">{number(brand.clicks)}</td>
                <td className="px-3 py-3">{number(brand.sales)}</td>
                <td className="px-3 py-3">{money(brand.revenue, brand.revenueCurrency)}</td>
                <td className="px-3 py-3">{percent(brand.conversionRate)}</td>
                <td className="px-3 py-3 font-black">{brand.performanceScore}</td>
                <td className="max-w-xs px-3 py-3 text-sm text-grabon-muted">{brand.reason}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div className="mt-4 flex items-center justify-between">
        <p className="text-sm font-semibold text-grabon-muted">Page {page} of {totalPages}</p>
        <div className="flex gap-2">
          <button className="icon-button" type="button" onClick={onPrev} aria-label="Previous page">
            <ChevronLeft size={18} />
          </button>
          <button className="icon-button" type="button" onClick={onNext} aria-label="Next page">
            <ChevronRight size={18} />
          </button>
        </div>
      </div>
    </section>
  );
}

function StatusBadge({ status }) {
  const classes = {
    GOOD: "bg-green-100 text-grabon-green",
    WARNING: "bg-yellow-100 text-yellow-800",
    CRITICAL: "bg-red-100 text-grabon-red"
  };
  return <span className={`rounded-full px-2 py-1 text-xs font-black ${classes[status]}`}>{status}</span>;
}

function pick(row, keys) {
  const lowerMap = Object.fromEntries(Object.keys(row).map((key) => [key.trim().toLowerCase(), key]));
  const match = keys.find((key) => lowerMap[key.trim().toLowerCase()]);
  return match ? row[lowerMap[match.trim().toLowerCase()]] : "";
}

function stringValue(value) {
  return String(value ?? "").trim();
}

function numberValue(value) {
  if (typeof value === "number") return Number.isFinite(value) ? value : 0;
  const number = Number(String(value ?? "").replace(/[^0-9.-]/g, ""));
  return Number.isFinite(number) ? number : 0;
}

function detectCurrency(value) {
  const text = String(value ?? "").trim().toUpperCase();
  if (!text) return "INR";
  if (text.includes("$") || text.includes("USD") || text.includes("US$")) return "USD";
  if (text.includes("₹") || text.includes("INR") || text.includes("RS")) return "INR";
  return "INR";
}

function resolveCurrency(values) {
  const list = values instanceof Set ? [...values] : values;
  const unique = [...new Set((list || []).filter(Boolean))];
  if (!unique.length) return "INR";
  return unique.length === 1 ? unique[0] : "MIXED";
}

function average(values) {
  if (!values.length) return 0;
  return values.reduce((sum, value) => sum + value, 0) / values.length;
}

function percentile(values, ratio) {
  if (!values.length) return 0;
  const index = Math.max(0, Math.min(values.length - 1, Math.floor((values.length - 1) * ratio)));
  return values[index];
}

function robustStrength(value, benchmark) {
  if (!value || !benchmark) return 0;
  return clamp(Math.log1p(value) / Math.log1p(benchmark), 0, 1);
}

function monthKey(timestamp) {
  const date = new Date(timestamp);
  return `${date.getUTCFullYear()}-${String(date.getUTCMonth() + 1).padStart(2, "0")}`;
}

function safeDivide(numerator, denominator) {
  return denominator ? numerator / denominator : 0;
}

function clamp(value, minimum, maximum) {
  return Math.min(Math.max(value, minimum), maximum);
}

function money(value, currency = "INR") {
  if (currency === "USD") {
    return new Intl.NumberFormat("en-US", {
      style: "currency",
      currency: "USD",
      maximumFractionDigits: 0
    }).format(Number(value || 0));
  }

  if (currency === "INR") {
    return new Intl.NumberFormat("en-IN", {
      style: "currency",
      currency: "INR",
      maximumFractionDigits: 0
    }).format(Number(value || 0));
  }

  return number(value);
}

function number(value) {
  return new Intl.NumberFormat("en-IN").format(Number(value || 0));
}

function percent(value) {
  return `${(Number(value || 0) * 100).toFixed(2)}%`;
}

function downloadReport(analysis) {
  const workbook = XLSX.utils.book_new();
  const topPerforming = [...analysis.brands].sort((a, b) => b.performanceScore - a.performanceScore);
  const underperforming = analysis.brands
    .filter((item) => item.status !== "GOOD" && (item.clickStrength >= 0.35 || item.severityScore >= 40))
    .sort((a, b) => b.severityScore - a.severityScore || b.clickStrength - a.clickStrength);
  const revenueOpportunity = [...analysis.brands]
    .filter((item) => item.clicks > 0)
    .sort((a, b) => b.opportunityScore - a.opportunityScore || b.revenuePerClick - a.revenuePerClick);
  const clickWaste = [...analysis.brands]
    .filter((item) => item.clicks > 0)
    .sort((a, b) => b.wasteScore - a.wasteScore || b.clickStrength - a.clickStrength);
  const collapsing = analysis.brands
    .filter((item) => item.isCollapsing)
    .sort((a, b) => b.collapseSeverity - a.collapseSeverity);

  const summaryRows = [
    { Metric: "Total Revenue", Value: money(analysis.summary.totalRevenue, analysis.summary.revenueCurrency || "INR") },
    { Metric: "Total Sales", Value: number(analysis.summary.totalSales) },
    { Metric: "Total Clicks", Value: number(analysis.summary.totalClicks) },
    { Metric: "Critical Alerts", Value: number(analysis.summary.criticalAlerts) },
    { Metric: "Collapsing Brands", Value: number(analysis.summary.collapsingBrands) },
    { Metric: "Best Opportunity Brand", Value: analysis.summary.bestOpportunityBrand || "-" },
    { Metric: "Biggest Waste Brand", Value: analysis.summary.biggestWasteBrand || "-" },
    { Metric: "Best Brand", Value: analysis.summary.bestBrand || "-" },
    { Metric: "Worst Brand", Value: analysis.summary.worstBrand || "-" }
  ];

  const brandRows = analysis.brands.map((brand) => buildAllBrandsExportRow(brand));
  const topPerformingRows = topPerforming.map((brand) => buildTopPerformingExportRow(brand));
  const underperformingRows = underperforming.map((brand) => buildUnderperformingExportRow(brand));
  const opportunityRows = revenueOpportunity.map((brand) => buildOpportunityExportRow(brand));
  const wasteRows = clickWaste.map((brand) => buildWasteExportRow(brand));
  const collapsingRows = collapsing.map((brand) => buildCollapseExportRow(brand));

  XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet(summaryRows), "Summary");
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet(brandRows), "All Brands Table");
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet(topPerformingRows), "Top Performing");
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet(underperformingRows), "Underperforming");
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet(opportunityRows), "More Clicks");
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet(wasteRows), "Click Wastage");
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet(collapsingRows), "Collapsing");
  XLSX.writeFile(workbook, `sales-intelligence-report-${fileDateStamp()}.xlsx`);
}

function buildAllBrandsExportRow(brand) {
  return {
    Rank: brand.rank,
    "Brand Name": brand.brandName,
    Status: brand.status,
    Clicks: number(brand.clicks),
    Sales: number(brand.sales),
    Revenue: money(brand.revenue, brand.revenueCurrency),
    GMV: money(brand.gmv, brand.gmvCurrency),
    "Conversion Rate": percent(brand.conversionRate),
    "Performance Score": brand.performanceScore,
    Why: brand.reason
  };
}

function buildTopPerformingExportRow(brand) {
  return {
    Rank: brand.rank,
    "Brand Name": brand.brandName,
    Status: brand.status,
    Clicks: number(brand.clicks),
    Sales: number(brand.sales),
    Revenue: money(brand.revenue, brand.revenueCurrency),
    "Conversion Rate": percent(brand.conversionRate),
    Score: brand.performanceScore,
    "Why High": brand.reason,
    Insight: brand.insight
  };
}

function buildUnderperformingExportRow(brand) {
  return {
    Rank: brand.rank,
    "Brand Name": brand.brandName,
    Status: brand.status,
    Clicks: number(brand.clicks),
    Sales: number(brand.sales),
    Revenue: money(brand.revenue, brand.revenueCurrency),
    "Conversion Rate": percent(brand.conversionRate),
    Score: brand.performanceScore,
    Severity: brand.severityScore,
    "Why Low": brand.reason,
    "Possible Causes": brand.possibleCauses.join(", ")
  };
}

function buildOpportunityExportRow(brand) {
  return {
    Rank: brand.rank,
    "Brand Name": brand.brandName,
    Status: brand.status,
    Clicks: number(brand.clicks),
    Sales: number(brand.sales),
    Revenue: money(brand.revenue, brand.revenueCurrency),
    "Conversion Rate": percent(brand.conversionRate),
    "Revenue Per Click": money(brand.revenuePerClick, brand.revenueCurrency),
    Upside: brand.opportunityScore,
    "Why More Clicks": brand.opportunityReason
  };
}

function buildWasteExportRow(brand) {
  return {
    Rank: brand.rank,
    "Brand Name": brand.brandName,
    Status: brand.status,
    Clicks: number(brand.clicks),
    Sales: number(brand.sales),
    Revenue: money(brand.revenue, brand.revenueCurrency),
    "Conversion Rate": percent(brand.conversionRate),
    Score: brand.performanceScore,
    Waste: brand.wasteScore,
    "Why Clicks Are Wasting": brand.wasteReason
  };
}

function buildCollapseExportRow(brand) {
  return {
    Rank: brand.rank,
    "Brand Name": brand.brandName,
    Status: brand.status,
    Clicks: number(brand.clicks),
    Sales: number(brand.sales),
    Revenue: money(brand.revenue, brand.revenueCurrency),
    "Conversion Rate": percent(brand.conversionRate),
    Score: brand.performanceScore,
    Collapse: brand.collapseSeverity || 0,
    "Why Collapsing": brand.collapseReason || ""
  };
}

function fileDateStamp() {
  const date = new Date();
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, "0");
  const day = String(date.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

createRoot(document.getElementById("root")).render(<App />);
