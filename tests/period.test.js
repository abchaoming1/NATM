const assert = require("node:assert/strict");
const { test } = require("node:test");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const code = fs.readFileSync(path.join(__dirname, "..", "app.js"), "utf8");
const window = {};
vm.runInNewContext(fs.readFileSync(path.join(__dirname, "..", "pricing-data.js"), "utf8"), { window });
const api = vm.runInNewContext(code.split("    function initNavigation()")[0] + `
    return { CONFIG, state, buildPeriodDashboards, normalizeRecord, calculateGrowth, channelProgress,
        csvUrlForSheet, parseLedger, returnView, buildReturnBreakdown, getTarget, storeMonthlyMetric, promoInMonth,
        currentProfile, normalizeRequestPlan, formatProductPrice, lookupMsrp, parsePromoCsv, coversPeriod,
        normalizePopPlan, popMatchesChannel, pendingApprovalNotes };
})();`, {
    window, document: { getElementById() {}, querySelector() {} },
    // Simple unquoted fixtures exercise header handling without a network dependency.
    Papa: { parse(csv, options) {
        assert.equal(options.header, true);
        const [head, ...lines] = csv.split("\n");
        const fields = head.split(",").map(options.transformHeader);
        const data = lines.map(line => Object.fromEntries(line.split(",").map((cell, i) => [fields[i], cell])));
        return { data, errors: [], meta: { fields } };
    } }
});
const row = (Year, Month, SKU, Qty, Sales) => api.normalizeRecord({ Year, Month, SKU, Qty, Sales });

const sheets = api.CONFIG.sheets;
const salesHeader = "Channel,Year, Month,Specific SKU,SKU,Total Quantity Sold,Total Sales,Warehouse";
const returnsHeader = "Channel,Year,Month,Specific SKU,SKU,Return Quantity,Return Amount,Warehouse";

test("separate pending and billed orders count once each; the notice follows the current scope", t => {
    const { state } = api;
    const { sources, activeChannelKey } = state;
    t.after(() => Object.assign(state, { sources, activeChannelKey }));
    state.sources = api.parseLedger([salesHeader + ",Order Status",
        "RCW,2026,9,S820-ST-OR-US,S820,5,375,,Pending Approval",
        "RCW,2026,9,S820-ST-OR-US,S820,5,375,,Billed",
        "RCW,2026,9,POPKIT,POPKIT,10,0,,Pending Approval"].join("\n"), sheets.sales);
    state.activeChannelKey = "all";
    assert.equal(api.buildPeriodDashboards(state.sources, "2026-09").rcw.yearlyTotals[2026].sales, 750);
    assert.equal(api.pendingApprovalNotes(8).length, 0);
    assert.match(api.pendingApprovalNotes(9)[0], /RCW 待审批 5 件 .*375/);
    state.activeChannelKey = "nfm";
    assert.equal(api.pendingApprovalNotes(9).length, 0);
});

test("consolidated ledgers map channels, preserve specific SKUs and order months independently of rows", () => {
    const url = new URL(api.csvUrlForSheet(sheets.sales.gid, 1));
    assert.ok(url.pathname.endsWith("/export"));
    assert.equal(url.searchParams.get("gid"), "1612202601");
    assert.equal(url.searchParams.get("range"), "A:J");
    assert.equal(sheets.returns.gid, 1612202602);
    assert.equal(new URL(api.csvUrlForSheet(sheets.returns.gid, 1)).searchParams.get("range"), "A:J");
    const records = api.parseLedger([salesHeader, "NFM,2026,2,S820-BK,,8,125.5,",
        " AbT ,2026,1,S820-WT,S820,3,30,", "NFM,2024,12,S803-BK,S803,2,21,",
        "NFM,2025,1,,,,-5,", "NFM,2026,1,S820-WT,S820,-2,-30,"].join("\n"), sheets.sales);
    assert.equal(records.nfm[0].qty, 8);
    assert.equal(records.nfm[0].sku, "S820");
    assert.equal(records.abt[0].specificSku, "S820-WT");
    const d = api.buildPeriodDashboards(records, "2026-02").nfm;
    assert.equal(d.yearlyTotals[2025].sales, -5);
    assert.equal(d.yearlyTotals[2026].qty, 6);
    assert.equal(d.monthKeys[0], "2024-01");
    assert.equal(d.monthKeys.at(-1), "2026-02");
    assert.equal(d.monthlyRows[12].monthKey, "2025-01");
    assert.throws(() => api.parseLedger("<html>Sign in</html>", sheets.sales));
    assert.throws(() => api.parseLedger(salesHeader, sheets.returns));
    assert.throws(() => api.parseLedger(salesHeader + "\nXYZ,2026,1,,,1,120,", sheets.sales));
});

test("return rate matches channel-months, distinguishes missing and zero, and never subtracts returns from sales", () => {
    const sales = {
        nfm: [row(2026, 1, "S820", 500, 1000)], rcw: [row(2026, 1, "S820", 50, 100)],
        abt: [row(2026, 1, "S820", 40, 100), row(2026, 2, "S820", 60, 200), row(2026, 3, "S820", 80, 300)],
        bsm: [row(2026, 1, "S820", 20, 80), row(2026, 1, "POP", 5, 15)]
    };
    const returns = api.parseLedger([returnsHeader, "BSM,2026,2,,S820,-4,-5,", "BSM,2026,1,,S820,-2,-10,",
        "Abt,2026,1,,S820,-1,-20,", "Abt,2026,1,,S820,-3,-30,", "Abt,2026,2,,S820,0,0,",
        "Abt,2026,3,,S820,,-2,", "Abt,2026,4,,S820,-6,-30,", "BSM,2026,1,,POP,-1,0,",
        "RCW,2025,1,,S820,-6,-60,"].join("\n"), sheets.returns);
    const d = api.buildPeriodDashboards(sales, "2026-03", returns);
    assert.equal(d.all.yearlyTotals[2026].qty, 750);
    assert.equal(d.all.yearlyTotals[2026].sales, 1795);
    assert.equal(d.all.returns.rate, 10 / 120);
    assert.equal(d.all.returns.covered.join(","), "Abt,BSM");
    assert.equal(d.nfm.returns.rate, null);
    assert.equal(d.rcw.returns.rate, null);
    assert.equal(d.bsm.returns.missingSales.join(","), "2");
    assert.equal(d.abt.returns.months.join(","), "1,2");
    assert.equal(d.abt.returns.rate, 4 / 100);
    assert.equal(api.buildPeriodDashboards(sales, "2026-01", returns).abt.returns.rate, 4 / 40);
    const zeros = api.buildPeriodDashboards({ nfm: sales.nfm, abt: [] }, "2026-01",
        { nfm: [row(2026, 1, "S820", 0, 0)], abt: returns.abt });
    assert.equal(zeros.nfm.returns.rate, 0);
    assert.equal(zeros.abt.returns.rate, null);
});

test("historical returns cover a full year without changing the current cutoff or double counting RMA notes", () => {
    const sales = { abt: [row(2024, 9, "T921", 50, 100), row(2025, 12, "S820", 60, 300),
        row(2026, 1, "S820", 100, 500)], rcw: [], nfm: [], bsm: [] };
    const records = api.parseLedger([returnsHeader + ",退货口径,核对备注",
        "Abt,2024,9,,T921,-1,-10,,申请,",
        "Abt,2025,12,,S820,-3,,,申请,整单差异",
        "Abt,2025,12,,S821,-1,-25,,申请,整单差异",
        "BSM,2025,8,,POP,-1,0,,申请,8 月待核实",
        "Abt,2026,1,,S820,-2,-50,,,",
        "Abt,2026,9,,S820,-4,-75,,申请,"
    ].join("\n"), sheets.returns);
    const dashboards = api.buildPeriodDashboards(sales, "2026-01", records);
    const view = (year, key) => api.returnView(dashboards, records, year, key);
    assert.equal(view(2024, "all").info.rate, 1 / 50);
    const past = view(2025, "all");
    assert.equal(past.info.requested, 4);
    assert.equal(past.info.unpriced, 3);
    assert.equal(past.info.amount, 25);
    assert.equal(past.info.rate, 4 / 60);
    assert.equal(past.notes.filter(n => n.includes("整单")).length, 1);
    assert.ok(!past.notes.some(n => n.includes("月份待核实")));
    assert.equal(view(2025, "abt").notes.length, 1);
    assert.equal(view(2025, "rcw").info.rate, null);
    assert.equal(api.returnView(dashboards, records, 2025, "all").info.quantity, 4);
    assert.equal(view(2026, "all").info.quantity, 2);
    assert.equal(dashboards.all.returns.rate, 2 / 100);
});

test("return trend and SKU breakdown reconcile across channels, adjustments, filters and missing values", () => {
    const orders = [row(2026, 1, "S820", 100, 1000), row(2026, 3, "T921", 50, 800)];
    const sales = { nfm: orders, abt: orders, rcw: orders, bsm: orders };
    const returns = api.parseLedger([returnsHeader,
        "BSM,2026,1,S820-BK,S820,-5,-70,", "BSM,2026,1,S820-BK,S820,1,10,",
        "BSM,2026,1,S820-WT,S820,-1,-5,", "BSM,2026,2,,POP,0,0,",
        "BSM,2026,3,,T921,,-15,", "Abt,2026,1,S820-WT,S820,-2,-25,",
        "Abt,2026,3,,T921,-1,,", "Abt,2026,4,,T921,-3,-100,"
    ].join("\n"), sheets.returns);
    const d = api.buildPeriodDashboards(sales, "2026-03", returns);
    const data = api.buildReturnBreakdown([d.bsm, d.abt], d.all.yearKeys[2026], "sku", "qty");
    assert.equal(d.all.returns.amount, 105);
    assert.equal(d.all.returns.quantity, 8);
    assert.equal(d.nfm.returns.amount, null);
    assert.equal(d.all.returns.rate, 8 / 250);
    assert.deepEqual([...data.series[0].data], [5, null, null]);
    assert.deepEqual([...data.series[1].data], [2, null, 1]);
    assert.equal(data.ranking[0].name, "S820");
    assert.equal(data.ranking[0].qty, 7);
    assert.equal(data.ranking[0].sales, 90);
    assert.equal(data.ranking[0].channels.size, 2);
    const individual = api.buildReturnBreakdown([d.bsm], d.bsm.yearKeys[2026], "specificSku", "sales");
    assert.deepEqual([...individual.series[0].data], [65, null, 15]);
    assert.equal(individual.ranking[0].name, "S820-BK");
    assert.equal(individual.ranking[1].qty, null);
    const filtered = api.buildPeriodDashboards(sales, "2026-02", returns);
    assert.equal(filtered.all.returns.amount, 90);
    assert.equal(filtered.bsm.returns.months.join(","), "1");
    assert.equal(api.buildReturnBreakdown([d.nfm], d.nfm.yearKeys[2026], "sku", "sales").series.length, 0);
});

test("net totals include adjustments, amount-only rows, quantity-only rows and returns exactly once", () => {
    const records = [
        row(2026, 1, "T921-BK", 11, "$1,000.50"),
        row(2026, 1, "T921-BK", -1, "($50.50)"),
        row(2026, 1, "", "", -30),
        row(2026, 1, "T921-WT", 2, ""),
        row(2026, 1, "T921-WT", "", 20),
        row(2026, 1, "POP", 0, 10)
    ];
    const d = api.buildPeriodDashboards({ nfm: records }, "2026-01").nfm;
    assert.equal(d.yearlyTotals[2026].qty, 12);
    assert.equal(d.monthlyTotals["2026-01"].sales, 950);
    assert.equal(d.productMixSinceStart.totalSales, 970);
    assert.equal(d.baseSkus.join(","), "T921");
    assert.equal(d.productMixSinceStart.items[0].specificItems.length, 2);
    assert.equal(d.productMixSinceStart.items[0].qtyShare, 1);
});

test("headphone units exclude materials and credits but retain samples and unpriced units across channels", () => {
    const orders = [
        row(2025, 8, "8020800242", 300, 0), row(2025, 11, "Over / Under Receiving", -1, -432),
        row(2025, 11, "S820", 15, 1500), row(2026, 1, "POPGRA", 1, 0),
        row(2026, 1, "POP", 5, 0), row(2026, 1, "POPKIT", 10, 0),
        row(2026, 1, "E320", 3, 0), row(2026, 1, "C120", 2, ""),
        row(2026, 1, "S820-POP-KIT", 3, 0), row(2026, 1, "S820-BK", 4, 450),
        row(2026, 1, "T010-WT", 6, 600), row(2026, 2, "C610", 30, 3100)
    ];
    const channels = api.buildPeriodDashboards({ nfm: orders, abt: orders, rcw: orders, bsm: orders }, "2026-01");
    for (const key of ["nfm", "abt", "rcw", "bsm", "all"]) {
        const d = channels[key], factor = key === "all" ? 4 : 1;
        assert.equal(d.yearlyTotals[2025].qty, 15 * factor);
        assert.equal(d.yearlyTotals[2025].sales, 1068 * factor);
        assert.equal(d.yearlyTotals[2026].qty, 15 * factor);
        assert.equal(d.monthlyTotals["2026-01"].qty, 15 * factor);
        assert.equal(d.productMixSinceStart.totalQty, 15 * factor);
        assert.equal(d.productMixSinceStart.items.find(item => item.sku === "S820").specificItems.length, 1);
        assert.equal(d.baseSkus.length, 4);
    }
});

test("common cutoff excludes future sales, compares the same months and preserves full prior years", () => {
    const data = [row(2025, 1, "S820", 5, 500), row(2025, 12, "S820", 5, 500),
        row(2026, 1, "S820", 6, 660), row(2026, 8, "S820", 3, 300)];
    const sources = { nfm: data, abt: data, bsm: data, rcw: data };
    const d = api.buildPeriodDashboards(sources, "2026-07").all;
    assert.equal(d.yearlyTotals[2025].sales, 4000);
    assert.equal(d.samePeriodByYear[2025].sales, 2000);
    assert.equal(d.yearlyTotals[2026].sales, 2640);
    assert.equal(d.productMixSinceStart.totalQty, 24);
    assert.equal(d.historicalMix().totalQty, 44);
    assert.equal(api.buildPeriodDashboards(sources, "2026-08").all.yearlyTotals[2026].sales, 3840);
    assert.equal(api.calculateGrowth(2640, 2000), 0.32);
    assert.equal(api.calculateGrowth(10, 0), null);
    assert.equal(api.storeMonthlyMetric(42, "nfm", 7), 1.5);
    assert.equal(api.getTarget("all").qty, 13100);
    assert.equal(api.getTarget("all").sales, 1160000);
});

test("NFM uses four main stores for channel and SKU monthly averages", () => {
    const profile = api.CONFIG.channelProfiles.nfm;
    assert.equal(api.CONFIG.storeCounts.nfm, 4);
    assert.equal(profile.storeRegions.length, 4);
    assert.ok(profile.storeRegions.includes("NE: Omaha"));
    assert.match(profile.storeSummary, /4 家主门店/);
    assert.equal(api.storeMonthlyMetric(96, "nfm", 12), 2);
    assert.equal(api.storeMonthlyMetric(12000, "nfm", 12), 250);
});

test("published price data has only MSRP and archived offers have only retail fields", () => {
    for (const { key } of api.CONFIG.channels) {
        const { exact, base } = window.CHANNEL_MSRP[key];
        for (const [level, entries] of [["specific", exact], ["base", base]]) {
            assert.ok(Object.keys(entries).length);
            for (const [sku, price] of Object.entries(entries)) {
                assert.ok(Number.isFinite(price));
                assert.equal(api.lookupMsrp(key, { level, sku }), price);
            }
        }
        for (const offer of api.CONFIG.promoCalendars[key].rows) {
            assert.deepEqual(Object.keys(offer).sort(),
                ["date", "discount", "models", "month", "priceAsIs", "priceToBe", "product", "saving"]);
        }
    }
});

test("target progress compares the same months across all three years for either metric", () => {
    const records = [
        row(2024, 1, "S820", 10, 100), row(2024, 12, "S820", 10, 100),
        row(2025, 2, "S820", 12, 150), row(2025, 4, "POP", 3, 0), row(2025, 12, "S820", 15, 250),
        row(2026, 1, "S820", 9, 180), row(2026, 12, "S820", 21, 420)
    ];
    const progress = (month, metric) => api.channelProgress(
        api.buildPeriodDashboards({ nfm: records }, "2026-" + month).nfm, metric);
    assert.deepEqual({ ...progress("06", "qty") }, { prior: 12, current: 9, priorGrowth: 0.2, growth: -0.25 });
    assert.deepEqual({ ...progress("06", "sales") }, { prior: 150, current: 180, priorGrowth: 0.5, growth: 0.2 });
    assert.deepEqual({ ...progress("12", "sales") }, { prior: 400, current: 600, priorGrowth: 1, growth: 0.5 });
    assert.deepEqual({ ...progress("01", "qty") }, { prior: null, current: 9, priorGrowth: null, growth: null });
    const zero = api.buildPeriodDashboards({ abt: [row(2024, 1, "S820", 1, 50), row(2025, 1, "S820", 0, 0)] }, "2026-01");
    assert.deepEqual({ ...api.channelProgress(zero.abt, "sales") }, { prior: 0, current: null, priorGrowth: -1, growth: null });
});

test("missing source cannot be displayed as the combined NATM total", () => {
    const records = [row(2026, 1, "S820", 1, 100)];
    const d = api.buildPeriodDashboards({ nfm: records, abt: records, bsm: records }, "2026-08");
    assert.equal(d.all, undefined);
    assert.equal(d.nfm.yearlyTotals[2026].qty, 1);
    assert.equal(d.nfm.reported.has("2026-08"), false);
});

test("unreported month and explicitly recorded zero are different", () => {
    const records = [row(2025, 1, "S820", 4, 400), row(2025, 2, "S820", 5, 500), row(2026, 2, "S820", 0, 0)];
    const d = api.buildPeriodDashboards({ rcw: records }, "2026-02").rcw;
    assert.equal(d.monthlyRows.at(-2).sales, null);
    assert.equal(d.monthlyRows.at(-2).qtyYoY, null);
    assert.equal(d.monthlyRows.at(-1).sales, 0);
    assert.equal(d.monthlyRows.at(-1).qtyYoY, -1);
    assert.equal(row(2026, 2, "S820", "", ""), null);
    assert.equal(row(2026, 13, "S820", 1, 100), null);
});

test("a promotion spanning two months appears in both filters", () => {
    const promo = { month: "April", date: "4.29-5.10" };
    assert.equal(api.promoInMonth(promo, "April"), true);
    assert.equal(api.promoInMonth(promo, "May"), true);
    assert.equal(api.promoInMonth(promo, "June"), false);
});

test("edits to the POP plan and sample requests take precedence over the defaults", () => {
    api.state.popPlan = { currentCombos: [{ channel: "nfm", products: "s820、S820 / T921", popFormat: "120cm" }] };
    assert.equal(api.currentProfile("nfm").popSkus.join(","), "S820,T921");
    assert.equal(api.currentProfile("rcw").popSkus.length, 0);
    const request = { id: "sample-request-openrun-air-2", bulkRequest: "Custom" };
    assert.equal(api.normalizeRequestPlan({ rows: [request] }).rows[0].bulkRequest, "Custom");
    assert.equal(api.normalizeRequestPlan({ rows: [] }).rows.length, 0);
    assert.equal(api.formatProductPrice(149.959), "$149.95");
    assert.equal(api.formatProductPrice(101), "$101.00");
});

const calendarHeader = "年份,活动,开始时间,结束时间,产品,SKU,折前价,取整折后价,折扣力度";

test("POP updates preserve old records and split only recognized channel prefixes", () => {
    const saved = { updates: [
        { id: "first", oldSku: "NFM / BSM · S803", newSku: "NCE", updatedTime: "pending" },
        { id: "second", oldSku: "S820 · BK", newSku: "S821" }
    ] };
    const plan = api.normalizePopPlan(saved);
    assert.equal(plan.updates[0].channel, "NFM / BSM");
    assert.equal(plan.updates[0].oldSku, "S803");
    assert.equal(plan.updates[0].updatedTime, "pending");
    assert.equal(plan.updates[1].channel, "");
    assert.equal(plan.updates[1].oldSku, "S820 · BK");
    assert.deepEqual(api.normalizePopPlan(plan), plan);
    assert.equal(api.popMatchesChannel(plan.updates[1].channel, "abt"), true);
});

test("POP filters respect shared plans, individual channels and the all-channel view", () => {
    const plan = api.normalizePopPlan(null);
    const count = key => plan.updates.filter(row => api.popMatchesChannel(row.channel, key)).length;
    assert.equal(count("all"), 3);
    assert.equal(count("nfm"), 3);
    assert.equal(count("rcw"), 2);
    assert.equal(count("bsm"), 3);
    assert.equal(count("abt"), 0);
    assert.equal(api.popMatchesChannel("NFM、Abt", "abt"), true);
    assert.equal(api.popMatchesChannel("NFM2", "nfm"), false);
});

test("the shared calendar counts a cross-month promotion once and ignores empty year placeholders", () => {
    const { rows, skipped } = api.parsePromoCsv([calendarHeader,
        "2027,Sale,1.21,2.3,Alpha,A101,159.95,109.95,31%",
        "2027,,1.1,1.18,Beta,B102,169.95,129.95,24%",
        "2027,,,,,,,,",
        "2027,,2.15,2.21,Charlie,C103,179.95,124.95,31%"
    ].join("\n"));
    assert.equal(skipped.length, 0);
    assert.equal(rows.length, 3);
    assert.equal(rows.filter(row => api.coversPeriod(row, "2027-01")).length, 2);
    assert.equal(rows.filter(row => api.coversPeriod(row, "2027-02")).length, 2);
    assert.equal(rows[0].start, "2027-01-01");
    assert.equal(rows[1].end, "2027-02-03");
    assert.equal(rows[1].discount, 0.31);
    assert.equal(rows[1].offer, 109.95);
    assert.equal(rows[2].activity, "");
});

test("labels are shared only within a continuous group with the same dates", () => {
    const { rows, skipped } = api.parsePromoCsv([calendarHeader,
        "2027,Event,2.4,2.15,Product 1,T100,159.95,109.95,31%",
        "2027,,2.4,2.15,Product 2,T101,$179.95,,",
        "2027,,2.15,2.28,Product 3,T102,179.95,0,1",
        "2027,,2.29,2.31,Product 4,T103,199.95,100,50%"
    ].join("\n"));
    assert.equal(rows[1].activity, "Event");
    assert.equal(rows[1].price, 179.95);
    assert.equal(rows[1].offer, null);
    assert.equal(rows[1].discount, null);
    assert.equal(rows[2].activity, "");
    assert.equal(rows[2].offer, 0);
    assert.equal(skipped.length, 1);
    assert.throws(() => api.parsePromoCsv("Not a calendar"));
});

test("calendar supports new years and Google date cells without hardcoded year limits", () => {
    const { rows } = api.parsePromoCsv([calendarHeader,
        "2027,Holiday,12.26,1.2,Alpha,A101,120,90,25%",
        "2028,Event,2/28/2028,2028-02-29,Beta,B102,200,150,0.25"
    ].join("\n"));
    assert.equal(rows.length, 2);
    assert.equal(rows[0].end, "2028-01-02");
    assert.equal(api.coversPeriod(rows[0], "2028-01"), true);
    assert.equal(rows[1].end, "2028-02-29");
    assert.equal(rows[1].discount, 0.25);
});
