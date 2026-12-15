const assert = require("node:assert/strict");
const { test } = require("node:test");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const code = fs.readFileSync(path.join(__dirname, "..", "app.js"), "utf8");
const api = vm.runInNewContext(code.split("    function initNavigation()")[0] + `
    return { CONFIG, state, buildPeriodDashboards, normalizeRecord, calculateGrowth,
        csvUrlForSheet, parseChannelCsv, getTarget, storeMonthlyMetric, promoInMonth,
        currentProfile, normalizeRequestPlan, formatProductPrice, parsePromoCsv, coversPeriod,
        normalizePopPlan, popMatchesChannel };
})();`, {
    window: {}, document: { getElementById() {}, querySelector() {} },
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

test("source uses the full sheet export, stable gid and the first sales record", () => {
    const channel = api.CONFIG.channels.find(c => c.key === "nfm");
    const url = new URL(api.csvUrlForSheet(channel.gid, 1));
    assert.ok(url.pathname.endsWith("/export"));
    assert.equal(url.searchParams.get("gid"), "275506097");
    assert.equal(url.searchParams.get("range"), "A:F");
    const records = api.parseChannelCsv("Year, Month,Specific SKU,SKU,Total Quantity Sold,Total Sales\n2026,1,S820-BK,,8,125.5\n2026,2,S820-WT,S820,-2,-30", channel);
    assert.equal(records.length, 2);
    assert.equal(records[0].qty, 8);
    assert.equal(records[0].sku, "S820");
    assert.equal(records[1].specificSku, "S820-WT");
    assert.throws(() => api.parseChannelCsv("<html>Sign in</html>", channel));
    assert.throws(() => api.parseChannelCsv("Year,Month,SKU,Qty,Sales\n2025,1,S820,1,10", channel));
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
    const products = api.buildPeriodDashboards({ nfm: records }, "2026-01", true);
    assert.equal(products.nfm.yearlyTotals[2026].sales, 970);
    assert.equal(products.nfm.baseSkus.join(","), "T921");
    assert.equal(d.productMixSinceStart.items[0].specificItems.length, 2);
    assert.equal(d.productMixSinceStart.items[0].qtyShare, 1);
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
    assert.equal(api.storeMonthlyMetric(42, "nfm", 7), 2);
    assert.equal(api.getTarget("all").qty, 13100);
    assert.equal(api.getTarget("all").sales, 1160000);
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
