(function() {
    const WORKBOOK_ID = "1-3zBJZvum5M7yLED_ZUbpMugmkWZeTCFZVAvs1F4QqE";
    const CHANNEL_PRODUCT_PRICING = window.CHANNEL_PRODUCT_PRICING || {};
    const PROMO_CALENDARS = {
        nfm: {
            source: "20260414 Shokz Q2 Promotion Calendar-NFM.xlsx",
            rows: [
                { month: "April", date: "4.29-5.10", product: "OpenRun Pro2", discount: 0.2, priceAsIs: 179.95, priceToBe: 139.95, saving: 40, rebate: 22.32, models: ["S820-ST-BK", "S820-ST-OR", "S821-MN-BK", "S821-MN-OR"] },
                { month: "April", date: "4.29-5.10", product: "OpenRun", discount: 0.3, priceAsIs: 129.95, priceToBe: 89.95, saving: 40, rebate: 22.32, models: ["S803-MN-BK", "S803-MN-BL", "S803-ST-BK", "S803-ST-BL", "S803-ST-RD"] },
                { month: "April", date: "4.29-5.10", product: "OpenFit 2+", discount: 0.15, priceAsIs: 199.95, priceToBe: 169.95, saving: 30, rebate: 16.74, models: ["T921-ST-BK", "T921-ST-GY"] },
                { month: "April", date: "4.29-5.10", product: "OpenDots ONE", discount: 0.2, priceAsIs: 199.95, priceToBe: 159.95, saving: 40, rebate: 22.32, models: ["E310-ST-BK", "E310-ST-BG"] },
                { month: "May", date: "5.18-5.25", product: "OpenFit Air", discount: 0.3, priceAsIs: 119.95, priceToBe: 79.95, saving: 40, rebate: 22.32, models: ["T511-ST-BK", "T511-ST-WT", "T511-ST-PK"] },
                { month: "May", date: "5.18-5.25", product: "OpenMove", discount: 0.3, priceAsIs: 79.95, priceToBe: 54.95, saving: 25, rebate: 13.95, models: ["S661-ST-BL", "S661-ST-GY", "S661-ST-PK", "S661-ST-WT"] }
            ]
        },
        rcw: {
            source: "20260414 Shokz Q2 Promotion Calendar-RCW.xlsx",
            rows: [
                { month: "April", date: "4.29-5.10", product: "OpenRun Pro2", discount: 0.2, priceAsIs: 179.95, priceToBe: 139.95, saving: 40, rebate: 24, models: ["S820-ST-BK", "S820-ST-OR", "S821-MN-BK", "S821-MN-OR"] },
                { month: "April", date: "4.29-5.10", product: "OpenRun", discount: 0.3, priceAsIs: 129.95, priceToBe: 89.95, saving: 40, rebate: 24, models: ["S803-MN-BK", "S803-MN-BL", "S803-ST-BK", "S803-ST-BL", "S803-ST-RD"] },
                { month: "April", date: "4.29-5.10", product: "OpenFit 2+", discount: 0.15, priceAsIs: 199.95, priceToBe: 169.95, saving: 30, rebate: 18, models: ["T921-ST-BK", "T921-ST-GY"] },
                { month: "April", date: "4.29-5.10", product: "OpenDots ONE", discount: 0.2, priceAsIs: 199.95, priceToBe: 159.95, saving: 40, rebate: 24, models: ["E310-ST-BK", "E310-ST-BG"] },
                { month: "May", date: "5.18-5.25", product: "OpenFit Air", discount: 0.3, priceAsIs: 119.95, priceToBe: 79.95, saving: 40, rebate: 24, models: ["T511-ST-BK", "T511-ST-WT", "T511-ST-PK"] },
                { month: "May", date: "5.18-5.25", product: "OpenMove", discount: 0.3, priceAsIs: 79.95, priceToBe: 54.95, saving: 25, rebate: 15, models: ["S661-ST-BL", "S661-ST-GY", "S661-ST-PK", "S661-ST-WT"] }
            ]
        },
        abt: {
            source: "20260414 Shokz Q2 Promotion Calendar-Abt.xlsx",
            rows: [
                { month: "April", date: "4.29-5.10", product: "OpenRun Pro2", discount: 0.2, priceAsIs: 179.95, priceToBe: 139.95, saving: 40, rebate: 24, models: ["S820-ST-BK", "S820-ST-OR", "S821-MN-BK", "S821-MN-OR"] },
                { month: "April", date: "4.29-5.10", product: "OpenRun", discount: 0.3, priceAsIs: 129.95, priceToBe: 89.95, saving: 40, rebate: 24, models: ["S803-MN-BK", "S803-MN-BL", "S803-ST-BK", "S803-ST-BL", "S803-ST-RD"] },
                { month: "April", date: "4.29-5.10", product: "OpenFit 2+", discount: 0.15, priceAsIs: 199.95, priceToBe: 169.95, saving: 30, rebate: 18, models: ["T921-ST-BK", "T921-ST-GY"] },
                { month: "April", date: "4.29-5.10", product: "OpenDots ONE", discount: 0.2, priceAsIs: 199.95, priceToBe: 159.95, saving: 40, rebate: 24, models: ["E310-ST-BK", "E310-ST-BG"] },
                { month: "May", date: "5.18-5.25", product: "OpenFit Air", discount: 0.3, priceAsIs: 119.95, priceToBe: 79.95, saving: 40, rebate: 24, models: ["T511-ST-BK", "T511-ST-WT", "T511-ST-PK"] },
                { month: "May", date: "5.18-5.25", product: "OpenMove", discount: 0.3, priceAsIs: 79.95, priceToBe: 54.95, saving: 25, rebate: 15, models: ["S661-ST-BL", "S661-ST-GY", "S661-ST-PK", "S661-ST-WT"] }
            ]
        },
        bsm: {
            source: "20260411 Shokz Q2 Promotion Calendar-BSM.xlsx",
            rows: [
                { month: "Jan", date: "1.1-1.14", product: "OpenRun Pro", discount: 0.3, priceAsIs: 159.95, priceToBe: 109.95, saving: 50, rebate: 30, models: ["S810STBK", "S810STBL", "S810STPK", "S811MNBG", "S811MNBK"] },
                { month: "Jan", date: "1.1-1.14", product: "OpenSwim Pro", discount: 0.15, priceAsIs: 179.95, priceToBe: 149.95, saving: 30, rebate: 18, models: ["S710STRD", "S710STGY"] },
                { month: "Jan", date: "1.7-1.20", product: "OpenFit", discount: 0.15, priceAsIs: 159.95, priceToBe: 134.95, saving: 25, rebate: 15, models: ["T910STBG", "T910STBK"] },
                { month: "Jan", date: "1.7-1.20", product: "OpenFit2", discount: 0.15, priceAsIs: 179.95, priceToBe: 149.95, saving: 30, rebate: 18, models: ["T920STBG", "T920STBK"] },
                { month: "Feb", date: "1.26-2.3", product: "OpenMove", discount: 0, priceAsIs: 79.95, priceToBe: 49.95, saving: 30, rebate: 18, models: ["S661STBL", "S661STGY", "S661STPK", "S661STWT"] },
                { month: "Feb", date: "2.4-2.14", product: "OpenRun Pro2", discount: 0.15, priceAsIs: 179.95, priceToBe: 149.95, saving: 30, rebate: 18, models: ["S820STBK", "S820STOR", "S821MNBK", "S821MNOR"] },
                { month: "Feb", date: "2.4-2.14", product: "OpenFit Air", discount: 0.3, priceAsIs: 119.95, priceToBe: 79.95, saving: 40, rebate: 24, models: ["T511STBK", "T511STWT", "T511STPK"] },
                { month: "Feb", date: "2.4-2.14", product: "OpenSwim Pro", discount: 0.2, priceAsIs: 179.95, priceToBe: 139.95, saving: 40, rebate: 24, models: ["S710STRD", "S710STGY"] },
                { month: "Feb", date: "2.4-2.14", product: "OpenRun", discount: 0.3, priceAsIs: 129.95, priceToBe: 89.95, saving: 40, rebate: 24, models: ["S803MNBK", "S803MNBL", "S803STBK", "S803STBL", "S803STRD"] },
                { month: "Feb", date: "2.4-2.14", product: "OpenFit2", discount: 0.15, priceAsIs: 179.95, priceToBe: 149.95, saving: 30, rebate: 18, models: ["T920STBG", "T920STBK"] },
                { month: "Feb", date: "2.4-2.14", product: "OpenDots ONE", discount: 0.15, priceAsIs: 199.95, priceToBe: 169.95, saving: 30, rebate: 18, models: ["E310STBK", "E310STBG"] },
                { month: "Feb", date: "2.4-2.14", product: "OpenMove", discount: 0.3, priceAsIs: 79.95, priceToBe: 54.95, saving: 25, rebate: 15, models: ["S661STBL", "S661STGY", "S661STPK", "S661STWT"] },
                { month: "Mar", date: "3.4-3.17", product: "OpenRun Pro", discount: 0.2, priceAsIs: 159.95, priceToBe: 124.95, saving: 35, rebate: 21, models: ["S810STBK", "S810STBL", "S810STPK", "S811MNBG", "S811MNBK"] },
                { month: "Mar", date: "3.25-4.7", product: "OpenRun Pro2", discount: 0.2, priceAsIs: 179.95, priceToBe: 139.95, saving: 40, rebate: 24, models: ["S820STBK", "S820STOR", "S821MNBK", "S821MNOR"] },
                { month: "Mar", date: "3.25-4.7", product: "OpenFit Air", discount: 0.3, priceAsIs: 119.95, priceToBe: 79.95, saving: 40, rebate: 24, models: ["T511STBK", "T511STWT", "T511STPK"] },
                { month: "Mar", date: "3.25-4.7", product: "OpenSwim Pro", discount: 0.2, priceAsIs: 179.95, priceToBe: 139.95, saving: 40, rebate: 24, models: ["S710STRD", "S710STGY"] },
                { month: "Mar", date: "3.25-4.7", product: "OpenRun", discount: 0.3, priceAsIs: 129.95, priceToBe: 89.95, saving: 40, rebate: 24, models: ["S803MNBK", "S803MNBL", "S803STBK", "S803STBL", "S803STRD"] },
                { month: "Mar", date: "3.25-4.7", product: "OpenDots ONE", discount: 0.2, priceAsIs: 199.95, priceToBe: 159.95, saving: 40, rebate: 24, models: ["E310STBK", "E310STBG"] },
                { month: "Mar", date: "3.25-4.7", product: "OpenMove", discount: 0.3, priceAsIs: 79.95, priceToBe: 54.95, saving: 25, rebate: 15, models: ["S661STBL", "S661STGY", "S661STPK", "S661STWT"] },
                { month: "April", date: "4.29-5.10", product: "OpenRun Pro2", discount: 0.2, priceAsIs: 179.95, priceToBe: 139.95, saving: 40, rebate: 24, models: ["S820STBK", "S820STOR", "S821MNBK", "S821MNOR"] },
                { month: "April", date: "4.29-5.10", product: "OpenRun", discount: 0.3, priceAsIs: 129.95, priceToBe: 89.95, saving: 40, rebate: 24, models: ["S803MNBK", "S803MNBL", "S803STBK", "S803STBL", "S803STRD"] },
                { month: "April", date: "4.29-5.10", product: "OpenFit 2+", discount: 0.15, priceAsIs: 199.95, priceToBe: 169.95, saving: 30, rebate: 18, models: ["T921STBK", "T921STGY"] },
                { month: "April", date: "4.29-5.10", product: "OpenDots ONE", discount: 0.2, priceAsIs: 199.95, priceToBe: 159.95, saving: 40, rebate: 24, models: ["E310STBK", "E310STBG"] },
                { month: "May", date: "5.18-5.25", product: "OpenFit Air", discount: 0.3, priceAsIs: 119.95, priceToBe: 79.95, saving: 40, rebate: 24, models: ["T511STBK", "T511STWT", "T511STPK"] },
                { month: "May", date: "5.18-5.25", product: "OpenMove", discount: 0.3, priceAsIs: 79.95, priceToBe: 54.95, saving: 25, rebate: 15, models: ["S661STBL", "S661STGY", "S661STPK", "S661STWT"] }
            ]
        }
    };
    const PROMO_CALENDAR_UPDATES = {
        nfm: {
            source: "20260617 Shokz Q3 Promotion Calendar-NFM_Updated.xlsx",
            rows: [
                { month: "June", date: "6.23-6.26", product: "OpenRun Pro 2", discount: 0.3, priceAsIs: 179.95, priceToBe: 124.95, saving: 55, rebate: 30.69, models: ["S820-ST-BK", "S820-ST-OR", "S821-MN-BK", "S821-MN-OR"] },
                { month: "June", date: "6.23-6.26", product: "OpenFit Air", discount: 0.3, priceAsIs: 119.95, priceToBe: 79.95, saving: 40, rebate: 22.32, models: ["T511-ST-BK", "T511-ST-PK", "T511-ST-WT"] },
                { month: "June", date: "6.23-6.26", product: "OpenSwim Pro", discount: 0.2, priceAsIs: 229.95, priceToBe: 179.95, saving: 50, rebate: 27.9, models: ["S710-ST-GY", "S710-ST-RD"] },
                { month: "June", date: "6.23-6.26", product: "OpenFit 2+", discount: 0.3, priceAsIs: 199.95, priceToBe: 139.95, saving: 60, rebate: 33.48, models: ["T921-ST-BK", "T921-ST-GY"] },
                { month: "June", date: "6.23-6.26", product: "OpenComm 2025", discount: 0.2, priceAsIs: 159.95, priceToBe: 124.95, saving: 35, rebate: 19.53, models: ["C120-AN-BK"] },
                { month: "June", date: "6.23-6.26", product: "OpenRun", discount: 0.3, priceAsIs: 129.95, priceToBe: 89.95, saving: 40, rebate: 22.32, models: ["S803-MN-BK", "S803-MN-BL", "S803-ST-BK", "S803-ST-BL", "S803-ST-RD"] },
                { month: "June", date: "6.23-6.26", product: "OpenMove", discount: 0.3, priceAsIs: 79.95, priceToBe: 54.95, saving: 25, rebate: 13.95, models: ["S661-ST-BL", "S661-ST-PK"] },
                { month: "June", date: "6.23-6.26", product: "OpenComm UC 2025", discount: 0.2, priceAsIs: 199.95, priceToBe: 159.95, saving: 40, rebate: 22.32, models: ["C120UC"] },
                { month: "June", date: "6.23-6.26", product: "OpenDots ONE", discount: 0.3, priceAsIs: 199.95, priceToBe: 139.95, saving: 60, rebate: 33.48, models: ["E310-ST-BK", "E310-ST-GY", "E310-ST-PK"] },
                { month: "June", date: "6.27-7.10", product: "OpenFit 2", discount: 0.2, priceAsIs: 179.95, priceToBe: 139.95, saving: 40, rebate: 22.32, models: ["T920-ST-BG", "T920-ST-BK"] },
                { month: "July", date: "7.13-7.26", product: "OpenRun", discount: 0.25, priceAsIs: 129.95, priceToBe: 99.95, saving: 30, rebate: 16.74, models: ["S803-MN-BK", "S803-MN-BL", "S803-ST-BK", "S803-ST-BL", "S803-ST-RD"] }
            ]
        },
        rcw: {
            source: "20260618 Shokz Q3 Promotion Calendar-RCW_updated.xlsx",
            rows: [
                { month: "June", date: "6.23-6.26", product: "OpenRun Pro2", discount: 0.3, priceAsIs: 179.95, priceToBe: 124.95, saving: 55, rebate: 33, models: ["S820-ST-BK", "S820-ST-BL", "S820-ST-OR", "S821-MN-BK", "S821-MN-BL", "S821-MN-OR"] },
                { month: "June", date: "6.23-6.26", product: "OpenSwim Pro", discount: 0.2, priceAsIs: 229.95, priceToBe: 179.95, saving: 50, rebate: 30, models: ["S710-ST-GY", "S710-ST-WT", "S710-ST-RD"] },
                { month: "June", date: "6.23-6.26", product: "OpenFit 2+", discount: 0.3, priceAsIs: 199.95, priceToBe: 139.95, saving: 60, rebate: 36, models: ["T921-ST-BK", "T921-ST-GY"] },
                { month: "June", date: "6.23-6.26", product: "OpenRun", discount: 0.3, priceAsIs: 129.95, priceToBe: 89.95, saving: 40, rebate: 24, models: ["S803-MN-BK", "S803-ST-RD", "S803-ST-BK", "S803-ST-BL", "S803-ST-GY"] },
                { month: "June", date: "6.23-6.26", product: "OpenDots ONE", discount: 0.3, priceAsIs: 199.95, priceToBe: 139.95, saving: 60, rebate: 36, models: ["E310-ST-BK", "E310-ST-GY", "E310-ST-PK"] },
                { month: "June", date: "6.27-7.10", product: "OpenFit2", discount: 0.2, priceAsIs: 179.95, priceToBe: 139.95, saving: 40, rebate: 24, models: ["T920-ST-BG", "T920-ST-BK"] },
                { month: "July", date: "7.13-7.26", product: "OpenRun", discount: 0.25, priceAsIs: 129.95, priceToBe: 99.95, saving: 30, rebate: 18, models: ["S803-MN-BK", "S803-ST-RD", "S803-ST-BK", "S803-ST-BL", "S803-ST-GY"] }
            ]
        },
        abt: {
            source: "20260618 Shokz Q2 Promotion Calendar-Abt_updated.xlsx",
            rows: [
                { month: "June", date: "6.23-6.26", product: "OpenRun Pro2", discount: 0.3, priceAsIs: 179.95, priceToBe: 124.95, saving: 55, rebate: 33, models: ["S820-ST-BK", "S820-ST-OR", "S821-MN-BK", "S821-MN-OR"] },
                { month: "June", date: "6.23-6.26", product: "OpenFit Air", discount: 0.3, priceAsIs: 119.95, priceToBe: 79.95, saving: 40, rebate: 24, models: ["T511-ST-BK", "T511-ST-PK", "T511-ST-WT"] },
                { month: "June", date: "6.23-6.26", product: "OpenSwim Pro", discount: 0.2, priceAsIs: 229.95, priceToBe: 179.95, saving: 50, rebate: 30, models: ["S710-ST-GY", "S710-ST-RD"] },
                { month: "June", date: "6.23-6.26", product: "OpenFit 2+", discount: 0.3, priceAsIs: 199.95, priceToBe: 139.95, saving: 60, rebate: 36, models: ["T921-ST-BK", "T921-ST-GY"] },
                { month: "June", date: "6.23-6.26", product: "OpenComm 2025", discount: 0.2, priceAsIs: 159.95, priceToBe: 124.95, saving: 35, rebate: 21, models: ["C120-AN-BK"] },
                { month: "June", date: "6.23-6.26", product: "OpenRun", discount: 0.3, priceAsIs: 129.95, priceToBe: 89.95, saving: 40, rebate: 24, models: ["S803-MN-BK", "S803-ST-RD", "S803-ST-BK", "S803-ST-BL"] },
                { month: "June", date: "6.23-6.26", product: "OpenDots ONE", discount: 0.3, priceAsIs: 199.95, priceToBe: 139.95, saving: 60, rebate: 36, models: ["E310-ST-BK", "E310-ST-GY", "E310-ST-PK"] },
                { month: "June", date: "6.27-7.10", product: "OpenFit2", discount: 0.2, priceAsIs: 179.95, priceToBe: 139.95, saving: 40, rebate: 24, models: ["T920-ST-BG", "T920-ST-BK"] },
                { month: "July", date: "7.13-7.26", product: "OpenRun", discount: 0.25, priceAsIs: 129.95, priceToBe: 99.95, saving: 30, rebate: 18, models: ["S803-MN-BK", "S803-ST-RD", "S803-ST-BK", "S803-ST-BL"] }
            ]
        },
        bsm: {
            source: "20260618 Shokz Q2 Promotion Calendar-BSM_June_updated.xlsx",
            rows: [
                { month: "June", date: "6.23-6.26", product: "OpenRun Pro2", discount: 0.3, priceAsIs: 179.95, priceToBe: 124.95, saving: 55, rebate: 33, models: ["S820STBK", "S820STOR", "S821MNBK", "S821MNOR"] },
                { month: "June", date: "6.23-6.26", product: "OpenSwim Pro", discount: 0.2, priceAsIs: 229.95, priceToBe: 179.95, saving: 50, rebate: 30, models: ["S710STRD", "S710STGY"] },
                { month: "June", date: "6.23-6.26", product: "OpenFit 2+", discount: 0.3, priceAsIs: 199.95, priceToBe: 139.95, saving: 60, rebate: 36, models: ["T921STBK", "T921STGY"] },
                { month: "June", date: "6.23-6.26", product: "OpenComm 2025", discount: 0.2, priceAsIs: 159.95, priceToBe: 124.95, saving: 35, rebate: 21, models: ["C120ANBK"] },
                { month: "June", date: "6.23-6.26", product: "OpenRun", discount: 0.3, priceAsIs: 129.95, priceToBe: 89.95, saving: 40, rebate: 24, models: ["S803MNBK", "S803MNBL", "S803STBK", "S803STRD", "S803STBL"] },
                { month: "June", date: "6.23-6.26", product: "OpenDots ONE", discount: 0.3, priceAsIs: 199.95, priceToBe: 139.95, saving: 60, rebate: 36, models: ["E310STBK", "E310STGY", "E310STPK"] },
                { month: "June", date: "6.23-6.26", product: "OpenFit Air", discount: 0.3, priceAsIs: 119.95, priceToBe: 79.95, saving: 40, rebate: 24, models: ["T511-ST-BK", "T511-ST-PK"] },
                { month: "June", date: "6.27-7.10", product: "OpenFit2", discount: 0.2, priceAsIs: 179.95, priceToBe: 139.95, saving: 40, rebate: 24, models: ["T920STBG", "T920STBK"] },
                { month: "July", date: "7.13-7.26", product: "OpenRun", discount: 0.25, priceAsIs: 129.95, priceToBe: 99.95, saving: 30, rebate: 18, models: ["S803MNBK", "S803MNBL", "S803STBK", "S803STBL", "S803STRD"] }
            ]
        }
    };
    const PROMO_MONTH_ORDER = {
        Jan: 1,
        Feb: 2,
        Mar: 3,
        April: 4,
        May: 5,
        June: 6,
        July: 7,
        August: 8,
        Sep: 9,
        Sept: 9,
        Oct: 10,
        Nov: 11,
        Dec: 12
    };

    function mergePromoCalendars(baseCalendars, updateCalendars) {
        const merged = {};
        Object.keys(baseCalendars).forEach(channelKey => {
            const base = baseCalendars[channelKey] || { source: "", rows: [] };
            const update = updateCalendars[channelKey] || { source: "", rows: [] };
            const updateMonths = new Set((update.rows || []).map(row => row.month));
            const baseRows = (base.rows || []).filter(row => !updateMonths.has(row.month));
            const sources = [base.source, update.source].filter(Boolean);
            merged[channelKey] = {
                source: Array.from(new Set(sources)).join(" + "),
                rows: baseRows.concat(update.rows || [])
            };
        });
        Object.keys(updateCalendars).forEach(channelKey => {
            if (merged[channelKey]) {
                return;
            }
            const update = updateCalendars[channelKey] || { source: "", rows: [] };
            merged[channelKey] = {
                source: update.source || "",
                rows: update.rows || []
            };
        });
        return merged;
    }

    const CONFIG = {
        workbookId: WORKBOOK_ID,
        sheets: {
            sales: { gid: 1612202601, label: "销售", quantity: "Total Quantity Sold", amount: "Total Sales" },
            returns: { gid: 1612202602, label: "退货", quantity: "Return Quantity", amount: "Return Amount" }
        },
        focusYears: [2024, 2025, 2026],
        startYear: 2024,
        structureStartMonth: "2026-01",
        legacyMixStart: "2025-09",
        adjustmentLabel: "未归属调整",
        channels: [
            { key: "nfm", label: "NFM", accent: "#0f766e" },
            { key: "rcw", label: "RCW", accent: "#b45309" },
            { key: "abt", label: "Abt", accent: "#1d4ed8" },
            { key: "bsm", label: "BSM", accent: "#b42318" }
        ],
        channelProfiles: {
            nfm: {
                displayName: "NFM",
                businessTags: ["SO订单", "RMA退货", "EDI: TBD", "其他支持"],
                buyer: "anna.murphy@nfm.com / joe.feregrino@nfm.com (senior)",
                account: "jennifer.priebe@nfm.com (SO下单) / Detriee.Powe@bm1.brandsmart.com (invoice)",
                shipPrice2025: "DFI后为 0.6*0.98*0.95",
                shipPrice2026: "更正后 0.6*(1-0.05-0.02)",
                setup: "沿用当前流程，无额外新品 setup 备注",
                popVisualSrc: "assets/natm-120cm-pop-example.jpg",
                popVisualAlt: "NFM 120cm POP reference",
                popVisualNote: "NFM 当前 POP 以这类 120cm 一体式陈列为主",
                storeSummary: "4家主门店 / 3家在售",
                storeRegions: [
                    "NE: Omaha（暂未销售）",
                    "KS: Kansas City（在售）",
                    "IA: Clive / Des Moines（在售）",
                    "TX: The Colony / Dallas-Fort Worth（在售）"
                ],
                storeNote: "单店单月效率按 3 家在售门店计算；Omaha 主店暂未销售，另有 Omaha 的 Mrs. B's Clearance & Outlet 不计入在售门店。"
            },
            rcw: {
                displayName: "RCW",
                businessTags: ["其他支持"],
                buyer: "david.mcloney@rcwilley.com",
                account: "/",
                shipPrice2025: "0.6",
                shipPrice2026: "0.6",
                setup: "联系 rep 及 buyer",
                storeSummary: "10家零售门店",
                storeRegions: [
                    "UT: Draper / Layton / Orem / Salt Lake City",
                    "NV: Henderson / Reno / Summerlin",
                    "ID: Boise / Meridian",
                    "CA: Rocklin / Sacramento"
                ],
                storeNote: "按官方 Store Locations 统计，不含 warehouse",
                popStatusNote: "RCW 已下单 10 个 T010 单独 POP，预计 4 月底到店。",
                popVisualItems: [
                    { src: "assets/rcw-pop-store-1.png", alt: "RCW POP in store reference 1" },
                    { src: "assets/rcw-pop-store-2.png", alt: "RCW POP in store reference 2" }
                ],
                popVisualNote: "RCW 当前 POP 以该类桌面陈列形式为主"
            },
            abt: {
                displayName: "Abt",
                businessTags: ["SO订单", "RMA退货", "其他支持"],
                buyer: "brozycki@abt.com",
                account: "soraya.matus@abt.com (RMA退货)",
                shipPrice2025: "0.6",
                shipPrice2026: "0.6",
                setup: "给 buyer 发送 Roadmap 即可",
                storeSummary: "1家单店 Showroom",
                storeRegions: [
                    "IL: Glenview (Chicago 北郊)"
                ]
            },
            bsm: {
                displayName: "BSM",
                businessTags: ["SO订单", "RMA退货", "其他支持"],
                buyer: "gerard.sarvis@bm1.brandsmart.com",
                account: "Susan.Bailey@bm1.brandsmart.com (RMA退货)",
                shipPrice2025: "0.6",
                shipPrice2026: "0.6",
                setup: "给 buyer 发送 Roadmap 即可",
                popVisualSrc: "assets/natm-120cm-pop-example.jpg",
                popVisualAlt: "BSM 120cm POP reference",
                popVisualNote: "BSM 当前 POP 以这类 120cm 一体式陈列为主",
                storeSummary: "11个到店点位",
                storeRegions: [
                    "FL: Miami / Dadeland / South Dade / Sawgrass Mills / West Palm Beach / Deerfield Beach / Dania Pointe / Outlet Center",
                    "GA: North Atlanta / South Atlanta / Kennesaw"
                ],
                storeNote: "含 Lauderhill 的 Outlet Center"
            }
        },
        businessPlaceholders: {
            topActions: [
                {
                    kicker: "节奏管理",
                    title: "固定动作",
                    description: "把 NATM 渠道需要固定推进的动作放在最上面，方便每次打开页面先检查节奏。",
                    badge: "Routine",
                    rows: [
                        {
                            title: "旧品 EOL 通知",
                            note: "检查旧品退市节奏、渠道在售尾货和 buyer 是否需要补充说明，避免旧品继续占 POP 或促销资源。",
                            meta: "节奏：每半个月一次 | 输出：EOL 清单 / buyer 通知"
                        },
                        {
                            title: "新品前 1 个月 SETUP",
                            note: "新品上市前倒推准备 setup、料号、页面信息、送样与 POP 切换，尽量把渠道准备动作前置。",
                            meta: "节奏：上市前 1 个月 | 输出：setup 追踪"
                        },
                        {
                            title: "更新促销日历",
                            note: "促销前至少半个月同步新 promo calendar，并对照下方月度总览观察促销前后销量与销售额变化。",
                            meta: "节奏：至少提前半个月 | 输出：promo calendar"
                        }
                    ]
                },
                {
                    kicker: "项目管理",
                    title: "待办事项",
                    description: "把当前最需要推进、但还没闭环的动作直接挂在首页，减少遗漏。",
                    badge: "To-Do",
                    rows: [
                        {
                            title: "NFM 七八月 POP 快闪店方案落地",
                            note: "继续跟 Kristen 对齐方案，由 Raymond 辅助推进，尽量把新品切换与快闪店机会一起打包。",
                            meta: "渠道：NFM | 状态：进行中 | 优先级：高"
                        },
                        {
                            title: "RCW 与 buyer 沟通季度下单改月度下单",
                            note: "减少季度性下单对库存和节奏的影响，争取建立更稳定的月度补货节奏。",
                            meta: "渠道：RCW | 状态：待会议 | 优先级：高"
                        },
                        {
                            title: "RCW 单独补签 Blair 年度合作合同",
                            note: "当前独立店与 Rep 的年度合作合同未包含 RCW，需要单独补签，避免后续执行脱节。",
                            meta: "渠道：RCW | 状态：待处理 | 优先级：高"
                        },
                        {
                            title: "RCW 争取把 4 台分散 POP 整合为 1 台 90cm POP",
                            note: "结合当前 standard POP 与 T010 单独 POP 的进展，继续争取更完整的一体化展示。",
                            meta: "渠道：RCW | 状态：推进中 | 优先级：中高"
                        },
                        {
                            title: "BSM 建立月末未下单提醒机制",
                            note: "每个月末检查 buyer 是否下单，若未下单则邮件提醒，持续提高下单密度。",
                            meta: "渠道：BSM | 状态：执行中 | 优先级：中高"
                        },
                        {
                            title: "Abt 补提 NT 需求并准备上量",
                            note: "Abt 的 NT 有上量机会，但之前没有提前提需，当前没有可分配给 Abt 的量；需要补齐提需并同步可供货节奏。",
                            meta: "渠道：Abt | 状态：待提需 | 优先级：高"
                        },
                        {
                            title: "跟进 OpenRun Air 2 小型 CE 店提需后的送样动作",
                            note: "OpenFit Air 2 和 OpenRun Air 2 均已完成提需；OpenRun Air 2 已归类在小型 CE 店，下一步跟进样品到手、buyer 对接和送样节奏。",
                            meta: "渠道：All | 状态：已提需 | 优先级：中"
                        }
                    ]
                }
            ]
        },
        growthGoalText: "目标同比增长 30%~40% 及以上，底线 30%，标准 40%，挑战 50%+。",
        channelTargets: {
            nfm: { qty: 4000, sales: 400000 },
            rcw: { qty: 3500, sales: 175000 },
            abt: { qty: 1800, sales: 185000 },
            bsm: { qty: 3800, sales: 400000 }
        },
        storeCounts: {
            nfm: 3,
            rcw: 10,
            abt: 1,
            bsm: 11
        },
        channelResearch: {
            nfm: {
                profileTitle: "区域目的地大店，家庭整单购物心智强",
                profileBody: "NFM 官方资料显示其以家具、家电、电子一站式大卖场运营；当前四家主门店中有三家在售，Omaha 主店暂未销售。在售门店拥有超大 showroom 与完整 electronics assortment；结合 PPT 里“大店流量高、停留时间长、耳机专区成熟”的结论，更适合做体验驱动成交。按近两年的月度表现看，NFM 的补货/下单节奏也是四个渠道里最健康的一条线，多数月份都有连续动作，更像按节奏滚动补货，而不是一次性猛补。",
                persona: "以家庭决策型客群为主，包含搬家、装修、整屋升级以及会在同一次进店中顺带比较音频产品的中高客单消费者。",
                opportunityTitle: "把试听体验和家庭升级场景绑定，放大高客单转化",
                opportunityBody: "继续用 POP + 主销英雄 SKU 稳住露出，同时把 OpenDots 2、T921 这类新品放在“家居升级 / TV / 健身 / 户外”联动场景里做转化，争取从单纯陈列升级到体验成交。七八月还有一个 POP 快闪店机会，目前由 Kristen 策划、Raymond 辅助推进。",
                nextStepTitle: "优先推进 POP 快闪店和新品切换",
                nextStepBody: "继续跟进七八月 POP 快闪店机会，同时把 OpenDots 2、T921 与后续 NCE 的 POP / 上样 / 促销节奏提早对齐。NFM 当前的优势就在于节奏相对稳定，后续要做的是把这个规律性延续到新品切换窗口，而不是打乱补货节奏。"
            },
            rcw: {
                profileTitle: "西部区域家居电器零售商，偏家庭计划型购买",
                profileBody: "RC Willey 官网定位是服务西部市场的 home furnishings、appliances 与 electronics 零售商；结合 PPT 中“门店空间大、顾客停留久、独立店销售表现不错”的信息，这类店更像 destination store，而不是纯快进快出的电子卖场。按月表现看，RCW 更偏阶段性集中下单，常在促销或库存节点一次性补较多，然后进入安静期，等待下一轮再集中补货。",
                persona: "更偏郊区家庭、换新型用户和成套购买用户，重视 financing、门店服务和可视化陈列，愿意在店内做横向比较后再下单。",
                opportunityTitle: "围绕西部家庭客群做稳定扩店和结构升级",
                opportunityBody: "RCW 的增长空间在于把现有成功门店打法复制到更多门店与更多核心 SKU 上，用更清晰的 POP、培训和价格带分层，把 Shokz 从补充型音频 SKU 变成被主动推荐的功能型耳机。",
                nextStepTitle: "推动下单节奏与 POP 形态升级",
                nextStepBody: "和 buyer 讨论把季度性下单改成月度下单，补签 Blair 合同，并争取把 4 台分散 POP 整合成 1 台 90cm POP。RCW 现在的问题不是完全没有量，而是下单节奏太波段化，需要把“猛补一次”逐步改成“更稳定的月度补货”。"
            },
            abt: {
                profileTitle: "单店高服务模型，专业咨询和高 ASP 更关键",
                profileBody: "Abt 官方公开信息强调其 Glenview 单店、90+ 年历史、公开 tour、培训体系与 award-winning customer service；它不是广撒网渠道，更像高服务密度的精品大店。从近两年的月度节奏看，Abt 更像“前段有动作、年中短暂停、下半年恢复”的渠道，接近 1-4 月先启动、5-6 月偏弱、7-12 月再恢复下单的模式。",
                persona: "以研究型、信任导购型、愿意为服务和专业建议买单的 Chicagoland 用户为主，对产品故事、功能差异和售后体验更敏感。",
                opportunityTitle: "走精品化和顾问式成交，优先做高质量产出",
                opportunityBody: "Abt 更适合做少而精的结构优化，集中火力推高 ASP 主力款和具备明确卖点的新型号，通过导购教育、场景话术和本地化活动，拉高单点产出而不是盲目铺量。",
                nextStepTitle: "承接 exclusive 促销结果推进全旗舰入店",
                nextStepBody: "复盘 2-3 月 exclusive store only 促销效果，继续争取全旗舰、全色在店内完整呈现，并提前准备后续新品 setup。Abt 的 NT 有上量机会，但之前没有提前提需，当前没有可分配给 Abt 的量，需要尽快补齐提需并同步可供货节奏。"
            },
            bsm: {
                profileTitle: "东南部价格驱动大卖场，促销和现货感知更强",
                profileBody: "BrandsMart USA 官网强调 huge selection、Audio & Headphones、110% Price Match、会员与 financing；结合 PPT 中“人流量高、竞品多、靠近 Costco / Sam / Best Buy”的判断，这一渠道更偏高流量、强促销、强对比购物环境。从月度表现看，BSM 的节奏规律性最弱，更像缺货后集中猛补的库存驱动型渠道，波动明显，随机性比其他渠道更强。",
                persona: "价格敏感型、促销响应型和家庭换新型用户占比较高，重视即时可得、价格优势和清晰的卖点提示，容易在大促节点集中释放销量。",
                opportunityTitle: "用促销节点和主力价位带放大爆发力",
                opportunityBody: "BSM 需要把 POP 更新、主推 SKU、价格带和大促节奏绑在一起，重点做高流量月份的主力款曝光与补货，争取把自然陈列流量转成更高的销量和销售额贡献。",
                nextStepTitle: "用月末提醒机制提升下单密度",
                nextStepBody: "既然已和 buyer 对齐提高下单密度，后续每个月末都检查是否下单，必要时邮件提醒，并同步跟进 E320 / T921 / NCE 切换。BSM 当前最需要解决的不是单次猛补，而是把随机补货慢慢拉回到更可管理的月度节奏。"
            }
        },
        promoCalendars: mergePromoCalendars(PROMO_CALENDARS, PROMO_CALENDAR_UPDATES),
        colors: {
            qty: "#0f766e",
            sales: "#1d4ed8",
            yoy: "#b45309",
            negative: "#b42318",
            muted: "#667085",
            ink: "#172033"
        }
    };

    const state = {
        dashboards: {},
        sources: {},
        returns: {},
        returnsFailed: false,
        returnYear: "2026",
        returnMetric: "qty",
        returnLevel: "sku",
        latest: {},
        failed: [],
        cutoff: "",
        activeChannelKey: "all",
        summaryMode: "target",
        selectedMetric: "qty",
        compareMetric: "sales",
        selectedPromoMonth: "all",
        selectedSkuByChannel: {},
        selectedSkuTrendByChannel: {},
        skuTrendView: "share",
        expandedMixBases: {},
        includePriorMix: false,
        actionBoard: null,
        requestPlan: null,
        popPlan: null,
        charts: {}
    };

    const ACTION_BOARD_STORAGE_KEY = "natm-action-board-v1";
    const REQUEST_PLAN_STORAGE_KEY = "natm-sample-request-table-v1";
    const POP_PLAN_STORAGE_KEY = "natm-pop-plan-table-v1";
    const SKU_MULTI_TREND_DEFAULT_LIMIT = 6;
    const SKU_ANNUAL_CHANNEL_ORDER = ["nfm", "abt", "bsm", "rcw"];
    const SKU_SHARE_PALETTE = [
        "#0f766e", "#2563eb", "#b45309", "#b42318", "#7c3aed",
        "#0e7490", "#15803d", "#c2410c", "#be185d", "#4338ca",
        "#475569", "#8b5c24", "#0f5964", "#5b7040", "#a34367",
        "#6271a0", "#735046", "#596a7b", "#827035", "#876289",
        "#22756f", "#547694", "#9b643d", "#6d6a91"
    ];
    const ACTION_TODO_MODULE_ID = "top-action-1";
    const ACTION_PRIORITY_LEVELS = [
        {
            key: "high",
            label: "高优先级",
            shortLabel: "高",
            rank: 3,
            summary: "必须优先推进",
            empty: "暂无高优先级待办，当前最关键事项已清空。"
        },
        {
            key: "medium",
            label: "中优先级",
            shortLabel: "中",
            rank: 2,
            summary: "保持节奏跟进",
            empty: "暂无中优先级待办。"
        },
        {
            key: "low",
            label: "低优先级",
            shortLabel: "低",
            rank: 1,
            summary: "低压排队处理",
            empty: "暂无低优先级待办。"
        }
    ];

    const els = {
        sidebarChannelSwitch: document.getElementById("sidebarChannelSwitch"),
        businessOverviewGrid: document.getElementById("businessOverviewGrid"),
        fullProductMixPanel: document.getElementById("fullProductMixPanel"),
        popPlanPanel: document.getElementById("popPlanPanel"),
        launchPlanPanel: document.getElementById("launchPlanPanel"),
        businessSupportGrid: document.getElementById("businessSupportGrid"),
        topActionGrid: document.getElementById("topActionGrid"),
        actionEditor: document.getElementById("actionEditor"),
        actionEditorForm: document.getElementById("actionEditorForm"),
        actionEditorHeading: document.getElementById("actionEditorHeading"),
        actionEditorSubtitle: document.getElementById("actionEditorSubtitle"),
        actionEditorTodoFields: document.getElementById("actionEditorTodoFields"),
        actionEditorMetaLabel: document.getElementById("actionEditorMetaLabel"),
        actionEditorTitleInput: document.getElementById("actionEditorTitleInput"),
        actionEditorNoteInput: document.getElementById("actionEditorNoteInput"),
        actionEditorChannelInput: document.getElementById("actionEditorChannelInput"),
        actionEditorStatusInput: document.getElementById("actionEditorStatusInput"),
        actionEditorPriorityInput: document.getElementById("actionEditorPriorityInput"),
        actionEditorMetaInput: document.getElementById("actionEditorMetaInput"),
        requestPlanEditor: document.getElementById("requestPlanEditor"),
        requestPlanEditorForm: document.getElementById("requestPlanEditorForm"),
        requestPlanEditorHeading: document.getElementById("requestPlanEditorHeading"),
        requestProductInput: document.getElementById("requestProductInput"),
        requestLaunchTimeInput: document.getElementById("requestLaunchTimeInput"),
        requestBulkRequestInput: document.getElementById("requestBulkRequestInput"),
        requestBulkQtyInput: document.getElementById("requestBulkQtyInput"),
        requestBulkArrivalInput: document.getElementById("requestBulkArrivalInput"),
        requestSampleQtyInput: document.getElementById("requestSampleQtyInput"),
        requestArrivalInput: document.getElementById("requestArrivalInput"),
        requestSampleDeliveryInput: document.getElementById("requestSampleDeliveryInput"),
        popPlanEditor: document.getElementById("popPlanEditor"),
        popPlanEditorForm: document.getElementById("popPlanEditorForm"),
        popPlanEditorHeading: document.getElementById("popPlanEditorHeading"),
        popPlanTypeInput: document.getElementById("popPlanTypeInput"),
        popPlanOldSkuInput: document.getElementById("popPlanOldSkuInput"),
        popPlanNewSkuInput: document.getElementById("popPlanNewSkuInput"),
        popPlanRequestTimeInput: document.getElementById("popPlanRequestTimeInput"),
        popPlanNeedUpdateTimeInput: document.getElementById("popPlanNeedUpdateTimeInput"),
        popPlanUpdatedTimeInput: document.getElementById("popPlanUpdatedTimeInput"),
        popPlanChannelInput: document.getElementById("popPlanChannelInput"),
        popPlanFormatInput: document.getElementById("popPlanFormatInput"),
        popPlanProductsInput: document.getElementById("popPlanProductsInput"),
        channelStrategyGrid: document.getElementById("channelStrategyGrid"),
        kpiGrid: document.getElementById("kpiGrid"),
        insightPanel: document.getElementById("insightPanel"),
        executionGrid: document.getElementById("executionGrid"),
        promoCalendarPanel: document.getElementById("promoCalendarPanel"),
        monthlySummaryBody: document.querySelector("#monthlySummaryTable tbody"),
        skuMatrixTable: document.getElementById("skuMatrixTable"),
        skuMultiTrendPanel: document.getElementById("skuMultiTrendPanel"),
        skuMultiTrendControls: document.getElementById("skuMultiTrendControls"),
        skuMultiTrendChart: document.getElementById("skuMultiTrendChart"),
        skuMultiTrendTitle: document.getElementById("skuMultiTrendTitle"),
        skuMultiTrendDescription: document.getElementById("skuMultiTrendDescription"),
        skuMultiTrendNote: document.getElementById("skuMultiTrendNote"),
        skuAnnualShareChart: document.getElementById("skuAnnualShareChart"),
        skuAnnualShareDescription: document.getElementById("skuAnnualShareDescription"),
        skuAnnualShareNote: document.getElementById("skuAnnualShareNote"),
        skuAnnualTotalBadge: document.getElementById("skuAnnualTotalBadge"),
        skuAnnualShareBody: document.querySelector("#skuAnnualShareTable tbody"),
        skuSelect: document.getElementById("skuSelect"),
        skuMetricSelect: document.getElementById("skuMetricSelect"),
        skuDetailBody: document.querySelector("#skuDetailTable tbody"),
        refreshBtn: document.getElementById("refreshBtn"),
        statusBadge: document.getElementById("statusBadge"),
        lastUpdated: document.getElementById("lastUpdated"),
    };

    const totalChannel = { key: "all", label: "NATM", accent: "#087e73" };
    const byId = id => document.getElementById(id);

    function csvUrlForSheet(sheetId, cacheKey) {
        // The visualization endpoint filters hidden rows and may infer extra header rows.
        const range = "A:J";
        return "https://docs.google.com/spreadsheets/d/" + CONFIG.workbookId +
            "/export?format=csv&gid=" + sheetId + "&range=" + range + "&_=" + cacheKey;
    }

    function periodText(month) {
        return month === 1 ? "2026 年 1 月" : "2026 年 1 至 " + month + " 月";
    }

    function percentage(ratio) {
        return Number.isFinite(ratio) ? (ratio * 100).toFixed(1) + "%" : "—";
    }

    function metricValue(metric, value, digits) {
        if (!Number.isFinite(value)) return "—";
        return metric === "sales" ? formatCurrency(value, digits) : formatNumber(value, digits);
    }

    function getTarget(key) {
        if (key !== "all") return CONFIG.channelTargets[key];
        return CONFIG.channels.reduce((sum, channel) => {
            const target = CONFIG.channelTargets[channel.key];
            return { qty: sum.qty + target.qty, sales: sum.sales + target.sales };
        }, { qty: 0, sales: 0 });
    }

    function getChannelConfig(key) {
        return CONFIG.channels.find(channel => channel.key === key) || totalChannel;
    }

    function visibleChannels() {
        return CONFIG.channels.filter(channel => state.activeChannelKey === "all" || channel.key === state.activeChannelKey);
    }

    function currentProfile(key) {
        const profile = CONFIG.channelProfiles[key];
        const combos = ensurePopPlan().currentCombos.filter(row => popMatchesChannel(row.channel, key));
        const products = combos.flatMap(row => row.products.split(/[,，、;；\s/]+/)).filter(Boolean)
            .map(sku => isBaseProductSku(sku) ? sku.toUpperCase() : sku);
        return {
            ...profile,
            popSkus: Array.from(new Set(products)),
            popFormatLabel: combos.map(row => row.popFormat).filter(Boolean).join(" / ") || "暂无 POP 记录"
        };
    }

    function parseLedger(csv, sheet) {
        const parsed = Papa.parse(csv, {
            header: true, delimiter: ",", skipEmptyLines: "greedy",
            transformHeader: header => header.trim()
        });
        const fields = parsed.meta.fields || [];
        const valid = ["Channel", "Year", "Month", sheet.quantity, sheet.amount].every(field => fields.includes(field))
            && (fields.includes("SKU") || fields.includes("Specific SKU"));
        if (!valid || parsed.errors.length) throw new Error(sheet.label + "表格式异常");
        const groups = Object.create(null);
        for (const row of parsed.data) {
            const record = normalizeRecord(row, sheet);
            if (!record) continue;
            const key = String(row.Channel || "").trim().toLowerCase();
            if (!CONFIG.channels.some(channel => channel.key === key)) {
                throw new Error(sheet.label + "表有未识别的渠道");
            }
            (groups[key] ||= []).push(record);
        }
        return groups;
    }

    async function fetchLedger(sheet, cacheKey) {
        const response = await fetch(csvUrlForSheet(sheet.gid, cacheKey), {
            cache: "no-store", credentials: "omit", signal: AbortSignal.timeout(30000)
        });
        if (!response.ok) throw new Error(sheet.label + " HTTP " + response.status);
        return parseLedger(await response.text(), sheet);
    }

    function returnSummary(records, dashboard, year = 2026) {
        const months = new Set();
        const rows = [];
        let quantity = 0;
        let amount = null;
        let requested = 0;
        let unpriced = 0;
        for (const row of records || []) {
            if (row.year !== year || row.monthKey > dashboard.latestMonthKey) continue;
            if (!isBaseProductSku(row.sku)) continue;
            rows.push(row);
            if (row.hasAmount) amount = (amount ?? 0) + row.sales;
            if (!row.hasQty) continue;
            months.add(row.monthKey);
            quantity += row.qty;
            if (row.requested) requested += Math.abs(row.qty);
            if (!row.hasAmount) unpriced += Math.abs(row.qty);
        }
        // A missing month is not a reported zero. Match sales to the exact channel-months reported.
        const keys = [...months].sort();
        const salesQty = sumMetrics(dashboard.monthlyTotals, keys).qty;
        return {
            rows, requested, unpriced, amount: amount == null ? null : Math.abs(amount),
            months: keys.map(key => Number(key.slice(-2))),
            quantity: Math.abs(quantity), salesQty,
            rate: salesQty > 0 ? Math.abs(quantity) / salesQty : null,
            missingSales: keys.filter(key => !dashboard.reported.has(key)).map(key => Number(key.slice(-2)))
        };
    }

    function combinedReturns(channels) {
        const covered = channels.filter(c => c.returns.months.length);
        const sum = field => covered.reduce((n, c) => n + c.returns[field], 0);
        const quantity = sum("quantity");
        const salesQty = sum("salesQty");
        const amounts = channels.map(c => c.returns.amount).filter(Number.isFinite);
        return {
            amount: amounts.length ? amounts.reduce((a, b) => a + b, 0) : null,
            covered: covered.map(c => c.channel.label), quantity, salesQty,
            requested: sum("requested"), unpriced: sum("unpriced"),
            rate: salesQty > 0 ? quantity / salesQty : null
        };
    }

    // Count physical headphones regardless of price. Keep ledger revenue adjustments separate.
    function isHeadphone(record) {
        return /^[STEC]\d{3}$/i.test(record.sku) &&
            !/(?:^|[-_\s])POP(?:KIT|GRA)?(?:[-_\s]|$)/i.test(record.specificSku);
    }

    function buildPeriodDashboards(sources, cutoff, returns = {}) {
        const dashboards = {};
        const allRecords = [];
        for (const channel of CONFIG.channels) {
            if (!sources[channel.key]) continue;
            const records = sources[channel.key].filter(record => record.monthKey <= cutoff);
            dashboards[channel.key] = buildDashboard(records, channel, cutoff);
            dashboards[channel.key].returns = returnSummary(returns[channel.key], dashboards[channel.key]);
            allRecords.push(...records);
        }
        if (Object.keys(dashboards).length === CONFIG.channels.length) {
            dashboards.all = buildDashboard(allRecords, totalChannel, cutoff);
            dashboards.all.returns = combinedReturns(CONFIG.channels.map(c => dashboards[c.key]));
        }
        return dashboards;
    }

    function applyCutoff() {
        const latest = Object.values(state.latest).sort().at(-1);
        const cutoff = state.cutoff || latest;
        state.dashboards = cutoff ? buildPeriodDashboards(state.sources, cutoff, state.returns) : {};
        const months = latest ? Number(latest.slice(-2)) : 0;
        byId("cutoff").innerHTML = '<option value="">最新 · ' + (latest || "暂无数据") + '</option>' +
            Array.from({ length: months }, (_, index) => {
                const key = toMonthKey(2026, index + 1);
                return '<option value="' + key + '">' + key + '</option>';
            }).join("");
        byId("cutoff").value = state.cutoff;
        byId("cutoff").disabled = !latest;
        const lagging = CONFIG.channels.filter(c => state.latest[c.key] && state.latest[c.key] < cutoff);
        const notes = [];
        if (state.failed.length) {
            notes.push(state.failed.join("、") + " 同步失败。" + (state.retained
                ? "继续显示上次成功读取的数据。" : "可选择已同步渠道查看，四渠道合计暂缺。"));
        }
        if (state.returnsFailed) notes.push("退货表读取失败，退货率暂不可用。");
        if (lagging.length) notes.push("已录入至 " + lagging.map(c => c.label + " " + state.latest[c.key]).join("、") + "，累计含已录入记录。");
        if (cutoff && cutoff >= "2026-08" && latest === "2026-08") notes.push("8 月数据可能未录全，可将累计截止月切换至 7 月。");
        const notice = byId("dataNotice");
        notice.hidden = !notes.length;
        notice.textContent = notes.join(" ");
        byId("sourceStatus").innerHTML = CONFIG.channels.map(c => {
            const rows = state.sources[c.key];
            return '<div>' + c.label + ' · ' + (rows
                ? '最新 ' + state.latest[c.key] + ' · ' + formatNumber(rows.length) + ' 条记录 · ' + CONFIG.storeCounts[c.key] + ' 家在售门店'
                : '暂缺') + '</div>';
        }).join("");
        renderPage();
    }

    function pendingApprovalNotes(month) {
        return visibleChannels().flatMap(({ key, label }) => {
            const rows = (state.sources[key] || []).filter(row => row.pendingApproval &&
                row.year === 2026 && row.month <= month && isHeadphone(row));
            if (!rows.length) return [];
            const qty = rows.reduce((sum, row) => sum + row.qty, 0);
            const sales = rows.reduce((sum, row) => sum + row.sales, 0);
            return [label + " 待审批 " + formatNumber(qty) + " 件 / " + formatCurrency(sales) + "，已计入合计。"];
        });
    }

    function renderScopeNote(dashboard) {
        const note = byId("scopeNote");
        const messages = pendingApprovalNotes(dashboard.latestMonthNumber);
        messages.push("销量仅计耳机，含零价样机和待补价耳机，不含 POP、物料和非耳机调整。销售额保留账面调整。");
        note.hidden = false;
        note.textContent = messages.join(" ");
    }

    async function loadData() {
        if (state.loading) return;
        state.loading = true;
        setStatus("同步中", "loading");
        els.refreshBtn.disabled = true;
        renderPage();
        try {
            const cacheKey = Date.now();
            const [sales, returns] = await Promise.allSettled([
                fetchLedger(CONFIG.sheets.sales, cacheKey), fetchLedger(CONFIG.sheets.returns, cacheKey)
            ]);
            const sources = {};
            state.failed = [];
            if (sales.status === "rejected") console.warn(sales.reason);
            if (returns.status === "rejected") console.warn(returns.reason);
            for (const { key, label } of CONFIG.channels) {
                const rows = sales.value?.[key];
                if (rows?.some(row => row.year === 2026)) sources[key] = rows;
                else state.failed.push(label);
            }
            // A failed refresh must not mix data from two different snapshots.
            state.retained = state.failed.length > 0 && Boolean(state.dashboards.all);
            if (!state.retained) {
                state.sources = sources;
                state.returns = returns.value || {};
                state.returnsFailed = returns.status === "rejected";
                state.latest = {};
                for (const [key, records] of Object.entries(sources)) {
                    state.latest[key] = records.reduce((last, row) => row.monthKey > last ? row.monthKey : last, "");
                }
                if (state.cutoff > (Object.values(state.latest).sort().at(-1) || "")) state.cutoff = "";
                els.lastUpdated.textContent = Object.keys(sources).length
                    ? "销售数据读取于 " + new Date().toLocaleString("zh-CN") + " · USD" : "销售数据暂缺";
            }
            const failed = state.failed.length || state.returnsFailed;
            setStatus(failed ? "同步异常" : "已同步", failed ? "error" : "success");
        } finally {
            state.loading = false;
            els.refreshBtn.disabled = false;
            applyCutoff();
        }
    }

    function parseNumber(value) {
        if (value === null || value === undefined) {
            return 0;
        }
        let cleaned = String(value).trim();
        if (!cleaned) {
            return 0;
        }
        let negative = false;
        if (/^\(.*\)$/.test(cleaned)) {
            negative = true;
            cleaned = cleaned.slice(1, -1);
        }
        cleaned = cleaned.replace(/[\s,\$]/g, "").replace(/[^0-9.\-]/g, "");
        if (!cleaned || cleaned === "-" || cleaned === "." || cleaned === "-.") {
            return 0;
        }
        const parsed = Number(cleaned);
        if (!Number.isFinite(parsed)) {
            return 0;
        }
        return negative && parsed > 0 ? -parsed : parsed;
    }

    function parseNumberFromFields(row, fieldNames) {
        for (let index = 0; index < fieldNames.length; index += 1) {
            const value = row[fieldNames[index]];
            if (value !== null && value !== undefined && String(value).trim()) {
                return parseNumber(value);
            }
        }
        return 0;
    }

    function formatNumber(value, digits) {
        const fractionDigits = digits === undefined ? 0 : Math.min(Number(digits) || 0, 1);
        return new Intl.NumberFormat("en-US", {
            maximumFractionDigits: fractionDigits,
            minimumFractionDigits: fractionDigits
        }).format(value);
    }

    function formatCurrency(value, digits) {
        const fractionDigits = digits === undefined ? 0 : Math.min(Number(digits) || 0, 1);
        return new Intl.NumberFormat("en-US", {
            style: "currency",
            currency: "USD",
            maximumFractionDigits: fractionDigits,
            minimumFractionDigits: fractionDigits
        }).format(value);
    }

    function formatCompactCurrency(value) {
        const numeric = Number(value) || 0;
        const sign = numeric < 0 ? "-" : "";
        const absolute = Math.abs(numeric);
        if (absolute >= 1000000) {
            return sign + "$" + formatNumber(absolute / 1000000, 1) + "M";
        }
        if (absolute >= 1000) {
            return sign + "$" + formatNumber(absolute / 1000, 1) + "k";
        }
        return sign + "$" + formatNumber(absolute);
    }

    function formatPercent(value, absolute) {
        if (value === null || value === undefined || !Number.isFinite(value)) {
            return "—";
        }
        const pct = (absolute ? Math.abs(value) : value) * 100;
        const prefix = absolute ? "" : (pct > 0 ? "+" : "");
        return prefix + pct.toFixed(1) + "%";
    }

    const PROMO_SOURCE = "https://docs.google.com/spreadsheets/d/1FEICDD73pkOQ3JVSHO3uDx8GXc-oJS6xjHdLmbzt1fg";
    const calendar = { rows: [], year: "", month: "all", loading: false, updated: "", warning: "" };

    function promoDate(value, year) {
        const text = String(value ?? "").trim().replace(/月/g, ".").replace(/日$/, "");
        const match = text.match(/^(?:(\d{4})[-./])?(\d{1,2})[-./](\d{1,2})(?:\/(\d{4}))?$/);
        if (!match) return null;
        const y = Number(match[1] || match[4] || year);
        const m = Number(match[2]);
        const d = Number(match[3]);
        if (!Number.isInteger(y) || y < 1900 || y > 9999 || m < 1 || m > 12 ||
            d < 1 || d > new Date(Date.UTC(y, m, 0)).getUTCDate()) return null;
        return toMonthKey(y, m) + "-" + String(d).padStart(2, "0");
    }

    function promoNumber(value, percent = false) {
        const text = String(value ?? "").trim().replace(/[$,\s]/g, "");
        const numeric = percent ? text.replace(/%$/, "") : text;
        if (!/^(?:\d+\.?\d*|\.\d+)$/.test(numeric)) return null;
        const amount = Number(numeric);
        if (!Number.isFinite(amount)) return null;
        return percent && (text.endsWith("%") || amount > 1) ? amount / 100 : amount;
    }

    function readCalendarRows(data) {
        const rows = [];
        const skipped = [];
        let year = "";
        let previous = null;
        data.forEach((record, index) => {
            const cell = key => String(record[key] ?? "").trim();
            if (cell("年份")) year = cell("年份");
            const product = cell("产品");
            const sku = cell("SKU");
            if (!product && !sku && !cell("开始时间") && !cell("结束时间") && !cell("活动")) {
                previous = null;
                return;
            }
            const start = promoDate(cell("开始时间"), year);
            let end = promoDate(cell("结束时间"), year);
            if (start && end && start.slice(5, 7) === "12" && end.slice(5, 7) === "01" && end < start) {
                end = promoDate(cell("结束时间"), Number(year) + 1);
            }
            if (!start || !end || end < start || (!product && !sku)) {
                skipped.push(index + 2);
                previous = null;
                return;
            }
            const samePeriod = previous && previous.start === start && previous.end === end;
            const activity = cell("活动") || (samePeriod ? previous.activity : "");
            const row = {
                start, end, product, sku, activity,
                price: promoNumber(cell("折前价")),
                offer: promoNumber(cell("取整折后价")),
                discount: promoNumber(cell("折扣力度"), true)
            };
            rows.push(row);
            previous = row;
        });
        rows.sort((a, b) => a.start.localeCompare(b.start) || a.end.localeCompare(b.end));
        return { rows, skipped };
    }

    function parsePromoCsv(csv) {
        const result = Papa.parse(csv, {
            header: true, delimiter: ",", skipEmptyLines: "greedy",
            transformHeader: name => name.trim()
        });
        const required = ["年份", "活动", "开始时间", "结束时间", "产品", "SKU", "折前价", "取整折后价", "折扣力度"];
        if (result.errors.length || !required.every(key => result.meta.fields?.includes(key))) {
            throw new Error("促销日历表头或格式异常");
        }
        const parsed = readCalendarRows(result.data);
        if (parsed.skipped.length && !parsed.rows.length) throw new Error("促销档期无效");
        return parsed;
    }

    function coversPeriod(row, period) {
        return row.start.slice(0, period.length) <= period && row.end.slice(0, period.length) >= period;
    }

    async function loadCalendar() {
        if (calendar.loading) return;
        calendar.loading = true;
        calendar.warning = "";
        renderCalendar();
        try {
            const res = await fetch(PROMO_SOURCE + "/export?format=csv&gid=0&range=A:I&_=" + Date.now(), {
                cache: "no-store", credentials: "omit", signal: AbortSignal.timeout(30000)
            });
            if (!res.ok) throw new Error("HTTP " + res.status);
            const parsed = parsePromoCsv(await res.text());
            calendar.rows = parsed.rows;
            calendar.updated = new Date().toLocaleString("zh-CN");
            if (parsed.skipped.length) calendar.warning = "有 " + parsed.skipped.length + " 条档期或产品信息不完整，暂未列出。";
        } catch (error) {
            console.warn("促销日历读取失败", error);
            calendar.warning = "无法同步促销日历。" + (calendar.updated ? "当前显示上次成功读取的记录。" : "请稍后点击「刷新日历」重试。");
        } finally {
            calendar.loading = false;
            renderCalendar();
        }
    }

    function renderCalendar() {
        const { rows, loading, updated, warning } = calendar;
        const years = [...new Set(rows.flatMap(row => [row.start.slice(0, 4), row.end.slice(0, 4)]))].sort().reverse();
        if (!years.includes(calendar.year)) calendar.year = years[0] || "";
        const year = calendar.year;
        const months = Array.from({ length: 12 }, (_, i) => toMonthKey(year, i + 1))
            .filter(month => rows.some(row => coversPeriod(row, month)));
        if (!months.includes(calendar.month)) calendar.month = "all";
        const refresh = byId("refreshCalendar");
        refresh.disabled = loading;
        refresh.textContent = loading ? "同步中…" : "刷新日历";
        byId("calendarStatus").textContent = updated ? "上次同步 " + updated : "";
        byId("calendarWarning").hidden = !warning;
        byId("calendarWarning").textContent = warning;
        byId("calendarYear").innerHTML = years.map(y => '<option value="' + y + '">' + y + ' 年</option>').join("");
        byId("calendarYear").value = year;
        byId("calendarFilters").hidden = !rows.length;
        byId("calendarMonths").innerHTML = ["all", ...months].map(month => {
            const label = month === "all" ? "全部月份" : Number(month.slice(-2)) + " 月";
            const selected = month === calendar.month;
            return '<button data-period="' + month + '" aria-pressed="' + selected + '" class="metric-btn' +
                (selected ? " active" : "") + '">' + label + '</button>';
        }).join("");
        renderCalendarTable();
    }

    function renderCalendarTable() {
        const period = calendar.month === "all" ? calendar.year : calendar.month;
        const query = byId("calendarSearch").value.trim().toLowerCase();
        const rows = calendar.rows.filter(row => coversPeriod(row, period) &&
            [row.sku, row.product, row.activity].some(value => value.toLowerCase().includes(query)));
        const count = new Set(rows.map(row => row.sku || row.product)).size;
        byId("calendarCount").textContent = calendar.rows.length ? rows.length + " 条促销 · " + count + " 个型号" : "";
        const table = byId("calendarTable");
        table.parentElement.hidden = !rows.length;
        const empty = byId("calendarEmpty");
        empty.hidden = rows.length > 0 || (!calendar.updated && !!calendar.warning);
        empty.textContent = calendar.rows.length ? "没有匹配的活动，请调整月份或搜索内容。" :
            calendar.loading ? "正在读取促销日历…" : "源表暂无促销记录。";
        const day = date => date.slice(0, 4) === calendar.year ? date.slice(5).replace("-", "/") : date.replaceAll("-", "/");
        table.innerHTML = tableMarkup(["SKU", "产品", "活动", "开始时间", "结束时间", "折前价", "活动价", "折扣力度"],
            rows.map(row => '<tr><td><b>' + escapeHtml(row.sku || "—") + '</b></td><td>' + escapeHtml(row.product || "—") +
                '</td><td>' + escapeHtml(row.activity || "—") + '</td><td>' + day(row.start) + '</td><td>' + day(row.end) +
                '</td><td>' + formatProductPrice(row.price) + '</td><td><strong>' + formatProductPrice(row.offer) +
                '</strong></td><td>' + (row.discount === null ? "—" : formatNumber(row.discount * 100,
                    Number.isInteger(Math.round(row.discount * 1000) / 10) ? 0 : 1) + "%") + '</td></tr>'));
    }

    function promoMonthValue(monthLabel) {
        return PROMO_MONTH_ORDER[String(monthLabel || "").trim()] || 99;
    }

    function promoDateValue(dateLabel) {
        const match = String(dateLabel || "").trim().match(/^(\d+)(?:\.(\d+))?/);
        if (!match) {
            return 9999;
        }
        return Number(match[1]) * 100 + Number(match[2] || 0);
    }

    function sortPromoRows(rows) {
        return (rows || []).slice().sort((left, right) => {
            return promoMonthValue(left.month) - promoMonthValue(right.month)
                || promoDateValue(left.date) - promoDateValue(right.date);
        });
    }

    function renderPromoModels(models) {
        if (!models || !models.length) {
            return "—";
        }
        return [
            "<div class=\"profile-tag-list\">",
            models.map(model => "<span class=\"profile-tag muted\">" + escapeHtml(model) + "</span>").join(""),
            "</div>"
        ].join("");
    }

    function getPromoMonthOptions() {
        const seen = new Set();
        return CONFIG.channels.reduce((months, channel) => {
            (CONFIG.promoCalendars[channel.key] && CONFIG.promoCalendars[channel.key].rows || []).forEach(row => {
                if (row.month && !seen.has(row.month)) {
                    seen.add(row.month);
                    months.push(row.month);
                }
            });
            return months;
        }, []).sort((left, right) => promoMonthValue(left) - promoMonthValue(right));
    }

    function growthClass(value) {
        if (value === null || value === undefined || !Number.isFinite(value)) {
            return "neutral";
        }
        if (value > 0) {
            return "positive";
        }
        if (value < 0) {
            return "negative";
        }
        return "neutral";
    }

    function renderDelta(value) {
        return "<span class=\"delta " + growthClass(value) + "\">" + formatPercent(value, false) + "</span>";
    }

    function calculateGrowth(current, previous) {
        if (!Number.isFinite(current) || !Number.isFinite(previous) || previous === 0) {
            return null;
        }
        return (current - previous) / Math.abs(previous);
    }

    function hexToRgba(hex, alpha) {
        const normalized = String(hex || "").replace("#", "");
        if (normalized.length !== 6) {
            return "rgba(15, 118, 110, " + alpha + ")";
        }
        const red = Number.parseInt(normalized.slice(0, 2), 16);
        const green = Number.parseInt(normalized.slice(2, 4), 16);
        const blue = Number.parseInt(normalized.slice(4, 6), 16);
        return "rgba(" + red + ", " + green + ", " + blue + ", " + alpha + ")";
    }

    function toMonthKey(year, month) {
        return String(year) + "-" + String(month).padStart(2, "0");
    }

    function monthIndex(monthKey) {
        const parts = String(monthKey).split("-").map(Number);
        return parts[0] * 12 + parts[1] - 1;
    }

    function storeMonthlyMetric(value, channelKey, monthCount) {
        const storeCount = Math.max(1, CONFIG.storeCounts[channelKey] || 1);
        const safeMonthCount = Math.max(1, monthCount || 1);
        return value / storeCount / safeMonthCount;
    }

    function previousMonthKey(monthKey) {
        const index = monthIndex(monthKey) - 1;
        const year = Math.floor(index / 12);
        const month = index % 12 + 1;
        return toMonthKey(year, month);
    }

    function sameMonthLastYearKey(monthKey) {
        const parts = String(monthKey).split("-").map(Number);
        return toMonthKey(parts[0] - 1, parts[1]);
    }

    function baseSku(rawSku) {
        const value = String(rawSku || "").trim();
        if (!value) {
            return CONFIG.adjustmentLabel;
        }
        const code = value.split("-")[0].trim();
        return isBaseProductSku(code) ? code.toUpperCase() : code || CONFIG.adjustmentLabel;
    }

    function normalizeProductKey(rawSku) {
        return String(rawSku || "").trim().toUpperCase();
    }

    function priceTupleToObject(tuple) {
        if (!Array.isArray(tuple) || !tuple.length) {
            return { msrp: null, po: null, net: null };
        }
        const msrp = Number(tuple[0]);
        const po = Number(tuple[1]);
        const net = Number(tuple[2]);
        return {
            msrp: Number.isFinite(msrp) ? msrp : null,
            po: Number.isFinite(po) ? po : null,
            net: Number.isFinite(net) ? net : null
        };
    }

    function buildExactPriceCandidates(rawSku) {
        const key = normalizeProductKey(rawSku);
        if (!key) {
            return [];
        }
        const candidates = [key];
        if (/\-US$/i.test(key)) {
            candidates.push(key.replace(/\-US$/i, ""));
        } else if (/\-/.test(key)) {
            candidates.push(key + "-US");
        }
        return candidates;
    }

    function lookupProductPrice(channelKey, row) {
        const pricing = CHANNEL_PRODUCT_PRICING[channelKey] || {};
        const exactPricing = pricing.exact || {};
        const basePricing = pricing.base || {};
        const exactCandidates = row.level === "specific" ? buildExactPriceCandidates(row.sku) : [];

        for (let index = 0; index < exactCandidates.length; index += 1) {
            if (exactPricing[exactCandidates[index]]) {
                return priceTupleToObject(exactPricing[exactCandidates[index]]);
            }
        }

        const baseKey = normalizeProductKey(row.baseSku || baseSku(row.sku));
        if (basePricing[baseKey]) {
            return priceTupleToObject(basePricing[baseKey]);
        }

        return { msrp: null, po: null, net: null };
    }

    function formatProductPrice(value) {
        if (!Number.isFinite(value)) {
            return "—";
        }
        const truncated = Math.trunc(Number(value + "e2")) / 100;
        return new Intl.NumberFormat("en-US", {
            style: "currency",
            currency: "USD",
            maximumFractionDigits: 2,
            minimumFractionDigits: 2
        }).format(truncated);
    }

    function buildMonthRange(cutoff) {
        const latestIndex = monthIndex(cutoff);
        const startIndex = CONFIG.startYear * 12;
        const range = [];
        for (let index = startIndex; index <= latestIndex; index += 1) {
            const year = Math.floor(index / 12);
            const month = index % 12 + 1;
            if (CONFIG.focusYears.includes(year)) {
                range.push(toMonthKey(year, month));
            }
        }
        return range;
    }

    function blankMetricMap(monthKeys) {
        const map = Object.create(null);
        monthKeys.forEach(monthKey => {
            map[monthKey] = { qty: 0, sales: 0 };
        });
        return map;
    }

    function sumMetrics(source, monthKeys) {
        return (monthKeys || []).reduce((acc, monthKey) => {
            const row = (source && source[monthKey]) || { qty: 0, sales: 0 };
            acc.qty += row.qty;
            acc.sales += row.sales;
            return acc;
        }, { qty: 0, sales: 0 });
    }

    function escapeHtml(value) {
        return String(value || "").replace(/[&<>"']/g, function(char) {
            return {
                "&": "&amp;",
                "<": "&lt;",
                ">": "&gt;",
                "\"": "&quot;",
                "'": "&#39;"
            }[char];
        });
    }

    function monthKeysSince(monthKeys, startMonthKey) {
        const startIndex = monthIndex(startMonthKey);
        return (monthKeys || []).filter(monthKey => monthIndex(monthKey) >= startIndex);
    }

    function countSoldSkusForMonths(skuMonthly, monthKeys) {
        return Object.keys(skuMonthly || {}).filter(sku => {
            if (sku === CONFIG.adjustmentLabel || !isBaseProductSku(sku)) {
                return false;
            }
            const totals = sumMetrics(skuMonthly[sku], monthKeys);
            return totals.qty > 0 || totals.sales > 0;
        }).length;
    }

    function isBaseProductSku(sku) {
        return /^[A-Z]\d{3}$/i.test(String(sku || "").trim());
    }

    function compareProductMixItems(left, right) {
        if (right.sales !== left.sales) {
            return right.sales - left.sales;
        }
        if (right.qty !== left.qty) {
            return right.qty - left.qty;
        }
        return String(left.sku || "").localeCompare(String(right.sku || ""));
    }

    function buildProductMix(records, skuMonthly, monthKeys, startMonthKey) {
        const relevantKeys = monthKeysSince(monthKeys, startMonthKey);
        const items = Object.keys(skuMonthly).map(sku => {
            const totals = sumMetrics(skuMonthly[sku], relevantKeys);
            return {
                sku: sku,
                qty: totals.qty,
                sales: totals.sales
            };
        }).filter(item => {
            return item.sku !== CONFIG.adjustmentLabel &&
                isBaseProductSku(item.sku) &&
                (item.qty !== 0 || item.sales !== 0);
        }).sort(compareProductMixItems);

        const totalSales = items.reduce((sum, item) => sum + item.sales, 0);
        const totalQty = items.reduce((sum, item) => sum + item.qty, 0);

        items.forEach(item => {
            item.salesShare = totalSales > 0 ? item.sales / totalSales : null;
            item.qtyShare = totalQty > 0 ? item.qty / totalQty : null;
        });

        const relevantKeySet = new Set(relevantKeys);
        const specificByBase = Object.create(null);

        (records || []).forEach(record => {
            if (!relevantKeySet.has(record.monthKey) || !isHeadphone(record)) {
                return;
            }
            if (record.sku === CONFIG.adjustmentLabel || (record.qty === 0 && record.sales === 0)) {
                return;
            }

            const specificSku = String(record.specificSku || "").trim();
            if (!specificSku || specificSku === record.sku ) {
                return;
            }

            if (!specificByBase[record.sku]) {
                specificByBase[record.sku] = Object.create(null);
            }
            if (!specificByBase[record.sku][specificSku]) {
                specificByBase[record.sku][specificSku] = {
                    sku: specificSku,
                    qty: 0,
                    sales: 0
                };
            }

            specificByBase[record.sku][specificSku].qty += record.qty;
            specificByBase[record.sku][specificSku].sales += record.sales;
        });

        const detailedRows = [];

        items.forEach((item, index) => {
            const specificItems = Object.values(specificByBase[item.sku] || {}).sort(compareProductMixItems).map(specificItem => {
                return {
                    level: "specific",
                    baseSku: item.sku,
                    sku: specificItem.sku,
                    qty: specificItem.qty,
                    sales: specificItem.sales,
                    qtyShare: totalQty > 0 ? specificItem.qty / totalQty : null,
                    salesShare: totalSales > 0 ? specificItem.sales / totalSales : null
                };
            });

            item.specificItems = specificItems;
            detailedRows.push({
                level: "base",
                rank: index + 1,
                baseSku: item.sku,
                sku: item.sku,
                qty: item.qty,
                sales: item.sales,
                qtyShare: item.qtyShare,
                salesShare: item.salesShare,
                specificItems: specificItems
            });
            specificItems.forEach(specificItem => {
                detailedRows.push(specificItem);
            });
        });

        return {
            startMonthKey: startMonthKey,
            monthKeys: relevantKeys,
            items: items,
            detailedRows: detailedRows,
            totalSales: totalSales,
            totalQty: totalQty
        };
    }

    function normalizeRecord(row, sheet) {
        const year = Number.parseInt(String(row.Year || "").trim(), 10);
        const month = Number.parseInt(String(row.Month || "").trim(), 10);
        if (!CONFIG.focusYears.includes(year) || !Number.isInteger(month) || month < 1 || month > 12) {
            return null;
        }

        const rawSku = String(row.SKU || "").trim();
        const specificSku = String(row["Specific SKU"] || "").trim();
        const qtyFields = sheet ? [sheet.quantity] : ["Total Quantity Sold", "Qty"];
        const salesFields = sheet ? [sheet.amount] : ["Total Sales", "Sales"];
        const hasQty = qtyFields.some(field => /\d/.test(row[field] ?? ""));
        const hasAmount = salesFields.some(field => /\d/.test(row[field] ?? ""));
        if (!hasQty && !hasAmount) return null;
        const qty = parseNumberFromFields(row, qtyFields);
        const sales = parseNumberFromFields(row, salesFields);

        const primarySku = rawSku || specificSku;

        return {
            year: year,
            month: month,
            monthKey: toMonthKey(year, month),
            rawSku: primarySku,
            sku: baseSku(primarySku),
            specificSku: specificSku || primarySku,
            pendingApproval: sheet === CONFIG.sheets.sales &&
                String(row["Order Status"] || "").trim().toLowerCase() === "pending approval",
            ...(sheet === CONFIG.sheets.returns && {
                requested: row["退货口径"] === "申请",
                review: String(row["核对备注"] || "").trim()
            }),
            hasQty, hasAmount,
            qty: qty,
            sales: sales
        };
    }

    function sortSkus(left, right, skuMonthly, monthKeys) {
        if (left === CONFIG.adjustmentLabel) {
            return 1;
        }
        if (right === CONFIG.adjustmentLabel) {
            return -1;
        }

        const recentKeys = monthKeys.filter(monthKey => monthKey.startsWith("2026-"));
        const priorKeys = monthKeys.filter(monthKey => monthKey.startsWith("2025-"));
        const leftRecentSales = sumMetrics(skuMonthly[left], recentKeys).sales;
        const rightRecentSales = sumMetrics(skuMonthly[right], recentKeys).sales;
        if (rightRecentSales !== leftRecentSales) {
            return rightRecentSales - leftRecentSales;
        }

        const leftPriorSales = sumMetrics(skuMonthly[left], priorKeys).sales;
        const rightPriorSales = sumMetrics(skuMonthly[right], priorKeys).sales;
        if (rightPriorSales !== leftPriorSales) {
            return rightPriorSales - leftPriorSales;
        }

        return left.localeCompare(right);
    }

    function findTopSkuForMonths(skuMonthly, monthKeys) {
        let winner = null;
        Object.keys(skuMonthly).forEach(sku => {
            const totals = sumMetrics(skuMonthly[sku], monthKeys);
            if (totals.qty === 0 && totals.sales === 0) {
                return;
            }
            if (!isBaseProductSku(sku)) {
                return;
            }
            if (!winner || totals.sales > winner.sales || (totals.sales === winner.sales && totals.qty > winner.qty)) {
                winner = {
                    sku: sku,
                    qty: totals.qty,
                    sales: totals.sales
                };
            }
        });
        return winner || {
            sku: "—",
            qty: 0,
            sales: 0
        };
    }

    function buildMonthlyRows(monthKeys, monthlyTotals, skuMonthly, reported) {
        return monthKeys.map(monthKey => {
            if (!reported.has(monthKey)) return { monthKey, qty: null, sales: null, qtyYoY: null, salesYoY: null, qtyMoM: null, salesMoM: null };
            const current = monthlyTotals[monthKey] || { qty: 0, sales: 0 };
            const previous = monthlyTotals[previousMonthKey(monthKey)] || { qty: 0, sales: 0 };
            const lastYear = monthlyTotals[sameMonthLastYearKey(monthKey)] || { qty: 0, sales: 0 };
            return {
                monthKey: monthKey,
                qty: current.qty,
                sales: current.sales,
                qtyMoM: calculateGrowth(current.qty, previous.qty),
                salesMoM: calculateGrowth(current.sales, previous.sales),
                qtyYoY: calculateGrowth(current.qty, lastYear.qty),
                salesYoY: calculateGrowth(current.sales, lastYear.sales),
                topSku: findTopSkuForMonths(skuMonthly, [monthKey])
            };
        });
    }

    function buildDashboard(records, channel, cutoff) {
        const monthKeys = buildMonthRange(cutoff);
        const monthlyTotals = blankMetricMap(monthKeys);
        const yearlyTotals = {};
        const skuMonthly = Object.create(null);

        CONFIG.focusYears.forEach(year => {
            yearlyTotals[year] = { qty: 0, sales: 0 };
        });

        records.forEach(record => {
            const month = monthlyTotals[record.monthKey];
            month.sales += record.sales;
            yearlyTotals[record.year].sales += record.sales;
            if (!isHeadphone(record)) return;
            month.qty += record.qty;
            yearlyTotals[record.year].qty += record.qty;

            if (!skuMonthly[record.sku]) {
                skuMonthly[record.sku] = blankMetricMap(monthKeys);
            }
            skuMonthly[record.sku][record.monthKey].qty += record.qty;
            skuMonthly[record.sku][record.monthKey].sales += record.sales;
        });

        const baseSkus = Object.keys(skuMonthly).sort((left, right) => sortSkus(left, right, skuMonthly, monthKeys));
        const latestMonthKey = monthKeys[monthKeys.length - 1] || toMonthKey(CONFIG.startYear, 1);
        const latestMonthNumber = Number(latestMonthKey.slice(5, 7));
        const yearKeys = {};
        const samePeriodKeys = {};

        CONFIG.focusYears.forEach(year => {
            yearKeys[year] = monthKeys.filter(monthKey => monthKey.startsWith(String(year) + "-"));
            samePeriodKeys[year] = yearKeys[year].filter(monthKey => Number(monthKey.slice(5, 7)) <= latestMonthNumber);
        });

        const reported = new Set(records.map(record => record.monthKey));
        const monthlyRows = buildMonthlyRows(monthKeys, monthlyTotals, skuMonthly, reported);
        const latestMonth = monthlyTotals[latestMonthKey] || { qty: 0, sales: 0 };
        const samePeriodByYear = {};

        CONFIG.focusYears.forEach(year => {
            samePeriodByYear[year] = sumMetrics(monthlyTotals, samePeriodKeys[year]);
        });

        const productMixSinceStart = buildProductMix(records, skuMonthly, monthKeys, CONFIG.structureStartMonth);

        return {
            channel: channel,
            reported,
            monthKeys: monthKeys,
            yearKeys: yearKeys,
            samePeriodKeys: samePeriodKeys,
            monthlyTotals: monthlyTotals,
            yearlyTotals: yearlyTotals,
            monthlyRows: monthlyRows,
            skuMonthly: skuMonthly,
            baseSkus: baseSkus,
            latestMonthKey: latestMonthKey,
            latestMonthNumber: latestMonthNumber,
            latestMonth: latestMonth,

            samePeriodByYear: samePeriodByYear,
            ytdTopSku: findTopSkuForMonths(skuMonthly, samePeriodKeys[2026]),

            historicalMix: () => buildProductMix(records, skuMonthly, monthKeys, CONFIG.legacyMixStart),
            productMixSinceStart: productMixSinceStart
        };
    }

    function getActiveDashboard() {
        return state.dashboards[state.activeChannelKey] || null;
    }

    function channelStyle(channel) {
        return "--channel-accent:" + channel.accent + ";--channel-soft:" + hexToRgba(channel.accent, 0.14) + ";";
    }

    function renderProfileTags(values, className) {
        if (!values || !values.length) {
            return "<span class=\"profile-tag muted\">暂无</span>";
        }
        return values.map(value => {
            return "<span class=\"profile-tag" + (className ? " " + className : "") + "\">" + escapeHtml(value) + "</span>";
        }).join("");
    }

    function renderMixBadge(isPopSku) {
        return "<span class=\"mix-badge" + (isPopSku ? "" : " out") + "\">" + (isPopSku ? "POP" : "非POP") + "</span>";
    }

    function mixExpansionKey(channelKey, baseSkuValue) {
        return String(channelKey || "") + ":" + String(baseSkuValue || "");
    }

    function isMixBaseExpanded(channelKey, baseSkuValue) {
        return Boolean(state.expandedMixBases[mixExpansionKey(channelKey, baseSkuValue)]);
    }

    function renderBusinessMetricCard(label, value) {
        return [
            "<article class=\"business-metric-card\">",
            "<p class=\"business-metric-label\">" + escapeHtml(label) + "</p>",
            "<p class=\"business-metric-value\">" + escapeHtml(value) + "</p>",
            "</article>"
        ].join("");
    }

    function renderMixWatchCard(label, value, note) {
        return [
            "<article class=\"business-metric-card mix-watch-card\">",
            "<p class=\"business-metric-label\">" + escapeHtml(label) + "</p>",
            "<p class=\"business-metric-value\">" + escapeHtml(value) + "</p>",
            note ? "<p class=\"mix-watch-note\">" + escapeHtml(note) + "</p>" : "",
            "</article>"
        ].join("");
    }

    function renderProgressMeta(item) {
        const parts = [item.status, item.owner, item.priority].filter(Boolean);
        if (!parts.length) {
            return "";
        }
        return "<div class=\"timeline-meta\">" + parts.map(part => {
            return "<span class=\"timeline-tag\">" + escapeHtml(part) + "</span>";
        }).join("") + "</div>";
    }

    function isTodoActionModule(module) {
        return module && module.id === ACTION_TODO_MODULE_ID;
    }

    function parseActionMeta(meta) {
        const source = String(meta || "").trim();
        const result = {
            channel: "",
            status: "",
            priority: "",
            meta: ""
        };
        if (!source) {
            return result;
        }

        const leftovers = [];
        source.split(/\s*[|｜]\s*|[;；]\s*|\n+/).forEach(part => {
            const text = part.trim();
            if (!text) {
                return;
            }
            const separatorIndex = text.search(/[:：]/);
            if (separatorIndex < 0) {
                leftovers.push(text);
                return;
            }
            const key = text.slice(0, separatorIndex).trim();
            const value = text.slice(separatorIndex + 1).trim();
            if (/渠道/.test(key)) {
                result.channel = value;
                return;
            }
            if (/状态/.test(key)) {
                result.status = value;
                return;
            }
            if (/优先级|优先/.test(key)) {
                result.priority = value;
                return;
            }
            leftovers.push(text);
        });
        result.meta = leftovers.join(" | ");
        return result;
    }

    function getActionPriority(value) {
        const text = String(value || "").trim().toLowerCase();
        let key = "medium";
        if (/低|low|^l$/.test(text)) {
            key = "low";
        } else if (/高|紧急|urgent|high|^h$/.test(text)) {
            key = "high";
        } else if (/中|medium|mid|^m$/.test(text)) {
            key = "medium";
        }
        return ACTION_PRIORITY_LEVELS.find(level => level.key === key) || ACTION_PRIORITY_LEVELS[1];
    }

    function normalizeActionPriorityValue(value) {
        return getActionPriority(value).shortLabel;
    }

    function normalizeActionItem(item, options) {
        const source = item || {};
        const parsedMeta = parseActionMeta(source.meta);
        const hasStructuredMeta = Boolean(parsedMeta.channel || parsedMeta.status || parsedMeta.priority);
        const isTodo = Boolean(options && options.isTodo);
        const priority = source.priority || parsedMeta.priority || "";
        const title = source.title || "";
        const note = source.note || source.text || "";
        return Object.assign({}, source, {
            id: source.id || createActionId("task"),
            title: title,
            note: note,
            meta: hasStructuredMeta ? parsedMeta.meta : (source.meta || ""),
            channel: source.channel || parsedMeta.channel || "",
            status: source.status || parsedMeta.status || "",
            priority: priority ? normalizeActionPriorityValue(priority) : (isTodo ? "中" : "")
        });
    }

    function renderActionAttributes(item, includeEmpty) {
        const priority = getActionPriority(item.priority);
        const fields = [
            { label: "渠道", value: item.channel || (includeEmpty ? "未设置" : ""), type: "channel" },
            { label: "状态", value: item.status || (includeEmpty ? "未设置" : ""), type: "status" },
            { label: "优先级", value: item.priority || priority.shortLabel, type: "priority priority-" + priority.key }
        ].filter(field => field.value);

        if (!fields.length) {
            return "";
        }

        return [
            "<div class=\"action-attr-row\">",
            fields.map(field => {
                return "<span class=\"action-attr-pill " + escapeHtml(field.type) + "\">" + escapeHtml(field.label) + "：" + escapeHtml(field.value) + "</span>";
            }).join(""),
            "</div>"
        ].join("");
    }

    function renderActionItemDetails(item, includeStructuredAttrs) {
        return [
            includeStructuredAttrs || item.channel || item.status || item.priority ? renderActionAttributes(item, includeStructuredAttrs) : "",
            item.meta ? "<span>" + escapeHtml(item.meta) + "</span>" : ""
        ].filter(Boolean).join("");
    }

    function renderActiveChecklistItem(module, item) {
        const isTodo = isTodoActionModule(module);
        const priority = getActionPriority(item.priority);
        const classes = ["checklist-item"];
        if (isTodo) {
            classes.push("todo-checklist-item", "priority-" + priority.key);
        }

        return [
            "<div class=\"" + classes.join(" ") + "\" data-action-item=\"" + escapeHtml(item.id) + "\">",
            "<button class=\"checklist-box\" type=\"button\" aria-label=\"完成 " + escapeHtml(item.title) + "\" data-action-complete=\"" + escapeHtml(item.id) + "\" data-action-module=\"" + escapeHtml(module.id) + "\"></button>",
            "<div class=\"checklist-copy\">",
            "<strong>" + escapeHtml(item.title) + "</strong>",
            item.note ? "<span class=\"checklist-note\">" + escapeHtml(item.note) + "</span>" : "",
            renderActionItemDetails(item, isTodo),
            "</div>",
            "<div class=\"checklist-actions\">",
            "<button class=\"action-mini-btn\" type=\"button\" data-action-edit=\"" + escapeHtml(item.id) + "\" data-action-module=\"" + escapeHtml(module.id) + "\">编辑</button>",
            "<button class=\"action-mini-btn danger\" type=\"button\" data-action-delete=\"" + escapeHtml(item.id) + "\" data-action-module=\"" + escapeHtml(module.id) + "\">删除</button>",
            "</div>",
            "</div>"
        ].join("");
    }

    function renderTodoPriorityGroups(module, items) {
        const rows = (items || []).map(item => normalizeActionItem(item, { isTodo: true }));
        return [
            "<div class=\"todo-priority-groups\">",
            ACTION_PRIORITY_LEVELS.map(level => {
                const groupItems = rows.filter(item => getActionPriority(item.priority).key === level.key);
                return [
                    "<section class=\"todo-priority-section priority-" + escapeHtml(level.key) + "\">",
                    "<div class=\"todo-priority-heading\">",
                    "<div>",
                    "<p class=\"todo-priority-eyebrow\">" + escapeHtml(level.summary) + "</p>",
                    "<h4>" + escapeHtml(level.label) + "</h4>",
                    "</div>",
                    "<span class=\"todo-priority-count\">" + formatNumber(groupItems.length) + " 项</span>",
                    "</div>",
                    groupItems.length ? [
                        "<div class=\"checklist-list\">",
                        groupItems.map(item => renderActiveChecklistItem(module, item)).join(""),
                        "</div>"
                    ].join("") : "<div class=\"checklist-empty\">" + escapeHtml(level.empty) + "</div>",
                    "</section>"
                ].join("");
            }).join(""),
            "</div>"
        ].join("");
    }

    function buildDefaultActionBoard() {
        return {
            version: 1,
            modules: (CONFIG.businessPlaceholders.topActions || []).map((module, moduleIndex) => {
                const moduleId = "top-action-" + moduleIndex;
                return {
                    id: moduleId,
                    kicker: module.kicker || "",
                    title: module.title || "",
                    description: module.description || "",
                    badge: module.badge || "Checklist",
                    rows: (module.rows || []).map((item, itemIndex) => {
                        return normalizeActionItem({
                            id: moduleId + "-item-" + itemIndex,
                            title: item.title || "",
                            note: item.note || item.text || "",
                            meta: item.meta || "",
                            channel: item.channel || "",
                            status: item.status || "",
                            priority: item.priority || ""
                        }, { isTodo: moduleId === ACTION_TODO_MODULE_ID });
                    })
                };
            }),
            history: [],
            deletedTasks: [],
            deletedIds: []
        };
    }

    function normalizeActionBoard(savedBoard) {
        const defaultBoard = buildDefaultActionBoard();
        const savedModules = Array.isArray(savedBoard && savedBoard.modules) ? savedBoard.modules : [];
        const savedHistory = Array.isArray(savedBoard && savedBoard.history)
            ? savedBoard.history.map(item => normalizeActionItem(item, { isTodo: item && item.moduleId === ACTION_TODO_MODULE_ID }))
            : [];
        const savedDeletedTasks = Array.isArray(savedBoard && savedBoard.deletedTasks)
            ? savedBoard.deletedTasks.map(item => normalizeActionItem(item, { isTodo: item && item.moduleId === ACTION_TODO_MODULE_ID }))
            : [];
        const deletedIds = new Set(Array.isArray(savedBoard && savedBoard.deletedIds) ? savedBoard.deletedIds : []);
        const historySourceIds = new Set(savedHistory.map(item => item.sourceTaskId).filter(Boolean));
        const deletedTaskSourceIds = new Set(savedDeletedTasks.map(item => item.sourceTaskId).filter(Boolean));
        const normalizedModules = defaultBoard.modules.map(defaultModule => {
            const savedModule = savedModules.find(module => module.id === defaultModule.id) || {};
            const savedRows = Array.isArray(savedModule.rows)
                ? savedModule.rows.map(item => normalizeActionItem(item, { isTodo: defaultModule.id === ACTION_TODO_MODULE_ID }))
                : [];
            const rowIds = new Set(savedRows.map(item => item.id));
            const mergedRows = savedRows.slice();

            defaultModule.rows.forEach(defaultRow => {
                if (!rowIds.has(defaultRow.id) && !deletedIds.has(defaultRow.id) && !historySourceIds.has(defaultRow.id) && !deletedTaskSourceIds.has(defaultRow.id)) {
                    mergedRows.push(defaultRow);
                }
            });

            return {
                id: defaultModule.id,
                kicker: defaultModule.kicker,
                title: defaultModule.title,
                description: defaultModule.description,
                badge: defaultModule.badge,
                rows: mergedRows
            };
        });

        return {
            version: 1,
            modules: normalizedModules,
            history: savedHistory,
            deletedTasks: savedDeletedTasks,
            deletedIds: Array.from(deletedIds)
        };
    }

    function ensureActionBoard() {
        if (state.actionBoard) {
            return state.actionBoard;
        }

        try {
            const saved = JSON.parse(window.localStorage.getItem(ACTION_BOARD_STORAGE_KEY) || "null");
            state.actionBoard = normalizeActionBoard(saved);
        } catch (error) {
            console.warn("Failed to read NATM action board storage", error);
            reportStorageError();
            state.actionBoard = buildDefaultActionBoard();
        }

        return state.actionBoard;
    }

    function saveActionBoard() {
        if (!state.actionBoard) {
            return;
        }
        try {
            window.localStorage.setItem(ACTION_BOARD_STORAGE_KEY, JSON.stringify(state.actionBoard));
        } catch (error) {
            console.warn("Failed to save NATM action board storage", error);
            reportStorageError();
        }
    }

    function createActionId(prefix) {
        return prefix + "-" + Date.now().toString(36) + "-" + Math.random().toString(36).slice(2, 8);
    }

    function findActionModule(moduleId) {
        const board = ensureActionBoard();
        return board.modules.find(module => module.id === moduleId) || null;
    }

    function findActionItem(moduleId, itemId) {
        const module = findActionModule(moduleId);
        if (!module) {
            return { module: null, item: null, index: -1 };
        }
        const index = module.rows.findIndex(item => item.id === itemId);
        return {
            module: module,
            item: index >= 0 ? module.rows[index] : null,
            index: index
        };
    }

    function updateDeletedActionId(taskId, shouldDelete) {
        const board = ensureActionBoard();
        const deletedIds = new Set(board.deletedIds || []);
        if (shouldDelete) {
            deletedIds.add(taskId);
        } else {
            deletedIds.delete(taskId);
        }
        board.deletedIds = Array.from(deletedIds);
    }

    function promptActionFields(initial, module) {
        const normalizedInitial = normalizeActionItem(initial, { isTodo: isTodoActionModule(module) });
        const title = window.prompt("任务标题", normalizedInitial.title || "");
        if (title === null) {
            return null;
        }
        if (!title.trim()) {
            window.alert("标题不能为空。");
            return null;
        }
        const note = window.prompt("任务说明", normalizedInitial.note || "");
        if (note === null) {
            return null;
        }

        if (isTodoActionModule(module)) {
            const channel = window.prompt("渠道（如：NFM / RCW / Abt / BSM / All）", normalizedInitial.channel || "");
            if (channel === null) {
                return null;
            }
            const status = window.prompt("状态（如：待会议 / 进行中 / 待提需 / 执行中）", normalizedInitial.status || "");
            if (status === null) {
                return null;
            }
            const priority = window.prompt("优先级（高 / 中 / 低）", normalizedInitial.priority || "中");
            if (priority === null) {
                return null;
            }
            const meta = window.prompt("其他补充信息（可留空）", normalizedInitial.meta || "");
            if (meta === null) {
                return null;
            }
            return {
                title: title.trim(),
                note: note.trim(),
                meta: meta.trim(),
                channel: channel.trim(),
                status: status.trim(),
                priority: normalizeActionPriorityValue(priority)
            };
        }

        const meta = window.prompt("补充信息", normalizedInitial.meta || "");
        if (meta === null) {
            return null;
        }
        return {
            title: title.trim(),
            note: note.trim(),
            meta: meta.trim()
        };
    }

    function openActionEditor(moduleId, itemId) {
        if (!els.actionEditor || !els.actionEditorForm || !els.actionEditorTitleInput) {
            return false;
        }
        const module = findActionModule(moduleId);
        if (!module) {
            return false;
        }
        const result = itemId ? findActionItem(moduleId, itemId) : { item: null };
        if (itemId && !result.item) {
            return false;
        }
        const isTodo = isTodoActionModule(module);
        const item = normalizeActionItem(result.item || { title: "", note: "", meta: "" }, { isTodo: isTodo });

        els.actionEditor.dataset.moduleId = module.id;
        els.actionEditor.dataset.itemId = itemId || "";
        els.actionEditor.dataset.mode = itemId ? "edit" : "add";
        els.actionEditor.dataset.isTodo = isTodo ? "1" : "0";

        if (els.actionEditorHeading) {
            els.actionEditorHeading.textContent = itemId ? "编辑任务" : "新增任务";
        }
        if (els.actionEditorSubtitle) {
            els.actionEditorSubtitle.textContent = module.title + (isTodo ? " · 可修改标题、说明、渠道、状态、优先级和补充信息" : " · 可修改标题、说明和补充信息");
        }
        if (els.actionEditorTodoFields) {
            els.actionEditorTodoFields.hidden = !isTodo;
        }
        if (els.actionEditorMetaLabel) {
            els.actionEditorMetaLabel.textContent = isTodo ? "其他补充信息" : "补充信息";
        }

        els.actionEditorTitleInput.value = item.title || "";
        els.actionEditorNoteInput.value = item.note || "";
        els.actionEditorMetaInput.value = item.meta || "";
        if (els.actionEditorChannelInput) {
            els.actionEditorChannelInput.value = item.channel || (!itemId && isTodo && state.activeChannelKey !== "all" ? getChannelConfig(state.activeChannelKey).label : "");
        }
        if (els.actionEditorStatusInput) {
            els.actionEditorStatusInput.value = item.status || "";
        }
        if (els.actionEditorPriorityInput) {
            els.actionEditorPriorityInput.value = normalizeActionPriorityValue(item.priority || "中");
        }

        els.actionEditor.hidden = false;
        els.actionEditor.setAttribute("aria-hidden", "false");
        document.body.classList.add("modal-open");
        window.setTimeout(() => els.actionEditorTitleInput.focus(), 0);
        return true;
    }

    function closeActionEditor() {
        if (!els.actionEditor) {
            return;
        }
        els.actionEditor.hidden = true;
        els.actionEditor.setAttribute("aria-hidden", "true");
        document.body.classList.remove("modal-open");
    }

    function readActionEditorFields(module) {
        if (!els.actionEditorTitleInput || !els.actionEditorNoteInput || !els.actionEditorMetaInput) {
            return null;
        }
        const title = els.actionEditorTitleInput.value.trim();
        if (!title) {
            window.alert("任务标题不能为空。");
            els.actionEditorTitleInput.focus();
            return null;
        }

        const fields = {
            title: title,
            note: els.actionEditorNoteInput.value.trim(),
            meta: els.actionEditorMetaInput.value.trim()
        };

        if (isTodoActionModule(module)) {
            fields.channel = els.actionEditorChannelInput ? els.actionEditorChannelInput.value.trim() : "";
            fields.status = els.actionEditorStatusInput ? els.actionEditorStatusInput.value.trim() : "";
            fields.priority = normalizeActionPriorityValue(els.actionEditorPriorityInput ? els.actionEditorPriorityInput.value : "中");
        }

        return fields;
    }

    function submitActionEditorForm(event) {
        event.preventDefault();
        if (!els.actionEditor) {
            return;
        }
        const moduleId = els.actionEditor.dataset.moduleId || "";
        const itemId = els.actionEditor.dataset.itemId || "";
        const module = findActionModule(moduleId);
        if (!module) {
            closeActionEditor();
            return;
        }
        const fields = readActionEditorFields(module);
        if (!fields) {
            return;
        }

        if (itemId) {
            const result = findActionItem(moduleId, itemId);
            if (result.item) {
                Object.assign(result.item, normalizeActionItem(Object.assign({}, result.item, fields), { isTodo: isTodoActionModule(module) }));
            }
        } else {
            module.rows.push(normalizeActionItem(Object.assign({ id: createActionId("task") }, fields), { isTodo: isTodoActionModule(module) }));
        }

        saveActionBoard();
        renderPage();
        closeActionEditor();
    }

    function renderChecklistCard(module) {
        const items = isTodoActionModule(module) ? visibleTodos() : module.rows || [];
        const emptyText = module.body || "暂时空着";
        return [
            "<article class=\"info-card checklist-card\">",
            "<div class=\"info-card-head\">",
            "<div>",
            module.kicker ? "<p class=\"info-kicker\">" + escapeHtml(module.kicker) + "</p>" : "",
            "<h3 class=\"info-card-title\">" + escapeHtml(module.title) + "</h3>",
            module.description ? "<p class=\"info-card-copy\">" + escapeHtml(module.description) + "</p>" : "",
            "</div>",
            "<div class=\"action-card-tools\">",
            "<span class=\"info-badge\">" + escapeHtml(module.badge || "Checklist") + "</span>",
            "<button class=\"action-mini-btn primary\" type=\"button\" data-action-add=\"" + escapeHtml(module.id) + "\">新增</button>",
            "</div>",
            "</div>",
            isTodoActionModule(module)
                ? renderTodoPriorityGroups(module, items)
                : (items.length ? [
                    "<div class=\"checklist-list\">",
                    items.map(item => renderActiveChecklistItem(module, item)).join(""),
                    "</div>"
                ].join("") : "<div class=\"checklist-empty\">" + escapeHtml(emptyText) + "</div>"),
            "</article>"
        ].join("");
    }

    function renderActionHistory(history) {
        const items = (history || []).slice().sort((left, right) => {
            return String(right.completedAt || "").localeCompare(String(left.completedAt || ""));
        });

        return [
            "<details class=\"info-card action-history-card\">",
            "<summary class=\"action-history-summary\">",
            "<div>",
            "<p class=\"info-kicker\">历史沉淀</p>",
            "<h3 class=\"info-card-title\">历史完成事件</h3>",
            "<p class=\"info-card-copy\">点击展开后可以查看已完成动作，也可以恢复为待办或删除历史记录。</p>",
            "</div>",
            "<span class=\"info-badge\">" + formatNumber(items.length) + " completed</span>",
            "</summary>",
            items.length ? [
                "<div class=\"action-history-toolbar\">",
                "<button class=\"action-mini-btn danger\" type=\"button\" data-history-clear=\"1\">清空历史</button>",
                "</div>",
                "<div class=\"checklist-list action-history-list\">",
                items.map(item => {
                    return [
                        "<div class=\"checklist-item done\">",
                        "<span class=\"checklist-box\" aria-hidden=\"true\"></span>",
                        "<div class=\"checklist-copy\">",
                        "<strong>" + escapeHtml(item.title) + "</strong>",
                        item.note ? "<span class=\"checklist-note\">" + escapeHtml(item.note) + "</span>" : "",
                        renderActionItemDetails(item, false),
                        "<span>来源：" + escapeHtml(item.moduleTitle || "待办") + " | 完成时间：" + escapeHtml(item.completedAt || "") + "</span>",
                        "</div>",
                        "<div class=\"checklist-actions\">",
                        "<button class=\"action-mini-btn\" type=\"button\" data-history-restore=\"" + escapeHtml(item.id) + "\">恢复</button>",
                        "<button class=\"action-mini-btn danger\" type=\"button\" data-history-delete=\"" + escapeHtml(item.id) + "\">删除记录</button>",
                        "</div>",
                        "</div>"
                    ].join("");
                }).join(""),
                "</div>"
            ].join("") : "<div class=\"checklist-empty\">暂无已完成事件。完成待办后会自动收集到这里。</div>",
            "</details>"
        ].join("");
    }

    function renderDeletedActions(deletedTasks) {
        const items = (deletedTasks || []).slice().sort((left, right) => {
            return String(right.deletedAt || "").localeCompare(String(left.deletedAt || ""));
        });

        return [
            "<details class=\"info-card action-history-card action-deleted-card\">",
            "<summary class=\"action-history-summary\">",
            "<div>",
            "<p class=\"info-kicker\">删除归档</p>",
            "<h3 class=\"info-card-title\">已删除任务</h3>",
            "<p class=\"info-card-copy\">点击展开后可以查看被删除的任务，误删可以恢复，确认无用后也可以永久删除记录。</p>",
            "</div>",
            "<span class=\"info-badge\">" + formatNumber(items.length) + " deleted</span>",
            "</summary>",
            items.length ? [
                "<div class=\"action-history-toolbar\">",
                "<button class=\"action-mini-btn danger\" type=\"button\" data-deleted-clear=\"1\">清空删除归档</button>",
                "</div>",
                "<div class=\"checklist-list action-history-list\">",
                items.map(item => {
                    return [
                        "<div class=\"checklist-item deleted\">",
                        "<span class=\"checklist-box\" aria-hidden=\"true\"></span>",
                        "<div class=\"checklist-copy\">",
                        "<strong>" + escapeHtml(item.title) + "</strong>",
                        item.note ? "<span class=\"checklist-note\">" + escapeHtml(item.note) + "</span>" : "",
                        renderActionItemDetails(item, false),
                        "<span>来源：" + escapeHtml(item.moduleTitle || "待办") + " | 删除时间：" + escapeHtml(item.deletedAt || "") + "</span>",
                        "</div>",
                        "<div class=\"checklist-actions\">",
                        "<button class=\"action-mini-btn\" type=\"button\" data-deleted-restore=\"" + escapeHtml(item.id) + "\">恢复</button>",
                        "<button class=\"action-mini-btn danger\" type=\"button\" data-deleted-delete=\"" + escapeHtml(item.id) + "\">永久删除</button>",
                        "</div>",
                        "</div>"
                    ].join("");
                }).join(""),
                "</div>"
            ].join("") : "<div class=\"checklist-empty\">暂无已删除任务。删除待办后会自动收集到这里，方便后续追溯。</div>",
            "</details>"
        ].join("");
    }

    function renderStoreFootprint(profile) {
        const regions = Array.isArray(profile.storeRegions) ? profile.storeRegions : [];
        if (!profile.storeSummary && !regions.length && !profile.storeNote) {
            return "";
        }

        return [
            "<div class=\"business-store-card\">",
            "<p class=\"business-store-title\">门店网络</p>",
            profile.storeSummary ? "<p class=\"business-store-summary\">" + escapeHtml(profile.storeSummary) + "</p>" : "",
            regions.length ? "<div class=\"business-store-list\">" + regions.map(region => {
                return "<p class=\"business-store-line\">" + escapeHtml(region) + "</p>";
            }).join("") + "</div>" : "",
            profile.storeNote ? "<p class=\"business-store-note\">" + escapeHtml(profile.storeNote) + "</p>" : "",
            "</div>"
        ].join("");
    }

    function renderPopVisual(profile) {
        const visualItems = Array.isArray(profile.popVisualItems) && profile.popVisualItems.length
            ? profile.popVisualItems
            : (profile.popVisualSrc ? [{ src: profile.popVisualSrc, alt: profile.popVisualAlt || "POP display reference" }] : []);
        if (!visualItems.length) {
            return "";
        }

        return [
            "<figure class=\"business-pop-visual\">",
            "<div class=\"business-pop-gallery\">",
            visualItems.map(item => {
                return "<img src=\"" + encodeURI(item.src) + "\" alt=\"" + escapeHtml(item.alt || "POP display reference") + "\" loading=\"lazy\">";
            }).join(""),
            "</div>",
            profile.popVisualNote ? "<figcaption>" + escapeHtml(profile.popVisualNote) + "</figcaption>" : "",
            "</figure>"
        ].join("");
    }

    function renderPopStatusNote(profile) {
        if (!profile.popStatusNote) {
            return "";
        }

        return "<p class=\"business-pop-note\"><strong>POP更新：</strong>" + escapeHtml(profile.popStatusNote) + "</p>";
    }

    function renderRankIndex(index) {
        return "<span class=\"rank-index\">" + String(index) + "</span>";
    }

    function renderMixLevelCell(level, isPopSku) {
        const levelLabel = level === "specific" ? "细分SKU" : "大类SKU";
        return [
            "<div class=\"mix-badge-group\">",
            "<span class=\"mix-badge level\">" + escapeHtml(levelLabel) + "</span>",
            renderMixBadge(isPopSku),
            "</div>"
        ].join("");
    }

    function renderBusinessRankTable(items, popSkuSet) {
        const topItems = (items || []).slice(0, 5);
        if (!topItems.length) {
            return "<div class=\"table-note\">暂无卖出SKU结构记录</div>";
        }
        return [
            "<div class=\"mini-rank-wrap\">",
            "<table class=\"mini-rank-table\">",
            "<thead>",
            "<tr>",
            "<th>排名</th>",
            "<th>SKU</th>",
            "<th>属性</th>",
            "<th>销量占比</th>",
            "<th>销售额占比</th>",
            "</tr>",
            "</thead>",
            "<tbody>",
            topItems.map((item, index) => {
                const qtyShare = item.qtyShare !== null ? percentage(item.qtyShare) : "—";
                const salesShare = item.salesShare !== null ? percentage(item.salesShare) : "—";
                return [
                    "<tr>",
                    "<td>" + renderRankIndex(index + 1) + "</td>",
                    "<td><strong>" + escapeHtml(item.sku) + "</strong></td>",
                    "<td>" + renderMixBadge(popSkuSet.has(item.sku)) + "</td>",
                    "<td>" + qtyShare + "</td>",
                    "<td>" + salesShare + "</td>",
                    "</tr>"
                ].join("");
            }).join(""),
            "</tbody>",
            "</table>",
            "</div>"
        ].join("");
    }

    function renderFullProductMixPanel() {
        if (!els.fullProductMixPanel) {
            return;
        }

        const activeChannel = getChannelConfig(state.activeChannelKey);
        const activeDashboard = state.dashboards[state.activeChannelKey];
        const activeProfile = state.activeChannelKey === "all" ? {} : currentProfile(state.activeChannelKey);
        const startMonth = state.includePriorMix ? CONFIG.legacyMixStart : CONFIG.structureStartMonth;
        const mixes = Object.fromEntries(visibleChannels().map(({key}) => {
            const dashboard = state.dashboards[key];
            return [key, state.includePriorMix ? dashboard.historicalMix() : dashboard.productMixSinceStart];
        }));
        const activeMix = mixes[activeChannel.key];
        const activeItems = activeMix ? activeMix.items : [];
        const activePopSet = new Set(activeProfile.popSkus || []);
        const topMixItems = activeItems.slice(0, 3);
        const topNonPopItem = activeItems.find(item => !activePopSet.has(item.sku));
        const popSoldCount = (activeProfile.popSkus || []).filter(sku => activeItems.some(item => item.sku === sku)).length;

        els.fullProductMixPanel.innerHTML = [
            "<article class=\"info-card\">",
            "<div class=\"info-card-head\">",
            "<div>",
            "<p class=\"info-kicker\">完整结构</p>",
            "<h3 class=\"info-card-title\">完整产品结构</h3>",
            "<p class=\"info-card-copy\">" + startMonth + " 至 " + activeDashboard.latestMonthKey + " · 仅计算商品净销量与净销售额，不含物料和未归属调整。</p>",
            "</div>",
            '<select id="mixRange" aria-label="产品结构统计期间"><option value="ytd">2026 年累计</option>' +
                '<option value="history"' + (state.includePriorMix ? ' selected' : '') + '>自 2025 年 9 月起</option></select>',
            "</div>",
            activeMix && activeChannel.key !== "all" ? [
                "<div class=\"business-metric-grid mix-watch-grid\">",
                renderMixWatchCard("当前渠道", activeChannel.label, "在售门店 " + CONFIG.storeCounts[activeChannel.key] + " 家"),
                renderMixWatchCard("Top SKU", topMixItems.length ? topMixItems.map(item => item.sku).join(" / ") : "暂无", topMixItems.length ? ("Top1 销售额 " + formatCurrency(topMixItems[0].sales)) : ""),
                renderMixWatchCard("非 POP 重点", topNonPopItem ? topNonPopItem.sku : "暂无", topNonPopItem ? ("销售额 " + formatCurrency(topNonPopItem.sales)) : "当前动销型号均有 POP"),
                renderMixWatchCard("POP 覆盖", activeProfile.popSkus && activeProfile.popSkus.length ? (String(popSoldCount) + "/" + String(activeProfile.popSkus.length)) : "暂无 POP", activeMix ? ("统计口径：" + startMonth + " 至 " + activeDashboard.latestMonthKey) : ""),
                "</div>"
            ].join("") : "",
            "<div class=\"mix-accordion\">",
            visibleChannels().map(channel => {
                const dashboard = state.dashboards[channel.key];
                const profile = currentProfile(channel.key);
                const popSkuSet = new Set(profile.popSkus);
                const productMix = mixes[channel.key];
                const rows = productMix.detailedRows;
                const channelLabel = profile.displayName || channel.label;
                const mixMonthCount = productMix.monthKeys.length;
                const mixStoreMonthlyQty = storeMonthlyMetric(productMix.totalQty, channel.key, mixMonthCount);
                const mixStoreMonthlySales = storeMonthlyMetric(productMix.totalSales, channel.key, mixMonthCount);
                const openAttr = state.activeChannelKey === channel.key ? " open" : "";

                if (!rows.length) {
                    return [
                        "<details class=\"mix-accordion-item\"" + openAttr + " style=\"" + channelStyle(channel) + "\">",
                        "<summary class=\"mix-accordion-summary\">",
                        "<div class=\"mix-accordion-title\"><strong>" + escapeHtml(channelLabel) + "</strong><span class=\"channel-chip\">NATM</span></div>",
                        "<div class=\"mix-accordion-meta\"><span>暂无进货记录</span></div>",
                        "</summary>",
                        "</details>"
                    ].join("");
                }

                return [
                    "<details class=\"mix-accordion-item\"" + openAttr + " style=\"" + channelStyle(channel) + "\">",
                    "<summary class=\"mix-accordion-summary\">",
                    "<div class=\"mix-accordion-title\"><strong>" + escapeHtml(channelLabel) + "</strong><span class=\"channel-chip\">NATM</span></div>",
                    "<div class=\"mix-accordion-meta\"><span>总销量 " + formatNumber(productMix.totalQty) + "</span><span>总销售额 " + formatCurrency(productMix.totalSales) + "</span><span>单店单月销量 " + formatNumber(mixStoreMonthlyQty, 1) + "</span><span>单店单月销售额 " + formatCurrency(mixStoreMonthlySales, 1) + "</span><span>大类 SKU " + formatNumber(productMix.items.length) + "</span></div>",
                    "</summary>",
                    "<div class=\"mix-accordion-body\">",
                    "<div class=\"table-wrap\">",
                    "<table class=\"full-mix-table\">",
                    "<thead>",
                    "<tr>",
                    "<th>排名</th>",
                    "<th>SKU</th>",
                    "<th>记录层级</th>",
                    "<th>MSRP</th>",
                    "<th>PO Price</th>",
                    channel.key === "nfm" ? "<th>Net cost</th>" : "",
                    "<th>销量</th>",
                    "<th>销量占比</th>",
                    "<th>销售额</th>",
                    "<th>单店单月销量</th>",
                    "<th>单店单月销售额</th>",
                    "<th>销售额占比</th>",
                    "</tr>",
                    "</thead>",
                    "<tbody>",
                    rows.map(row => {
                        const qtyShare = row.qtyShare !== null ? percentage(row.qtyShare) : "—";
                        const salesShare = row.salesShare !== null ? percentage(row.salesShare) : "—";
                        const isPopSku = popSkuSet.has(row.baseSku || row.sku);
                        const hasSpecificRows = row.level === "base" && row.specificItems && row.specificItems.length;
                        const isExpanded = row.level === "base" ? isMixBaseExpanded(channel.key, row.baseSku) : false;
                        const isHidden = row.level === "specific" && !isMixBaseExpanded(channel.key, row.baseSku);
                        const rowClass = row.level === "specific" ? "mix-detail-row" : "mix-base-row";
                        const pricing = lookupProductPrice(channel.key, row);
                        const rowStoreMonthlyQty = storeMonthlyMetric(row.qty, channel.key, mixMonthCount);
                        const rowStoreMonthlySales = storeMonthlyMetric(row.sales, channel.key, mixMonthCount);
                        const skuCell = row.level === "specific"
                            ? "<span class=\"mix-sku-sub\">" + escapeHtml(row.sku) + "</span>"
                            : [
                                "<div class=\"mix-base-sku-wrap\">",
                                hasSpecificRows
                                    ? "<button class=\"mix-toggle-btn\" type=\"button\" aria-expanded=\"" + isExpanded + "\" data-mix-channel=\"" + escapeHtml(channel.key) + "\" data-mix-base=\"" + escapeHtml(row.baseSku) + "\">" + (isExpanded ? "收起" : "展开") + "</button>"
                                    : "",
                                "<strong>" + escapeHtml(row.sku) + "</strong>",
                                "</div>"
                            ].join("");
                        return [
                            "<tr class=\"" + rowClass + (isHidden ? " is-hidden" : "") + "\">",
                            "<td>" + (row.level === "base" ? renderRankIndex(row.rank) : "") + "</td>",
                            "<td>" + skuCell + "</td>",
                            "<td>" + renderMixLevelCell(row.level, isPopSku) + "</td>",
                            "<td>" + formatProductPrice(pricing.msrp) + "</td>",
                            "<td>" + formatProductPrice(pricing.po) + "</td>",
                            channel.key === "nfm" ? "<td>" + formatProductPrice(pricing.net) + "</td>" : "",
                            "<td>" + formatNumber(row.qty) + "</td>",
                            "<td>" + qtyShare + "</td>",
                            "<td>" + formatCurrency(row.sales) + "</td>",
                            "<td>" + formatNumber(rowStoreMonthlyQty, 1) + "</td>",
                            "<td>" + formatCurrency(rowStoreMonthlySales, 1) + "</td>",
                            "<td>" + salesShare + "</td>",
                            "</tr>"
                        ].join("");
                    }).join(""),
                    "</tbody>",
                    "</table>",
                    "</div>",
                    "</div>",
                    "</details>"
                ].join("");
            }).join(""),
            "</div>",
            "</article>"
        ].join("");
    }

    function renderInfoRow(row) {
        const channel = row.channelKey ? getChannelConfig(row.channelKey) : null;
        return [
            "<div class=\"note-row\"" + (channel ? " style=\"" + channelStyle(channel) + "\"" : "") + ">",
            "<div class=\"note-row-head\">",
            channel ? "<span class=\"profile-tag\">" + escapeHtml(channel.label) + "</span>" : "",
            row.title ? "<strong>" + escapeHtml(row.title) + "</strong>" : "",
            "</div>",
            row.metrics && row.metrics.length ? [
                "<div class=\"note-stat-grid\">",
                row.metrics.map(metric => {
                    return [
                        "<div class=\"note-stat\">",
                        "<span>" + escapeHtml(metric.label) + "</span>",
                        "<strong>" + escapeHtml(metric.value) + "</strong>",
                        "</div>"
                    ].join("");
                }).join(""),
                "</div>"
            ].join("") : "",
            row.text ? "<p class=\"note-row-copy\">" + escapeHtml(row.text) + "</p>" : "",
            row.meta ? "<p class=\"note-row-meta\">" + escapeHtml(row.meta) + "</p>" : "",
            "</div>"
        ].join("");
    }

    function renderInfoCard(module) {
        const badge = module.badge || (module.rows && module.rows.length ? "已更新" : "待补充");
        return [
            "<article class=\"info-card" + (module.wide ? " info-card-wide" : "") + "\">",
            "<div class=\"info-card-head\">",
            "<div>",
            module.kicker ? "<p class=\"info-kicker\">" + escapeHtml(module.kicker) + "</p>" : "",
            "<h3 class=\"info-card-title\">" + escapeHtml(module.title) + "</h3>",
            module.description ? "<p class=\"info-card-copy\">" + escapeHtml(module.description) + "</p>" : "",
            "</div>",
            "<span class=\"info-badge\">" + escapeHtml(badge) + "</span>",
            "</div>",
            module.rows && module.rows.length ? [
                "<div class=\"info-row-list\">",
                module.rows.map(renderInfoRow).join(""),
                "</div>"
            ].join("") : "<p class=\"placeholder-copy\">" + escapeHtml(module.body || "暂时空着") + "</p>",
            module.footnote ? "<p class=\"info-footnote\">" + escapeHtml(module.footnote) + "</p>" : "",
            "</article>"
        ].join("");
    }

    function buildDefaultRequestPlan() {
        return {
            version: 1,
            rows: [
                {
                    id: "sample-request-openfit-air-2",
                    product: "OpenFit Air 2",
                    launchTime: "待确认",
                    bulkRequest: "待确认",
                    bulkQty: "待补充",
                    bulkArrival: "待补充",
                    sampleQty: "已提需",
                    requestArrival: "待确认",
                    sampleDeliveryTime: "待安排"
                },
                {
                    id: "sample-request-openrun-air-2",
                    product: "OpenRun Air 2",
                    launchTime: "待确认",
                    bulkRequest: "已提需（小型CE店）",
                    bulkQty: "待补充",
                    bulkArrival: "待补充",
                    sampleQty: "待补充",
                    requestArrival: "待确认",
                    sampleDeliveryTime: "待安排"
                },
                {
                    id: "sample-request-opendots-2",
                    product: "OpenDots 2",
                    launchTime: "6月",
                    bulkRequest: "待确认",
                    bulkQty: "待补充",
                    bulkArrival: "待补充",
                    sampleQty: "已有样品",
                    requestArrival: "Kevin保管",
                    sampleDeliveryTime: "待交接"
                }
            ]
        };
    }

    function normalizeRequestRow(row) {
        const source = row || {};
        return {
            id: source.id || createActionId("sample-request"),
            product: source.product || source.title || "",
            launchTime: source.launchTime || "",
            bulkRequest: source.bulkRequest || "",
            bulkQty: source.bulkQty || "",
            bulkArrival: source.bulkArrival || "",
            sampleQty: source.sampleQty || "",
            requestArrival: source.requestArrival || "",
            sampleDeliveryTime: source.sampleDeliveryTime || ""
        };
    }

    function normalizeRequestPlan(savedPlan) {
        const defaultPlan = buildDefaultRequestPlan();
        const savedRows = Array.isArray(savedPlan && savedPlan.rows) ? savedPlan.rows : null;
        return {
            version: 1,
            rows: (savedRows || defaultPlan.rows).map(normalizeRequestRow)
        };
    }

    function ensureRequestPlan() {
        if (state.requestPlan) {
            return state.requestPlan;
        }

        try {
            const saved = JSON.parse(window.localStorage.getItem(REQUEST_PLAN_STORAGE_KEY) || "null");
            state.requestPlan = normalizeRequestPlan(saved);
        } catch (error) {
            console.warn("Failed to read NATM sample request table storage", error);
            reportStorageError();
            state.requestPlan = buildDefaultRequestPlan();
        }

        return state.requestPlan;
    }

    function saveRequestPlan() {
        if (!state.requestPlan) {
            return;
        }
        try {
            window.localStorage.setItem(REQUEST_PLAN_STORAGE_KEY, JSON.stringify(state.requestPlan));
        } catch (error) {
            console.warn("Failed to save NATM sample request table storage", error);
            reportStorageError();
        }
    }

    function findRequestRow(rowId) {
        const plan = ensureRequestPlan();
        const index = plan.rows.findIndex(row => row.id === rowId);
        return {
            row: index >= 0 ? plan.rows[index] : null,
            index: index
        };
    }

    function renderTableActions(id, editAttr, deleteAttr) {
        return [
            "<div class=\"table-action-group\">",
            "<button class=\"action-mini-btn\" type=\"button\" " + editAttr + "=\"" + escapeHtml(id) + "\">编辑</button>",
            "<button class=\"action-mini-btn danger\" type=\"button\" " + deleteAttr + "=\"" + escapeHtml(id) + "\">删除</button>",
            "</div>"
        ].join("");
    }

    function renderRequestPlanCard() {
        const plan = ensureRequestPlan();
        return [
            "<article class=\"info-card info-card-wide editable-table-card sample-request-card\">",
            "<div class=\"info-card-head\">",
            "<div>",
            "<p class=\"info-kicker\">NATM整体</p>",
            "<h3 class=\"info-card-title\">样品样机提需计划</h3>",
            "<p class=\"info-card-copy\">按产品管理上市、大货提需、样机提需和送样时间，后续可直接新增、编辑、删除。</p>",
            "</div>",
            "<button class=\"action-mini-btn primary\" type=\"button\" data-request-add=\"1\">新增</button>",
            "</div>",
            "<div class=\"table-wrap editable-table-wrap\">",
            "<table class=\"compact-table editable-table\">",
            "<thead><tr><th>产品</th><th>上市时间</th><th>大货提需</th><th>大货提需数量</th><th>大货提需抵达时间</th><th>样机提需数量</th><th>提需抵达时间</th><th>送样时间</th><th>操作</th></tr></thead>",
            "<tbody>",
            plan.rows.length ? plan.rows.map(row => {
                return [
                    "<tr>",
                    "<td><strong>" + escapeHtml(row.product) + "</strong></td>",
                    "<td>" + escapeHtml(row.launchTime || "—") + "</td>",
                    "<td>" + escapeHtml(row.bulkRequest || "—") + "</td>",
                    "<td>" + escapeHtml(row.bulkQty || "—") + "</td>",
                    "<td>" + escapeHtml(row.bulkArrival || "—") + "</td>",
                    "<td>" + escapeHtml(row.sampleQty || "—") + "</td>",
                    "<td>" + escapeHtml(row.requestArrival || "—") + "</td>",
                    "<td>" + escapeHtml(row.sampleDeliveryTime || "—") + "</td>",
                    "<td>" + renderTableActions(row.id, "data-request-edit", "data-request-delete") + "</td>",
                    "</tr>"
                ].join("");
            }).join("") : "<tr><td colspan=\"9\">暂无记录</td></tr>",
            "</tbody>",
            "</table>",
            "</div>",
            "</article>"
        ].join("");
    }

    function openRequestPlanEditor(rowId) {
        if (!els.requestPlanEditor || !els.requestPlanEditorForm || !els.requestProductInput) {
            return;
        }
        const result = rowId ? findRequestRow(rowId) : { row: null };
        if (rowId && !result.row) {
            return;
        }
        const row = normalizeRequestRow(result.row || {});
        els.requestPlanEditor.dataset.rowId = rowId || "";
        if (els.requestPlanEditorHeading) {
            els.requestPlanEditorHeading.textContent = rowId ? "编辑样品样机提需" : "新增样品样机提需";
        }
        els.requestProductInput.value = row.product || "";
        els.requestLaunchTimeInput.value = row.launchTime || "";
        els.requestBulkRequestInput.value = row.bulkRequest || "";
        els.requestBulkQtyInput.value = row.bulkQty || "";
        els.requestBulkArrivalInput.value = row.bulkArrival || "";
        els.requestSampleQtyInput.value = row.sampleQty || "";
        els.requestArrivalInput.value = row.requestArrival || "";
        els.requestSampleDeliveryInput.value = row.sampleDeliveryTime || "";
        els.requestPlanEditor.hidden = false;
        els.requestPlanEditor.setAttribute("aria-hidden", "false");
        document.body.classList.add("modal-open");
        window.setTimeout(() => els.requestProductInput.focus(), 0);
    }

    function closeRequestPlanEditor() {
        if (!els.requestPlanEditor) {
            return;
        }
        els.requestPlanEditor.hidden = true;
        els.requestPlanEditor.setAttribute("aria-hidden", "true");
        document.body.classList.remove("modal-open");
    }

    function readRequestPlanEditorFields() {
        const product = els.requestProductInput ? els.requestProductInput.value.trim() : "";
        if (!product) {
            window.alert("产品不能为空。");
            els.requestProductInput.focus();
            return null;
        }
        return {
            product: product,
            launchTime: els.requestLaunchTimeInput ? els.requestLaunchTimeInput.value.trim() : "",
            bulkRequest: els.requestBulkRequestInput ? els.requestBulkRequestInput.value.trim() : "",
            bulkQty: els.requestBulkQtyInput ? els.requestBulkQtyInput.value.trim() : "",
            bulkArrival: els.requestBulkArrivalInput ? els.requestBulkArrivalInput.value.trim() : "",
            sampleQty: els.requestSampleQtyInput ? els.requestSampleQtyInput.value.trim() : "",
            requestArrival: els.requestArrivalInput ? els.requestArrivalInput.value.trim() : "",
            sampleDeliveryTime: els.requestSampleDeliveryInput ? els.requestSampleDeliveryInput.value.trim() : ""
        };
    }

    function submitRequestPlanEditorForm(event) {
        event.preventDefault();
        const fields = readRequestPlanEditorFields();
        if (!fields) {
            return;
        }
        const plan = ensureRequestPlan();
        const rowId = els.requestPlanEditor ? els.requestPlanEditor.dataset.rowId : "";
        if (rowId) {
            const result = findRequestRow(rowId);
            if (result.index >= 0) {
                plan.rows[result.index] = normalizeRequestRow(Object.assign({}, result.row, fields, { id: rowId }));
            }
        } else {
            plan.rows.push(normalizeRequestRow(Object.assign({ id: createActionId("sample-request") }, fields)));
        }
        saveRequestPlan();
        renderBusinessSupportGrid();
        closeRequestPlanEditor();
    }

    function deleteRequestPlanRow(rowId) {
        const plan = ensureRequestPlan();
        const result = findRequestRow(rowId);
        if (result.index < 0) {
            return;
        }
        if (!window.confirm("确认删除这条样品样机提需吗？")) {
            return;
        }
        plan.rows.splice(result.index, 1);
        saveRequestPlan();
        renderBusinessSupportGrid();
    }

    function buildDefaultPopPlan() {
        return {
            version: 1,
            currentCombos: [
                { id: "pop-combo-nfm", channel: "NFM", popFormat: "120cm", products: "E320, T921, S803, S710, S820, S821" },
                { id: "pop-combo-rcw", channel: "RCW", popFormat: "单独 standard POP，5*30cm", products: "S820, S821, T921, E320, S710" },
                { id: "pop-combo-bsm", channel: "BSM", popFormat: "120cm", products: "E320, T921, S803, S710, S820, S821, OpenComm2" }
            ],
            updates: [
                { id: "pop-update-e310", oldSku: "NFM / RCW / BSM · E310", newSku: "E320（OpenDots 2）", requestTime: "6/4", needUpdateTime: "6/4", updatedTime: "待确认" },
                { id: "pop-update-t920", oldSku: "NFM / RCW / BSM · T920", newSku: "T921", requestTime: "6/4", needUpdateTime: "6/4", updatedTime: "NFM / BSM 4月已上 T921" },
                { id: "pop-update-s803", oldSku: "NFM / BSM · S803", newSku: "NCE（OpenRun 2）", requestTime: "八月底计划", needUpdateTime: "八月底", updatedTime: "待更新" }
            ]
        };
    }

    function normalizePopCombo(row) {
        const source = row || {};
        return {
            id: source.id || createActionId("pop-combo"),
            channel: source.channel || "",
            popFormat: source.popFormat || "",
            products: source.products || ""
        };
    }

    function normalizePopUpdate(row) {
        const source = row || {};
        // Older saved rows put the channel list before the SKU, e.g. "NFM / BSM · S803".
        const legacy = !source.channel && String(source.oldSku || "").match(/^((?:NFM|RCW|Abt|BSM)(?:\s*\/\s*(?:NFM|RCW|Abt|BSM))*)\s*·\s*(.+)$/i);
        return {
            id: source.id || createActionId("pop-update"),
            channel: source.channel || (legacy ? legacy[1] : ""),
            oldSku: legacy ? legacy[2] : source.oldSku || "",
            newSku: source.newSku || "",
            requestTime: source.requestTime || "",
            needUpdateTime: source.needUpdateTime || "",
            updatedTime: source.updatedTime || ""
        };
    }

    function normalizePopPlan(savedPlan) {
        const defaultPlan = buildDefaultPopPlan();
        return {
            version: 1,
            currentCombos: Array.isArray(savedPlan && savedPlan.currentCombos) ? savedPlan.currentCombos.map(normalizePopCombo) : defaultPlan.currentCombos.map(normalizePopCombo),
            updates: Array.isArray(savedPlan && savedPlan.updates) ? savedPlan.updates.map(normalizePopUpdate) : defaultPlan.updates.map(normalizePopUpdate)
        };
    }

    function ensurePopPlan() {
        if (state.popPlan) {
            return state.popPlan;
        }
        try {
            const saved = JSON.parse(window.localStorage.getItem(POP_PLAN_STORAGE_KEY) || "null");
            state.popPlan = normalizePopPlan(saved);
        } catch (error) {
            console.warn("Failed to read NATM POP plan storage", error);
            reportStorageError();
            state.popPlan = normalizePopPlan(null);
        }
        return state.popPlan;
    }

    function savePopPlan() {
        if (!state.popPlan) {
            return;
        }
        try {
            window.localStorage.setItem(POP_PLAN_STORAGE_KEY, JSON.stringify(state.popPlan));
        } catch (error) {
            console.warn("Failed to save NATM POP plan storage", error);
            reportStorageError();
        }
    }

    function findPopRow(type, rowId) {
        const plan = ensurePopPlan();
        const rows = type === "combo" ? plan.currentCombos : plan.updates;
        const index = rows.findIndex(row => row.id === rowId);
        return { rows: rows, row: index >= 0 ? rows[index] : null, index: index };
    }

    function renderLaunchTimelinePanel() {
        const rows = [
            { time: "6月", line: "耳夹线", title: "OpenDots 2（being）", text: "定价预计 $199，OpenDots 同步退市。", highlight: "GTM重点" },
            { time: "8月上旬", line: "耳夹线", title: "OpenDots Air（looking）", text: "定价预计 $129；GTM 正在争取 6 月和 OpenDots 2 一起上市。", highlight: "争取提前" },
            { time: "8月下旬", line: "骨导线", title: "OpenRun 2（NCE）", text: "GTM 正在争取提前到 6 月发布；当前优先方案 B：OpenRun 降价到 $99，OpenRun 2 定价 $129。", highlight: "价格方案B" }
        ];
        return [
            "<article class=\"info-card launch-timeline-card\">",
            "<div class=\"info-card-head\">",
            "<div>",
            "<p class=\"info-kicker\">产品结构</p>",
            "<h3 class=\"info-card-title\">产品结构上市更新计划</h3>",
            "<p class=\"info-card-copy\">把上市时间拉成时间线，优先看关键时间点，再对齐 POP / 样机 / 大货提需节奏。</p>",
            "</div>",
            "<span class=\"info-badge\">Timeline</span>",
            "</div>",
            "<div class=\"launch-timeline\">",
            rows.map(row => {
                return [
                    "<div class=\"launch-timeline-item\">",
                    "<div class=\"launch-time-block\"><span>" + escapeHtml(row.time) + "</span><strong>" + escapeHtml(row.line) + "</strong></div>",
                    "<div class=\"launch-timeline-copy\">",
                    "<span class=\"launch-highlight\">" + escapeHtml(row.highlight) + "</span>",
                    "<h4>" + escapeHtml(row.title) + "</h4>",
                    "<p>" + escapeHtml(row.text) + "</p>",
                    "</div>",
                    "</div>"
                ].join("");
            }).join(""),
            "</div>",
            "</article>"
        ].join("");
    }

    function popMatchesChannel(label, key) {
        if (key === "all") return true;
        const value = String(label || "").trim().toLowerCase();
        return ["", "all", "natm", "全部", "全渠道", "通用"].includes(value) ||
            value.split(/[\s/,，、;；&+]+/).includes(key);
    }

    function renderPopPlanPanel() {
        if (!els.popPlanPanel) {
            return;
        }
        const plan = ensurePopPlan();
        const standalone = route().page === "popUpdates";
        const target = byId(standalone ? "popUpdates" : "launchAndPop");
        if (els.popPlanPanel.parentElement !== target) target.append(els.popPlanPanel);
        const key = standalone ? state.activeChannelKey : "all";
        byId("bsmPopVisit").hidden = !standalone || (key !== "all" && key !== "bsm");
        const matches = row => popMatchesChannel(row.channel, key);
        const combos = plan.currentCombos.filter(matches);
        const updates = plan.updates.filter(matches);
        els.popPlanPanel.innerHTML = [
            "<article class=\"info-card info-card-wide editable-table-card pop-plan-card\">",
            "<div class=\"info-card-head\">",
            "<div>",
            "<p class=\"info-kicker\">POP 更新</p>",
            "<h3 class=\"info-card-title\">POP 陈列与更新</h3>",
            "<p class=\"info-card-copy\">拆成 POP 当前产品组合与下一步更新计划，两张表都可以直接新增、编辑、删除。</p>",
            "</div>",
            "<span class=\"info-badge\">POP Table</span>",
            "</div>",
            "<div class=\"editable-table-section\">",
            "<div class=\"editable-table-head\"><div><h4>POP当前产品组合</h4><p>记录每个渠道当前 POP 尺寸/形式与在 POP 上展示的产品组合。</p></div><button class=\"action-mini-btn primary\" type=\"button\" data-pop-add=\"combo\">新增</button></div>",
            "<div class=\"table-wrap editable-table-wrap\">",
            "<table class=\"compact-table editable-table\">",
            "<thead><tr><th>渠道</th><th>POP形式/尺寸</th><th>POP当前产品组合</th><th>操作</th></tr></thead>",
            "<tbody>",
            combos.length ? combos.map(row => {
                return [
                    "<tr>",
                    "<td><strong>" + escapeHtml(row.channel) + "</strong></td>",
                    "<td>" + escapeHtml(row.popFormat || "—") + "</td>",
                    "<td>" + escapeHtml(row.products || "—") + "</td>",
                    "<td>" + renderTableActions(row.id, "data-pop-edit-combo", "data-pop-delete-combo") + "</td>",
                    "</tr>"
                ].join("");
            }).join("") : "<tr><td colspan=\"4\">暂无记录</td></tr>",
            "</tbody>",
            "</table>",
            "</div>",
            "</div>",
            "<div class=\"editable-table-section\">",
            "<div class=\"editable-table-head\"><div><h4>POP下一步更新计划</h4><p>按 SKU 记录提需时间、需更新时间和实际更新时间。</p></div><button class=\"action-mini-btn primary\" type=\"button\" data-pop-add=\"update\">新增</button></div>",
            "<div class=\"table-wrap editable-table-wrap\">",
            "<table class=\"compact-table editable-table\">",
            "<thead><tr><th>渠道</th><th>原SKU</th><th>新SKU</th><th>提需时间</th><th>需更新时间</th><th>已更新时间</th><th>操作</th></tr></thead>",
            "<tbody>",
            updates.length ? updates.map(row => {
                return [
                    "<tr>",
                    "<td><strong>" + escapeHtml(row.channel || "通用") + "</strong></td>",
                    "<td><strong>" + escapeHtml(row.oldSku) + "</strong></td>",
                    "<td>" + escapeHtml(row.newSku || "—") + "</td>",
                    "<td>" + escapeHtml(row.requestTime || "—") + "</td>",
                    "<td>" + escapeHtml(row.needUpdateTime || "—") + "</td>",
                    "<td>" + escapeHtml(row.updatedTime || "—") + "</td>",
                    "<td>" + renderTableActions(row.id, "data-pop-edit-update", "data-pop-delete-update") + "</td>",
                    "</tr>"
                ].join("");
            }).join("") : "<tr><td colspan=\"7\">暂无记录</td></tr>",
            "</tbody>",
            "</table>",
            "</div>",
            "</div>",
            '<p class="table-note">与「上市与提需」共用记录，修改保存在当前浏览器。多渠道计划按整条记录编辑和删除。</p>',
            "</article>"
        ].join("");
    }

    function openPopPlanEditor(type, rowId) {
        if (!els.popPlanEditor || !els.popPlanEditorForm || !els.popPlanTypeInput) {
            return;
        }
        const result = rowId ? findPopRow(type, rowId) : { row: null };
        if (rowId && !result.row) {
            return;
        }
        const isCombo = type === "combo";
        const combo = normalizePopCombo(result.row || {});
        const update = normalizePopUpdate(result.row || {});
        els.popPlanEditor.dataset.type = type;
        els.popPlanEditor.dataset.rowId = rowId || "";
        if (els.popPlanEditorHeading) {
            els.popPlanEditorHeading.textContent = rowId ? "编辑 POP 内容" : "新增 POP 内容";
        }
        els.popPlanTypeInput.value = type;
        const defaultChannel = route().page === "popUpdates" && state.activeChannelKey !== "all"
            ? getChannelConfig(state.activeChannelKey).label : "";
        els.popPlanChannelInput.value = rowId ? (isCombo ? combo.channel : update.channel) : defaultChannel;
        els.popPlanFormatInput.value = combo.popFormat || "";
        els.popPlanProductsInput.value = combo.products || "";
        els.popPlanOldSkuInput.value = update.oldSku || "";
        els.popPlanNewSkuInput.value = update.newSku || "";
        els.popPlanRequestTimeInput.value = update.requestTime || "";
        els.popPlanNeedUpdateTimeInput.value = update.needUpdateTime || "";
        els.popPlanUpdatedTimeInput.value = update.updatedTime || "";
        if (els.popPlanEditor) {
            els.popPlanEditor.classList.toggle("is-combo", isCombo);
            els.popPlanEditor.classList.toggle("is-update", !isCombo);
        }
        els.popPlanEditor.hidden = false;
        els.popPlanEditor.setAttribute("aria-hidden", "false");
        document.body.classList.add("modal-open");
        window.setTimeout(() => (isCombo ? els.popPlanChannelInput : els.popPlanOldSkuInput).focus(), 0);
    }

    function closePopPlanEditor() {
        if (!els.popPlanEditor) {
            return;
        }
        els.popPlanEditor.hidden = true;
        els.popPlanEditor.setAttribute("aria-hidden", "true");
        document.body.classList.remove("modal-open");
    }

    function readPopPlanEditorFields() {
        const type = els.popPlanTypeInput ? els.popPlanTypeInput.value : "combo";
        const channel = els.popPlanChannelInput.value.trim();
        if (type === "combo") {
            if (!channel) {
                window.alert("渠道不能为空。");
                els.popPlanChannelInput.focus();
                return null;
            }
            return {
                type: "combo",
                row: {
                    channel: channel,
                    popFormat: els.popPlanFormatInput ? els.popPlanFormatInput.value.trim() : "",
                    products: els.popPlanProductsInput ? els.popPlanProductsInput.value.trim() : ""
                }
            };
        }
        const oldSku = els.popPlanOldSkuInput ? els.popPlanOldSkuInput.value.trim() : "";
        if (!oldSku) {
            window.alert("原SKU不能为空。");
            els.popPlanOldSkuInput.focus();
            return null;
        }
        return {
            type: "update",
            row: {
                channel,
                oldSku: oldSku,
                newSku: els.popPlanNewSkuInput ? els.popPlanNewSkuInput.value.trim() : "",
                requestTime: els.popPlanRequestTimeInput ? els.popPlanRequestTimeInput.value.trim() : "",
                needUpdateTime: els.popPlanNeedUpdateTimeInput ? els.popPlanNeedUpdateTimeInput.value.trim() : "",
                updatedTime: els.popPlanUpdatedTimeInput ? els.popPlanUpdatedTimeInput.value.trim() : ""
            }
        };
    }

    function submitPopPlanEditorForm(event) {
        event.preventDefault();
        const fields = readPopPlanEditorFields();
        if (!fields) {
            return;
        }
        const plan = ensurePopPlan();
        const originalType = els.popPlanEditor ? els.popPlanEditor.dataset.type : fields.type;
        const rowId = els.popPlanEditor ? els.popPlanEditor.dataset.rowId : "";
        if (rowId) {
            const original = findPopRow(originalType, rowId);
            if (original.index >= 0) {
                original.rows.splice(original.index, 1);
            }
        }
        if (fields.type === "combo") {
            plan.currentCombos.push(normalizePopCombo(Object.assign({ id: rowId || createActionId("pop-combo") }, fields.row)));
        } else {
            plan.updates.push(normalizePopUpdate(Object.assign({ id: rowId || createActionId("pop-update") }, fields.row)));
        }
        savePopPlan();
        renderPopPlanPanel();
        closePopPlanEditor();
    }

    function deletePopPlanRow(type, rowId) {
        const result = findPopRow(type, rowId);
        if (result.index < 0) {
            return;
        }
        if (!window.confirm("确认删除这条 POP 记录吗？")) {
            return;
        }
        result.rows.splice(result.index, 1);
        savePopPlan();
        renderPopPlanPanel();
    }

    function renderLaunchPlanPanel() {
        if (els.launchPlanPanel) {
            els.launchPlanPanel.innerHTML = renderLaunchTimelinePanel();
        }
    }

    function renderBusinessSupportGrid() {
        if (!els.businessSupportGrid) {
            return;
        }
        els.businessSupportGrid.innerHTML = renderRequestPlanCard();
    }

    function renderTopActionGrid() {
        if (!els.topActionGrid) {
            return;
        }
        const board = ensureActionBoard();
        byId("taskCount").textContent = visibleTodos().length;
        els.topActionGrid.innerHTML = [
            board.modules.map(renderChecklistCard).join(""),
            renderActionHistory(board.history.filter(row => matchesChannel(row.channel))),
            renderDeletedActions(board.deletedTasks.filter(row => matchesChannel(row.channel)))
        ].join("");
    }

    function addActionItem(moduleId) {
        const module = findActionModule(moduleId);
        if (!module) {
            return;
        }
        if (openActionEditor(moduleId)) {
            return;
        }
        const fields = promptActionFields({ title: "", note: "", meta: "" }, module);
        if (!fields) {
            return;
        }
        module.rows.push(normalizeActionItem(Object.assign({ id: createActionId("task") }, fields), { isTodo: isTodoActionModule(module) }));
        saveActionBoard();
        renderTopActionGrid();
    }

    function editActionItem(moduleId, itemId) {
        const result = findActionItem(moduleId, itemId);
        if (!result.item) {
            return;
        }
        if (openActionEditor(moduleId, itemId)) {
            return;
        }
        const fields = promptActionFields(result.item, result.module);
        if (!fields) {
            return;
        }
        Object.assign(result.item, normalizeActionItem(Object.assign({}, result.item, fields), { isTodo: isTodoActionModule(result.module) }));
        saveActionBoard();
        renderTopActionGrid();
    }

    function deleteActionItem(moduleId, itemId) {
        const result = findActionItem(moduleId, itemId);
        if (!result.module || result.index < 0) {
            return;
        }
        if (!window.confirm("确认把这条任务移入删除归档吗？")) {
            return;
        }
        const item = normalizeActionItem(result.module.rows.splice(result.index, 1)[0], { isTodo: isTodoActionModule(result.module) });
        updateDeletedActionId(itemId, true);
        ensureActionBoard().deletedTasks.unshift({
            id: createActionId("deleted"),
            sourceTaskId: item.id,
            moduleId: result.module.id,
            moduleTitle: result.module.title,
            title: item.title,
            note: item.note || "",
            meta: item.meta || "",
            channel: item.channel || "",
            status: item.status || "",
            priority: item.priority || "",
            deletedAt: new Date().toLocaleString("zh-CN")
        });
        saveActionBoard();
        renderTopActionGrid();
    }

    function completeActionItem(moduleId, itemId) {
        const result = findActionItem(moduleId, itemId);
        if (!result.module || !result.item || result.index < 0) {
            return;
        }
        const item = normalizeActionItem(result.item, { isTodo: isTodoActionModule(result.module) });
        result.module.rows.splice(result.index, 1);
        updateDeletedActionId(itemId, true);
        ensureActionBoard().history.unshift({
            id: createActionId("done"),
            sourceTaskId: item.id,
            moduleId: result.module.id,
            moduleTitle: result.module.title,
            title: item.title,
            note: item.note || "",
            meta: item.meta || "",
            channel: item.channel || "",
            status: item.status || "",
            priority: item.priority || "",
            completedAt: new Date().toLocaleString("zh-CN")
        });
        saveActionBoard();
        renderTopActionGrid();
    }

    function restoreHistoryItem(historyId) {
        const board = ensureActionBoard();
        const index = board.history.findIndex(item => item.id === historyId);
        if (index < 0) {
            return;
        }
        const historyItem = board.history.splice(index, 1)[0];
        const module = findActionModule(historyItem.moduleId) || board.modules[1] || board.modules[0];
        if (!module) {
            return;
        }
        const restoredId = historyItem.sourceTaskId || createActionId("task");
        updateDeletedActionId(restoredId, false);
        module.rows.push({
            id: restoredId,
            title: historyItem.title,
            note: historyItem.note || "",
            meta: historyItem.meta || "",
            channel: historyItem.channel || "",
            status: historyItem.status || "",
            priority: historyItem.priority || ""
        });
        saveActionBoard();
        renderTopActionGrid();
    }

    function deleteHistoryItem(historyId) {
        const board = ensureActionBoard();
        const index = board.history.findIndex(item => item.id === historyId);
        if (index < 0) {
            return;
        }
        if (!window.confirm("确认删除这条完成记录吗？")) {
            return;
        }
        const historyItem = board.history.splice(index, 1)[0];
        if (historyItem && historyItem.sourceTaskId) {
            updateDeletedActionId(historyItem.sourceTaskId, true);
        }
        saveActionBoard();
        renderTopActionGrid();
    }

    function clearActionHistory() {
        const board = ensureActionBoard();
        if (!board.history.length || !window.confirm("确认清空当前筛选下的历史完成事件吗？")) {
            return;
        }
        board.history.filter(row => matchesChannel(row.channel)).forEach(item => {
            if (item.sourceTaskId) {
                updateDeletedActionId(item.sourceTaskId, true);
            }
        });
        board.history = board.history.filter(row => !matchesChannel(row.channel));
        saveActionBoard();
        renderTopActionGrid();
    }

    function restoreDeletedItem(deletedId) {
        const board = ensureActionBoard();
        board.deletedTasks = Array.isArray(board.deletedTasks) ? board.deletedTasks : [];
        const index = board.deletedTasks.findIndex(item => item.id === deletedId);
        if (index < 0) {
            return;
        }
        const deletedItem = board.deletedTasks.splice(index, 1)[0];
        const module = findActionModule(deletedItem.moduleId) || board.modules[1] || board.modules[0];
        if (!module) {
            return;
        }
        const restoredId = deletedItem.sourceTaskId || createActionId("task");
        updateDeletedActionId(restoredId, false);
        module.rows.push({
            id: restoredId,
            title: deletedItem.title,
            note: deletedItem.note || "",
            meta: deletedItem.meta || "",
            channel: deletedItem.channel || "",
            status: deletedItem.status || "",
            priority: deletedItem.priority || ""
        });
        saveActionBoard();
        renderTopActionGrid();
    }

    function deleteDeletedItem(deletedId) {
        const board = ensureActionBoard();
        board.deletedTasks = Array.isArray(board.deletedTasks) ? board.deletedTasks : [];
        const index = board.deletedTasks.findIndex(item => item.id === deletedId);
        if (index < 0) {
            return;
        }
        if (!window.confirm("确认永久删除这条删除归档记录吗？")) {
            return;
        }
        const deletedItem = board.deletedTasks.splice(index, 1)[0];
        if (deletedItem && deletedItem.sourceTaskId) {
            updateDeletedActionId(deletedItem.sourceTaskId, true);
        }
        saveActionBoard();
        renderTopActionGrid();
    }

    function clearDeletedActions() {
        const board = ensureActionBoard();
        board.deletedTasks = Array.isArray(board.deletedTasks) ? board.deletedTasks : [];
        if (!board.deletedTasks.length || !window.confirm("确认清空当前筛选下的已删除任务记录吗？")) {
            return;
        }
        board.deletedTasks.filter(row => matchesChannel(row.channel)).forEach(item => {
            if (item.sourceTaskId) {
                updateDeletedActionId(item.sourceTaskId, true);
            }
        });
        board.deletedTasks = board.deletedTasks.filter(row => !matchesChannel(row.channel));
        saveActionBoard();
        renderTopActionGrid();
    }

    function buildChannelStrategyModules(activeChannel) {
        const research = CONFIG.channelResearch[activeChannel.key] || {};
        const target = CONFIG.channelTargets[activeChannel.key] || { qty: 0, sales: 0 };
        const dashboard = state.dashboards[activeChannel.key];
        const qtyGrowth = dashboard ? calculateGrowth(target.qty, dashboard.yearlyTotals[2025].qty) : null;
        const salesGrowth = dashboard ? calculateGrowth(target.sales, dashboard.yearlyTotals[2025].sales) : null;

        return [
            {
                kicker: "渠道洞察",
                title: "渠道特点及用户画像",
                description: "当前展示 " + activeChannel.label + " 的渠道特点与用户画像。",
                badge: activeChannel.label,
                rows: [
                    {
                        channelKey: activeChannel.key,
                        title: research.profileTitle,
                        text: research.profileBody,
                        meta: "用户画像：" + research.persona
                    }
                ],
                footnote: "公开信息主要来自 NFM、RC Willey、Abt、BrandsMart USA 官网；用户画像为结合 PPT 与店型结构的推断。"
            },
            {
                kicker: "增长方向",
                title: "核心机会",
                description: "当前展示 " + activeChannel.label + " 的优先增长动作，后续可继续按渠道逐条细化。",
                badge: activeChannel.label,
                rows: [
                    {
                        channelKey: activeChannel.key,
                        title: research.opportunityTitle,
                        text: research.opportunityBody
                    }
                ]
            },
            {
                kicker: "下一步动作",
                title: "下一步动作",
                description: "当前展示 " + activeChannel.label + " 接下来最值得优先推进的动作。",
                badge: activeChannel.label,
                rows: [
                    {
                        channelKey: activeChannel.key,
                        title: research.nextStepTitle || "待补充",
                        text: research.nextStepBody || "后续补充该渠道的下一步动作。"
                    }
                ]
            },
            {
                kicker: "年度管理",
                title: "今年目标",
                description: "当前展示 " + activeChannel.label + " 的 2026 年目标值和相对 2025 实际的目标同比。",
                badge: "2026",
                rows: [
                    {
                        channelKey: activeChannel.key,
                        title: CONFIG.growthGoalText,
                        metrics: [
                            { label: "目标销量", value: formatNumber(target.qty) },
                            { label: "目标销售额", value: formatCurrency(target.sales) }
                        ],
                        text: "目标口径统一按至少 +30%、标准 +40%、挑战 +50%+推进。",
                        meta: dashboard
                            ? "相对 2025 实际：销量 " + formatPercent(qtyGrowth, false) + "，销售额 " + formatPercent(salesGrowth, false) + "。"
                            : "数据加载后自动回填相对 2025 的目标同比。"
                    }
                ]
            }
        ];
    }

    function renderBusinessOverview() {
        els.businessOverviewGrid.innerHTML = visibleChannels().map(channel => {
            const dashboard = state.dashboards[channel.key];
            const profile = currentProfile(channel.key);
            if (dashboard) return renderBusinessDetailPanel(channel, profile, dashboard);
            return '<article class="panel"><h2>' + channel.label + '</h2>' + renderStoreFootprint(profile) +
                '<p>Buyer ' + escapeHtml(profile.buyer) + '</p><p>Account ' + escapeHtml(profile.account) +
                '</p><p>2026 出货价 ' + escapeHtml(profile.shipPrice2026) + '</p>' + renderPopVisual(profile) + '</article>';
        }).join("");
    }

    function renderChannelStrategyGrid() {
        els.channelStrategyGrid.innerHTML = visibleChannels().map(channel =>
            '<details class="panel strategy"' + (state.activeChannelKey === channel.key ? ' open' : '') +
            '><summary>' + channel.label + ' · ' + escapeHtml(CONFIG.channelResearch[channel.key].profileTitle) +
            '</summary><div class="strategy-body">' + buildChannelStrategyModules(channel).map(renderInfoCard).join("") +
            '</div></details>').join("");
    }

    function renderSkuTables() {
        const dashboard = getActiveDashboard();
        if (!dashboard) return;
        const query = byId("skuSearch").value.trim().toLowerCase();
        const metric = state.selectedMetric;
        const skus = dashboard.baseSkus.filter(sku => sku.toLowerCase().includes(query))
            .sort((a, b) => sumMetrics(dashboard.skuMonthly[b], dashboard.yearKeys[2026])[metric] -
                sumMetrics(dashboard.skuMonthly[a], dashboard.yearKeys[2026])[metric]);
        const fmt = value => metricValue(metric, value);
        const link = sku => '<a href="#skuTrendSection" data-detail="' + escapeHtml(sku) + '">' + escapeHtml(sku) + '</a>';
        const rows = skus.map(sku => {
            const series = dashboard.skuMonthly[sku];
            const [y24, y25, y26] = CONFIG.focusYears.map(year => sumMetrics(series, dashboard.yearKeys[year])[metric]);
            const baseline = sumMetrics(series, dashboard.samePeriodKeys[2025])[metric];
            const total = dashboard.yearlyTotals[2026][metric];
            const cells = [link(sku), fmt(y24), fmt(y25), renderDelta(calculateGrowth(y25, y24)), fmt(baseline),
                fmt(y26), renderDelta(calculateGrowth(y26, baseline)), percentage(total > 0 ? y26 / total : null),
                dashboard.reported.has(dashboard.latestMonthKey) ? fmt(series[dashboard.latestMonthKey][metric]) : "—"];
            return "<tr>" + cells.map(cell => "<td>" + cell + "</td>").join("") + "</tr>";
        });
        byId("skuSummaryTable").innerHTML = tableMarkup(["SKU", "2024 全年", "2025 全年", "2025 同比", "2025 同期",
            "2026 累计", "累计同比", "累计占比", dashboard.latestMonthKey], rows);
        const months = dashboard.monthKeys.filter(key => key.startsWith(byId("matrixYear").value));
        const matrixRows = skus.map(sku => "<tr><td>" + link(sku) + "</td>" +
            months.map(key => "<td>" + (dashboard.reported.has(key) ? fmt(dashboard.skuMonthly[sku][key][metric]) : "—") + "</td>").join("") + "</tr>");
        els.skuMatrixTable.innerHTML = tableMarkup(["SKU", ...months], matrixRows);
        if (!skus.length) {
            for (const table of [byId("skuSummaryTable"), els.skuMatrixTable]) {
                table.tBodies[0].innerHTML = '<tr><td colspan="' + table.rows[0].cells.length + '">没有匹配的 SKU</td></tr>';
            }
        }
    }

    function promoInMonth(row, month) {
        if (month === "all") return true;
        const match = row.date.match(/^(\d+)\.\d+\s*[-~]\s*(\d+)\./);
        if (!match) return row.month === month;
        const number = promoMonthValue(month);
        return number >= Number(match[1]) && number <= Number(match[2]);
    }

    function reportStorageError() {
        byId("storageNotice").hidden = false;
        byId("storageNotice").textContent = "浏览器本地记录读取或保存失败，请检查存储权限和可用空间。";
    }

    function renderPromoCalendarPanel() {
        if (!els.promoCalendarPanel) {
            return;
        }
        const monthOptions = getPromoMonthOptions();
        const selectedMonth = state.selectedPromoMonth || "all";
        const selectedChannel = state.activeChannelKey;
        els.promoCalendarPanel.innerHTML = [
            '<div class="section-head"><h2>2026 年渠道促销存档</h2><a href="#monthlySection">月度分析 →</a></div>',
            "<div class=\"promo-filter-bar\">",
            ["all"].concat(monthOptions).map(month => {
                const isActive = month === selectedMonth ? " active" : "";
                const label = month === "all" ? "全部月份" : promoMonthValue(month) + " 月";
                return "<button class=\"metric-btn" + isActive + "\" type=\"button\" data-promo-month=\"" + escapeHtml(month) + "\">" + escapeHtml(label) + "</button>";
            }).join(""),
            "</div>",
            "<div class=\"mix-accordion\">",
            visibleChannels().map(channel => {
                const calendar = CONFIG.promoCalendars[channel.key] || { source: "", rows: [] };
                const allRows = sortPromoRows(calendar.rows);
                const rows = selectedMonth === "all"
                    ? allRows
                    : allRows.filter(row => promoInMonth(row, selectedMonth));
                const months = Array.from(new Set(allRows.map(row => row.month)));
                const coverage = selectedMonth === "all"
                    ? (months.length ? months[0] + (months.length > 1 ? " - " + months[months.length - 1] : "") : "—")
                    : selectedMonth;
                const modelCount = new Set(rows.flatMap(row => row.models)).size;
                const openAttr = selectedChannel === "all"
                    ? (state.activeChannelKey === channel.key ? " open" : "")
                    : " open";
                const coverageLabel = selectedMonth === "all" ? "覆盖 " : "筛选 ";

                return [
                    "<details class=\"mix-accordion-item\"" + openAttr + " style=\"" + channelStyle(channel) + "\">",
                    "<summary class=\"mix-accordion-summary\">",
                    "<div class=\"mix-accordion-title\"><strong>" + escapeHtml(channel.label) + "</strong><span class=\"channel-chip\">Promo</span></div>",
                    "<div class=\"mix-accordion-meta\"><span>" + coverageLabel + escapeHtml(coverage) + "</span><span>" + formatNumber(rows.length) + " 条促销</span><span>" + formatNumber(modelCount) + " 个型号</span></div>",
                    "</summary>",
                    "<div class=\"mix-accordion-body\">",
                    rows.length ? [
                        "<div class=\"table-wrap\">",
                        "<table class=\"promo-calendar-table\">",
                        "<thead><tr><th>月份</th><th>档期</th><th>产品</th><th>折扣</th><th>原价</th><th>活动价</th><th>Promo Saving</th><th>Rebate</th><th>涉及型号</th></tr></thead>",
                        "<tbody>",
                        rows.map(row => {
                            return [
                                "<tr>",
                                "<td><strong>" + promoMonthValue(row.month) + " 月" + "</strong></td>",
                                "<td>" + escapeHtml(row.date) + "</td>",
                                "<td>" + escapeHtml(row.product) + "</td>",
                                "<td>" + formatPercent(row.discount, true) + "</td>",
                                "<td>" + formatProductPrice(row.priceAsIs) + "</td>",
                                "<td>" + formatProductPrice(row.priceToBe) + "</td>",
                                "<td>" + formatProductPrice(row.saving) + "</td>",
                                "<td>" + formatProductPrice(row.rebate) + "</td>",
                                "<td class=\"promo-model-cell\">" + renderPromoModels(row.models) + "</td>",
                                "</tr>"
                            ].join("");
                        }).join(""),
                        "</tbody>",
                        "</table>",
                        "</div>"
                    ].join("") : "<p class=\"placeholder-copy\">" + escapeHtml(channel.label) + " 在 " + escapeHtml(selectedMonth) + " 暂无促销</p>",
                    calendar.source ? "<p class=\"table-note\">来源：" + escapeHtml(calendar.source) + "</p>" : "",
                    "</div>",
                    "</details>"
                ].join("");
            }).join(""),
            "</div>",
            "<p class=\"promo-compare-copy\">按档期筛选，跨月活动在两个自然月均可查到。</p>"
        ].join("");
    }

    function renderBusinessDetailPanel(channel, profile, dashboard) {
        const productMix = dashboard.productMixSinceStart;
        const popSkuSet = new Set(profile.popSkus);
        const soldSkuSet = new Set(productMix.items.map(item => item.sku));
        const popInSales = profile.popSkus.filter(sku => soldSkuSet.has(sku));
        const popCoverageText = profile.popSkus.length ? ("POP 覆盖 " + popInSales.length + "/" + profile.popSkus.length) : "当前无 POP 组合";

        return [
            "<details class=\"business-detail-item\" id=\"business-detail-" + escapeHtml(channel.key) + "\"" + (state.activeChannelKey === channel.key ? " open" : "") + " style=\"" + channelStyle(channel) + "\">",
            "<summary class=\"business-detail-summary\">",
            "<div class=\"business-detail-title\"><strong>" + escapeHtml(profile.displayName || channel.label) + "</strong><span class=\"channel-chip\">Detail</span></div>",
            "<div class=\"business-detail-meta\"><span>门店 " + escapeHtml(profile.storeSummary || "—") + "</span><span>动销 SKU " + formatNumber(productMix.items.length) + "</span><span>2026 累计 " + formatCurrency(dashboard.yearlyTotals[2026].sales) + "</span></div>",
            "</summary>",
            "<div class=\"business-detail-body\">",
            "<div class=\"business-detail-grid\">",
            "<article class=\"profile-card\">",
            "<div class=\"profile-card-head\"><div><h4 class=\"profile-card-title\">" + escapeHtml(profile.displayName || channel.label) + "</h4><p class=\"profile-card-sub\">累计至 " + escapeHtml(dashboard.latestMonthKey) + " · 2026 YTD " + formatCurrency(dashboard.samePeriodByYear[2026].sales) + "</p></div><span class=\"channel-chip\">NATM</span></div>",
            "<div class=\"profile-block\">",
            "<p class=\"profile-label\">门店网络</p>",
            renderStoreFootprint(profile),
            "</div>",
            "</article>",
            "<article class=\"profile-card\">",
            "<div class=\"profile-block\">",
            "<p class=\"profile-label\">商务对接</p>",
            "<div class=\"profile-tag-list\">" + renderProfileTags(profile.businessTags) + "</div>",
            "<p class=\"profile-copy\"><strong>Buyer：</strong>" + escapeHtml(profile.buyer) + "</p>",
            "<p class=\"profile-copy\"><strong>Account：</strong>" + escapeHtml(profile.account) + "</p>",
            "<p class=\"profile-copy\"><strong>Setup：</strong>" + escapeHtml(profile.setup) + "</p>",
            "</div>",
            "</article>",
            "<article class=\"profile-card\">",
            "<div class=\"profile-block\">",
            "<p class=\"profile-label\">出货价</p>",
            "<div class=\"profile-price-grid\">",
            "<div class=\"profile-price\"><p class=\"profile-price-label\">2025 出货价</p><p class=\"profile-price-value\">" + escapeHtml(profile.shipPrice2025) + "</p></div>",
            "<div class=\"profile-price\"><p class=\"profile-price-label\">2026 出货价</p><p class=\"profile-price-value\">" + escapeHtml(profile.shipPrice2026) + "</p></div>",
            "</div>",
            "</div>",
            "</article>",
            "<article class=\"profile-card\">",
            "<div class=\"profile-block\">",
            "<p class=\"profile-label\">当前 POP 产品情况</p>",
            "<p class=\"profile-copy\"><strong>POP形式：</strong>" + escapeHtml(profile.popFormatLabel) + "</p>",
            renderPopStatusNote(profile),
            "<div class=\"profile-tag-list\">" + renderProfileTags(profile.popSkus) + "</div>",
            renderPopVisual(profile),
            "</div>",
            "</article>",
            "<article class=\"profile-card business-detail-wide\">",
            "<div class=\"profile-block\">",
            "<p class=\"profile-label\">产品结构概览</p>",
            "<div class=\"business-metric-grid\">",
            renderBusinessMetricCard("动销 SKU", String(productMix.items.length)),
            renderBusinessMetricCard("POP覆盖", profile.popSkus.length ? (String(popInSales.length) + "/" + String(profile.popSkus.length)) : "无POP"),
            renderBusinessMetricCard("累计销量", formatNumber(productMix.totalQty)),
            renderBusinessMetricCard("销售额", formatCurrency(productMix.totalSales)),
            "</div>",
            "<p class=\"profile-mix-note\">统计口径：" + CONFIG.structureStartMonth + " 至 " + escapeHtml(dashboard.latestMonthKey) + "。 " + popCoverageText + "</p>",
            renderBusinessRankTable(productMix.items, popSkuSet),
            "</div>",
            "</article>",
            "</div>",
            "</div>",
            "</details>"
        ].join("");
    }

    function renderExecutionGrid() {
        if (!els.executionGrid) {
            return;
        }
        const activeChannel = getChannelConfig(state.activeChannelKey);
        const progressTimeline = [
            { date: "NFM", title: "推进七八月 POP 快闪店机会", text: "目前交由 Kristen 策划、Raymond 辅助推进，建议把快闪店展示与新品切换节奏一起对齐。", status: "进行中", owner: "Kristen / Raymond", priority: "高优先级" },
            { date: "NFM", title: "4月已上 T921", text: "NFM 当前 POP 结构已在 4 月完成 T920 -> T921 的切换，后续重点看 sell-through 与顾客反馈。", status: "已完成", owner: "POP Update", priority: "已落地" },
            { date: "ABT", title: "已通过 2-3 月 exclusive store only 促销", text: "具体促销信息已放进 Abt 文件夹；渠道支持度较高，正在积极尝试把全旗舰、全色放进店内。", status: "已推进", owner: "ABT Channel", priority: "持续跟进" },
            { date: "ABT", title: "Abt 捐赠活动已确认", text: "Abt 当前新增捐赠活动，计划捐赠 12 个耳机；后续继续跟进捐赠执行和对应渠道反馈。", status: "推进中", owner: "Donation Support", priority: "中高" },
            { date: "ABT", title: "补提 NT 需求并准备上量", text: "Abt 的 NT 有上量机会，但之前没有提前提需，导致当前没有量可以放给 Abt；需要尽快补齐提需，并同步供应节奏和 buyer 预期。", status: "待提需", owner: "Demand Planning", priority: "高优先级" },
            { date: "BSM", title: "提高下单密度", text: "已与 buyer 达成一致，后续提高下单密度；若每个月末仍未下单，可以邮件提醒。", status: "执行中", owner: "Buyer Follow-up", priority: "中高" },
            { date: "BSM", title: "4月已上 T921", text: "BSM 当前 POP 结构已在 4 月完成 T920 -> T921 的切换，后续要继续观察新品切换后的卖出表现。", status: "已完成", owner: "POP Update", priority: "已落地" },
            { date: "BSM", title: "4/17 新增 OpenComm2 需求结构", text: "BSM 在 4/17 新增了 OpenComm2 的产品结构需求，当前已纳入渠道需求结构，后续继续跟进 buyer 对应的承接与上样节奏。", status: "新增需求", owner: "Product Structure", priority: "持续跟进" },
            { date: "RCW", title: "争取从季度下单改成月度下单", text: "当前渠道以季度性下单为主，会影响库存状况；后续可与 buyer 开会建议改为按月下单。", status: "待会议", owner: "Buyer Meeting", priority: "高优先级" },
            { date: "RCW", title: "补签独立店与 Rep（Blair）合作合同", text: "现有年度合作合同未包含 RCW，需要单独签署对应合作合同。", status: "待处理", owner: "Contract", priority: "高优先级" },
            { date: "RCW", title: "尝试整合 POP 形式", text: "目前是 4 台分散的 POP，后续可争取整合为 1 台 90cm POP。", status: "推进中", owner: "POP Upgrade", priority: "中高" },
            { date: "ALL", title: "OpenRun Air 2 已完成小型 CE 店提需", text: "OpenFit Air 2 与 OpenRun Air 2 均已完成提需，其中 OpenRun Air 2 已归类在小型 CE 店；下一步跟进样品到手、buyer 对接和送样动作。", status: "已提需", owner: "Samples", priority: "中优先级" }
        ];
        const activeProgressItems = progressTimeline.filter(item => matchesChannel(item.date));
        els.executionGrid.innerHTML = [
            "<article class=\"info-card execution-card-wide\">",
            "<div class=\"info-card-head\"><div><p class=\"info-kicker\">推进状态</p><h3 class=\"info-card-title\">渠道进度 · " + escapeHtml(activeChannel.label) + "</h3><p class=\"info-card-copy\">历史业务记录，当前待办以任务列表为准。</p></div><span class=\"info-badge\">Progress</span></div>",
            "<div class=\"timeline-list\">",
            activeProgressItems.length ? activeProgressItems.map(item => {
                return "<div class=\"timeline-item\"><span class=\"timeline-date\">" + escapeHtml(item.date) + "</span><div class=\"timeline-body\"><strong>" + escapeHtml(item.title) + "</strong>" + renderProgressMeta(item) + "<span>" + escapeHtml(item.text) + "</span></div></div>";
            }).join("") : "<p class=\"placeholder-copy\">" + escapeHtml(activeChannel.label) + " 当前暂未补充业务推进内容。</p>",
            "</div>",
            "</article>"
        ].join("");
    }

    function progressBar(ratio, color) {
        const width = Number.isFinite(ratio) ? Math.max(0, Math.min(100, ratio * 100)) : 0;
        return '<span class="track"><i style="width:' + width + '%;background:' + color + '"></i></span>';
    }

    function renderKpis(dashboard) {
        const target = getTarget(dashboard.channel.key);
        const actual = dashboard.yearlyTotals[2026];
        const prior = dashboard.samePeriodByYear[2025];
        const metrics = ["sales", "qty"];
        const actualTiles = metrics.map(metric => {
            const name = metric === "qty" ? "销量" : "销售额";
            return '<div class="stat"><span>累计' + name + '</span><strong>' + metricValue(metric, actual[metric]) +
                '</strong><div>同比 ' + renderDelta(calculateGrowth(actual[metric], prior[metric])) +
                '<small>去年同期 ' + metricValue(metric, prior[metric]) + '</small></div></div>';
        });
        const goals = metrics.map(metric => {
            const name = metric === "qty" ? "销量" : "销售额";
            const gap = target[metric] - actual[metric];
            const ratio = actual[metric] / target[metric];
            return '<div class="stat goal"><span>' + name + '达成率</span><strong>' + percentage(ratio) +
                '</strong>' + progressBar(ratio, metric === "sales" ? "#128578" : "#4476bf") +
                '<div>目标 ' + metricValue(metric, target[metric]) + '<small>' + (gap < 0 ? "超出 " : "还差 ") +
                metricValue(metric, Math.abs(gap)) + '</small></div></div>';
        });
        const profit = '<div class="stat pending"><span>利润</span><strong>—</strong><div>数据待补充</div></div>';
        const info = dashboard.returns;
        const coverage = info.covered ? info.covered.length + " / " + CONFIG.channels.length + " 渠道"
            : info.months.length + " / " + dashboard.latestMonthNumber + " 个月";
        const hasData = (info.covered || info.months).length > 0;
        const hint = state.returnsFailed ? "读取失败" : !hasData ? "未录入" : coverage;
        const returns = '<div class="stat' + (info.rate == null ? ' pending' : '') +
            '"><span>退货率 · 按件数</span><strong>' + percentage(info.rate) +
            '</strong><div><button class="return-details" data-return-details aria-label="查看退货明细">' +
            hint + ' · 明细 ↘</button></div></div>';
        els.kpiGrid.innerHTML = actualTiles.concat(goals, profit, returns).join("");
    }

    function renderLeaders(dashboard, metric) {
        const items = dashboard.baseSkus.filter(isBaseProductSku).map(sku => ({
            sku, value: sumMetrics(dashboard.skuMonthly[sku], dashboard.yearKeys[2026])[metric]
        })).filter(item => item.value > 0).sort((a, b) => b.value - a.value).slice(0, 5);
        const total = dashboard.yearlyTotals[2026][metric];
        byId("rankTitle").textContent = (metric === "qty" ? "销量" : "销售额") + "前五 SKU";
        byId("leaders").innerHTML = items.map(item => {
            const share = total > 0 ? item.value / total : null;
            return '<a href="#skuTrendSection" data-detail="' + escapeHtml(item.sku) + '" data-metric="' + metric +
                '"><b>' + escapeHtml(item.sku) + '</b>' + progressBar(item.value / items[0].value, dashboard.channel.accent) +
                '<span>' + metricValue(metric, item.value) + '</span><strong>' + percentage(share) + '</strong></a>';
        }).join("") || "所选期间暂无商品销售";
    }

    function renderHomeTrend(dashboard, metric) {
        const chart = state.charts.homeTrend ||= echarts.init(byId("homeTrend"));
        const color = dashboard.channel.accent;
        const years = [2026, 2025];
        const months = dashboard.samePeriodKeys[2026];
        byId("trendKey").innerHTML = '<span style="--swatch:' + color + '">2026 年</span><span>2025 年同期</span>';
        chart.setOption({
            animationDuration: 350,
            grid: { left: 4, right: 12, top: 18, bottom: 6, containLabel: true },
            tooltip: {
                trigger: "axis", confine: true,
                valueFormatter: value => metricValue(metric, value)
            },
            xAxis: {
                type: "category", data: months.map(key => Number(key.slice(-2)) + "月"),
                axisLine: { show: false }, axisTick: { show: false },
                axisLabel: { color: CONFIG.colors.muted, margin: 13 }
            },
            yAxis: {
                type: "value", splitNumber: 4,
                axisLabel: { color: CONFIG.colors.muted, formatter: value => metricValue(metric, value) },
                splitLine: { lineStyle: { color: "#e7edee", type: "dashed" } }
            },
            series: years.map((year, index) => ({
                name: year + " 年", type: "line", symbol: "circle", symbolSize: index ? 5 : 7,
                itemStyle: { color: index ? "#9dacc4" : color, borderWidth: 1.5, borderColor: "#fff" },
                lineStyle: { width: index ? 2 : 3, type: index ? "dashed" : "solid" },
                areaStyle: index ? undefined : {
                    color: new echarts.graphic.LinearGradient(0, 0, 0, 1, [
                        { offset: 0, color: hexToRgba(color, 0.26) }, { offset: 1, color: hexToRgba(color, 0.01) }
                    ])
                },
                data: dashboard.samePeriodKeys[year].map(key => {
                    if (!dashboard.reported.has(key)) return null;
                    const value = dashboard.monthlyTotals[key][metric];
                    return metric === "sales" ? Math.round(value * 100) / 100 : value;
                })
            }))
        }, true);
    }

    function tableMarkup(labels, rows) {
        return "<thead><tr>" + labels.map(label => "<th scope=\"col\">" + label + "</th>").join("") +
            "</tr></thead><tbody>" + rows.join("") + "</tbody>";
    }

    function channelProgress(dashboard, metric) {
        const value = year => dashboard.samePeriodKeys[year].some(key => dashboard.reported.has(key))
            ? dashboard.samePeriodByYear[year][metric] : null;
        const base = value(2024);
        const prior = value(2025);
        const current = value(2026);
        return { prior, current, priorGrowth: calculateGrowth(prior, base), growth: calculateGrowth(current, prior) };
    }

    function renderChannelComparison() {
        const metric = state.compareMetric;
        const metricName = metric === "qty" ? "销量" : "销售额";
        const isYear = state.summaryMode === "year";
        const isStore = state.summaryMode === "store";
        const isReturns = state.summaryMode === "returns";
        const headings = isReturns
            ? ["渠道", "退货录入月份", "退货件数", "同期销量", "退货率", "数据覆盖"]
            : isYear
            ? ["渠道", "2024 全年", "2025 全年", "2025 同比", "2026 目标", "目标同比", "2025 同期", "2026 累计", "累计同比"]
            : isStore
                ? ["渠道", "在售门店", "累计销量", "单店单月销量", "累计销售额", "单店单月销售额", "动销 SKU"]
                : ["渠道", "已录入至", "2025 同期" + metricName, "2025 同比", "2026 累计" + metricName, "2026 同比",
                    "年度目标", "达成率", "距目标", getActiveDashboard().latestMonthKey + " " + metricName];
        const rows = CONFIG.channels.map(channel => {
            const dashboard = state.dashboards[channel.key];
            const key = channel.key;
            const target = getTarget(key)[metric];
            const label = '<button data-choose="' + key + '" aria-pressed="' + (key === state.activeChannelKey) + '"><i></i>' + channel.label + '</button>';
            const start = '<tr style="' + channelStyle(channel) + '" class="' + (key === state.activeChannelKey ? "selected" : "") + '"><td>' + label + '</td>';
            if (!dashboard) return start + '<td colspan="' + (headings.length - 1) + '">读取失败</td></tr>';
            if (isReturns) {
                const info = dashboard.returns;
                if (!info.months.length) {
                    return start + '<td colspan="5">' + (state.returnsFailed ? "退货表读取失败" : "所选期间未录入退货件数") + '</td></tr>';
                }
                const coverage = info.months.length + " / " + dashboard.latestMonthNumber + " 个月";
                const missing = info.missingSales.length ? " · " + info.missingSales.join("、") + " 月无销售记录" : "";
                return start + "<td>" + info.months.join("、") + " 月</td><td>" + formatNumber(info.quantity) +
                    "</td><td>" + formatNumber(info.salesQty) + "</td><td><b>" + percentage(info.rate) +
                    "</b></td><td>" + coverage + missing + "</td></tr>";
            }
            const { prior, current, priorGrowth, growth } = channelProgress(dashboard, metric);
            const [old, previous] = CONFIG.focusYears.map(year => dashboard.yearlyTotals[year][metric]);
            const actual = dashboard.yearlyTotals[2026];
            const months = dashboard.latestMonthNumber;
            const fmt = value => metricValue(metric, value);
            const ratio = current == null ? null : current / target;
            const cells = isYear
                ? [fmt(old), fmt(previous), renderDelta(calculateGrowth(previous, old)), fmt(target),
                    renderDelta(calculateGrowth(target, previous)), fmt(prior), fmt(current), renderDelta(growth)]
                : isStore
                    ? [CONFIG.storeCounts[key], formatNumber(actual.qty), formatNumber(storeMonthlyMetric(actual.qty, key, months), 1),
                        formatCurrency(actual.sales), formatCurrency(storeMonthlyMetric(actual.sales, key, months), 1),
                        countSoldSkusForMonths(dashboard.skuMonthly, dashboard.yearKeys[2026])]
                    : [state.latest[key], fmt(prior), renderDelta(priorGrowth), '<b>' + fmt(current) + '</b>', renderDelta(growth), fmt(target),
                        ratio == null ? "—" : '<div class="progress">' + progressBar(ratio, channel.accent) + percentage(ratio) + '</div>',
                        current == null ? "—" : current > target ? "超出 " + fmt(current - target) : fmt(target - current),
                        dashboard.reported.has(dashboard.latestMonthKey) ? fmt(dashboard.latestMonth[metric]) : "—"];
            return start + cells.map(value => "<td>" + value + "</td>").join("") + "</tr>";
        });
        byId("channelSummaryTable").innerHTML = tableMarkup(headings, rows);
        byId("summaryMetricToggle").hidden = isStore || isReturns;
        if (isReturns) {
            const active = getActiveDashboard();
            const info = active.returns;
            byId("summaryTitle").textContent = "退货明细 · " + periodText(active.latestMonthNumber);
            const summary = info.rate == null ? "" : active.channel.label + "：" + formatNumber(info.quantity) +
                " 件 ÷ " + formatNumber(info.salesQty) + " 件 = " + percentage(info.rate) + "。";
            byId("summaryNote").textContent = summary + "仅统计已录入退货件数的渠道和月份。无销售记录时保留退货件数，分母为零时不计算退货率。";
            byId("summaryNote").insertAdjacentHTML("beforeend", ' <a href="#returnsSection">查看退货趋势和 SKU 排名 →</a>');
            return;
        }
        byId("summaryTitle").textContent = isStore ? "单店效率" : (isYear ? "渠道年度对比" : "渠道达成进度");
        byId("summaryNote").textContent = isStore
            ? "按所选期间累计值 ÷ 在售门店数 ÷ 累计自然月数计算。NFM 按 3 家在售门店计算。"
            : isYear ? "目标同比以 2025 全年为基数，累计同比以 2025 同期为基数。"
                : "点击渠道名称切换分析范围。2025 同比对比 2024 同期，2026 同比对比 2025 同期，均从 1 月累计至所选月份。达成率按全年目标计算。";
    }

    function renderOverview(dashboard) {
        renderKpis(dashboard);
        renderScopeNote(dashboard);
        renderHomeTrend(dashboard, state.compareMetric);
        renderLeaders(dashboard, state.compareMetric);
        renderChannelComparison();
        const tasks = visibleTodos().slice().sort((a, b) => getActionPriority(b.priority).rank - getActionPriority(a.priority).rank);
        byId("taskPreview").innerHTML = tasks.slice(0, 3).map(item =>
            '<button data-preview="' + escapeHtml(item.id) + '"><span>' + escapeHtml(item.channel || "通用") +
            '</span><b>' + escapeHtml(item.title) + '</b><small>' + escapeHtml(item.status || "待处理") +
            '</small></button>').join("") || "当前范围内暂无待办";
    }

    function buildReturnBreakdown(channels, months, level, metric) {
        const skus = new Map();
        const series = [];
        for (const { channel, returns: info } of channels) {
            const monthly = new Map();
            // Sign each channel once so reversals offset its returns instead of inflating them.
            const direction = field => info.rows.reduce((sum, row) => sum + row[field], 0) > 0 ? 1 : -1;
            const sign = { qty: direction("qty"), sales: direction("sales") };
            for (const row of info.rows) {
                const name = row[level] || row.sku;
                if (!skus.has(name)) skus.set(name, { name, qty: null, sales: null, channels: new Set() });
                const item = skus.get(name);
                item.channels.add(channel.label);
                for (const field of ["qty", "sales"]) {
                    if (!(field === "qty" ? row.hasQty : row.hasAmount)) continue;
                    const value = sign[field] * row[field];
                    item[field] = (item[field] ?? 0) + value;
                    if (field === metric) monthly.set(row.monthKey, (monthly.get(row.monthKey) ?? 0) + value);
                }
            }
            if (monthly.size) series.push({
                name: channel.label, color: channel.accent,
                data: months.map(key => monthly.get(key) ?? null)
            });
        }
        const ranking = [...skus.values()].sort((a, b) =>
            (b[metric] ?? -Infinity) - (a[metric] ?? -Infinity) || a.name.localeCompare(b.name));
        return { series, ranking };
    }

    function renderReturnTrend(months, series, metric, empty) {
        const chart = state.charts.returns ||= echarts.init(byId("returnTrend"));
        const value = n => metricValue(metric, n);
        const totals = months.map((_, i) => {
            const values = series.map(item => item.data[i]).filter(Number.isFinite);
            return values.length ? values.reduce((sum, n) => sum + n, 0) : null;
        });
        chart.setOption({
            animationDuration: 300,
            title: { show: !series.length, text: empty, left: "center", top: "middle",
                textStyle: { fontSize: 13, fontWeight: 400, color: CONFIG.colors.muted } },
            legend: { top: 4, left: 0, icon: "roundRect", itemWidth: 12, itemHeight: 9, selectedMode: false },
            grid: { left: 0, right: 8, top: 47, bottom: 4, containLabel: true },
            tooltip: {
                trigger: "axis", confine: true, axisPointer: { type: "shadow" },
                formatter: points => {
                    const i = points[0]?.dataIndex;
                    if (i == null) return "";
                    const lines = points.map(p => p.marker + " " + p.seriesName + "　" +
                        (p.value == null ? "未录入" : value(p.value)));
                    return [months[i], ...lines, "合计　" + value(totals[i])].join("<br>");
                }
            },
            xAxis: { type: "category", show: !!series.length, data: months.map(key => Number(key.slice(-2)) + "月"),
                axisLine: { show: false }, axisTick: { show: false },
                axisLabel: { color: (_, i) => totals[i] == null ? "#96a5ad" : CONFIG.colors.muted } },
            yAxis: { type: "value", show: !!series.length, splitNumber: 4, minInterval: 1,
                axisLabel: { color: CONFIG.colors.muted, formatter: value },
                splitLine: { lineStyle: { color: "#e7edee", type: "dashed" } } },
            series: series.map((item, index) => ({
                name: item.name, type: "bar", stack: "returns", barMaxWidth: 45,
                label: {
                    show: true, position: "top", color: CONFIG.colors.muted, fontSize: 11,
                    formatter: ({ dataIndex: i }) => item.data[i] == null || series.slice(index + 1).some(s => s.data[i] != null)
                        ? "" : value(totals[i])
                },
                labelLayout: { hideOverlap: true },
                itemStyle: { color: item.color }, data: item.data
            }))
        }, true);
        const reported = months.flatMap((key, i) => totals[i] == null ? [] : [Number(key.slice(-2))]);
        byId("returnTrendNote").textContent = reported.length
            ? "已录入：" + reported.join("、") + " 月。未录入的月份不按零计算。"
            : "可切换渠道或调整累计截止月。";
    }

    function returnView(dashboards, records, year, key) {
        const all = CONFIG.channels.flatMap(channel => {
            const d = dashboards[channel.key];
            if (!d) return [];
            return [{ channel, returns: year === 2026 ? d.returns :
                returnSummary(records[channel.key], d, year) }];
        });
        const channels = all.filter(c => key === "all" || c.channel.key === key);
        const info = key === "all" ? combinedReturns(channels) : channels[0].returns;
        const notes = new Set();
        for (const { channel, returns: data } of channels) {
            for (const row of data.rows) {
                if (row.review && /待核实|整单|仅实收|按创建日期/.test(row.review)) {
                    const message = row.review.split("；").filter(s => /待核实|整单|仅实收|按创建日期/.test(s)).join("；");
                    notes.add(channel.label + " " + row.month + " 月：" + message.replace(/^\d+ 月待核实$/, "月份待核实"));
                }
            }
            if (data.missingSales.length) {
                notes.add(channel.label + " " + data.missingSales.join("、") + " 月有退货、无销售记录");
            }
        }
        return { all, channels, info, notes: [...notes] };
    }

    function renderReturnAnalysis(dashboard) {
        const year = Number(state.returnYear);
        const { all, channels, info, notes } = returnView(state.dashboards, state.returns, year, dashboard.channel.key);
        const metric = state.returnMetric;
        const months = dashboard.yearKeys[year];
        const period = year === 2026 ? periodText(dashboard.latestMonthNumber) : year + " 年全年";
        const empty = state.returnsFailed ? "退货数据读取失败，请刷新" : "所选范围暂无退货记录";
        const { series, ranking } = buildReturnBreakdown(channels, months, state.returnLevel, metric);
        const covered = channels.filter(c => c.returns.months.length);
        const hasQty = covered.length > 0;
        const stats = [
            ["退货件数", hasQty ? formatNumber(info.quantity) : "—", period +
                (info.requested ? " · 含申请 " + formatNumber(info.requested) + " 件" : "")],
            ["退货金额", metricValue("sales", info.amount), info.unpriced ?
                "已知金额 · " + formatNumber(info.unpriced) + " 件待补价" : "美元 · 按已录入金额"],
            ["退货率", percentage(info.rate), !hasQty ? "按件数计算" : info.salesQty > 0 ?
                formatNumber(info.quantity) + " 件 ÷ " + formatNumber(info.salesQty) + " 件" : "同期无有效销量"],
            ["数量覆盖", info.covered ? covered.length + " / " + channels.length + " 渠道" : info.months.length + " / " + months.length + " 个月",
                state.returnsFailed ? "读取失败" : !hasQty ? "未录入退货件数" : info.covered ? info.covered.join("、") : "已录入退货月份"]
        ];
        byId("returnStats").innerHTML = stats.map(([label, number, note]) =>
            '<div class="stat"><span>' + label + '</span><strong>' + (state.returnsFailed ? "—" : number) +
            '</strong><div>' + note + '</div></div>').join("");
        byId("returnReview").hidden = !notes.length || state.returnsFailed;
        byId("returnReview").textContent = notes.join("；");
        selectMetric("returnYear", state.returnYear);
        selectMetric("returnMetric", metric);
        selectMetric("returnLevel", state.returnLevel);
        renderReturnTrend(months, series, metric, ranking.length ? "所选指标暂无数据" : empty);
        byId("returnChannels").innerHTML = CONFIG.channels.map(channel => {
            const data = all.find(c => c.channel.key === channel.key)?.returns;
            const active = channel.key === dashboard.channel.key;
            const details = data?.rows.length
                ? '<span>' + (data.months.length ? formatNumber(data.quantity) + " 件" : "—") +
                    '</span><span>' + metricValue("sales", data.amount) + '</span><strong>' + percentage(data.rate) + '</strong>'
                : '<small>' + (state.returnsFailed || !data ? "读取失败" : "未录入") + '</small>';
            return '<button data-choose="' + channel.key + '" aria-pressed="' + active + '" style="' + channelStyle(channel) +
                '"><b><i></i>' + channel.label + '</b>' + details + '</button>';
        }).join("");
        const total = metric === "qty" ? info.quantity : info.amount;
        const label = metric === "qty" ? "件数" : "金额";
        byId("returnRankTitle").textContent = "SKU 退货排名 · 按" + label;
        const rows = ranking.map((item, index) => {
            const share = total > 0 && item[metric] != null ? item[metric] / total : null;
            return '<tr><td><b>' + escapeHtml(item.name) + '</b></td><td>' + (item[metric] == null ? "—" : index + 1) +
                '</td><td>' + [...item.channels].join("、") + '</td><td>' + metricValue("qty", item.qty) +
                '</td><td>' + metricValue("sales", item.sales) + '</td><td><div class="progress">' +
                (share == null ? "" : progressBar(share, dashboard.channel.accent)) + percentage(share) + '</div></td></tr>';
        });
        byId("returnSkuTable").innerHTML = tableMarkup(["SKU", "排名", "渠道", "退货件数", "退货金额", "退货" + label + "占比"],
            rows.length ? rows : ['<tr><td colspan="6">' + empty + '</td></tr>']);
        byId("returnRankNote").textContent = "占比 = 该 SKU 退货" + label + " ÷ 所选范围退货总" + label + "，不代表该 SKU 的退货率。";
    }

    function renderAnnualBreakdown(dashboard) {
        const rows = [2024, 2025].map(year => [year + " 全年", dashboard.yearlyTotals[year]]);
        rows.push(["2025 同期", dashboard.samePeriodByYear[2025]], ["2026 累计", dashboard.yearlyTotals[2026]],
            ["2026 目标", getTarget(dashboard.channel.key)]);
        byId("annualBreakdown").innerHTML = "<table>" + tableMarkup(["期间", "销量", "销售额", "平均单价"], rows.map(([period, value]) =>
            "<tr><td>" + period + "</td><td>" + formatNumber(value.qty) + "</td><td>" + formatCurrency(value.sales) +
            "</td><td>" + (value.qty > 0 ? formatCurrency(value.sales / value.qty, 1) : "—") + "</td></tr>")) + "</table>";
    }

    function renderInsights(dashboard) {
        const actual = dashboard.yearlyTotals[2026];
        const prior = dashboard.samePeriodByYear[2025];
        const peak = dashboard.monthlyRows.filter(row => row.monthKey.startsWith("2026-") && row.sales > 0)
            .sort((a, b) => b.sales - a.sales)[0];
        const lead = dashboard.ytdTopSku;
        const items = [
            [periodText(dashboard.latestMonthNumber) + "同比",
                "销量 " + renderDelta(calculateGrowth(actual.qty, prior.qty)) + "　销售额 " +
                renderDelta(calculateGrowth(actual.sales, prior.sales))],
            ["销售额最高月", peak ? peak.monthKey + " · " + formatCurrency(peak.sales) +
                " · " + formatNumber(peak.qty) + " 台" : "暂无正销售额月份"],
            ["累计销售额第一", lead.sales > 0 ? escapeHtml(lead.sku) + " · " + formatCurrency(lead.sales) +
                (actual.sales > 0 ? " · 占 " + percentage(lead.sales / actual.sales) : "") : "暂无正销售额商品"]
        ];
        els.insightPanel.innerHTML = items.map(([title, description]) =>
            '<section class="insight-callout"><h3>' + title + '</h3><p>' + description + '</p></section>').join("");
    }

    function populateSkuSelector(dashboard) {
        const previousSku = state.selectedSkuByChannel[dashboard.channel.key];
        const nextSku = dashboard.baseSkus.includes(previousSku) ? previousSku : (dashboard.baseSkus[0] || "");
        state.selectedSkuByChannel[dashboard.channel.key] = nextSku;

        els.skuSelect.innerHTML = dashboard.baseSkus.map(sku => {
            return "<option value=\"" + escapeHtml(sku) + "\">" + escapeHtml(sku) + "</option>";
        }).join("");

        els.skuSelect.value = nextSku;
        els.skuMetricSelect.value = state.selectedMetric;
    }

    function renderMonthlyOverview(dashboard) {
        const year = byId("monthYear").value;
        const months = dashboard.monthKeys.filter(key => key.startsWith(year));
        const chart = state.charts.monthlyOverview ||= echarts.init(byId("monthlyOverviewChart"));
        const capacity = Math.max(2, Math.floor((chart.getDom().clientWidth - 100) / 70));
        const zoom = months.length > capacity;
        const qtyColor = dashboard.channel.key === "abt" ? CONFIG.colors.qty : CONFIG.colors.sales;
        const salesColor = dashboard.channel.accent;
        const seriesValues = metric => months.map(key =>
            dashboard.reported.has(key) ? dashboard.monthlyTotals[key][metric] : null);
        chart.setOption({
            animationDuration: 350,
            tooltip: { trigger: "axis", confine: true },
            legend: { top: 0, textStyle: { color: CONFIG.colors.muted } },
            grid: { left: 6, right: 10, top: 60, bottom: zoom ? 48 : 10, containLabel: true },
            dataZoom: zoom ? [{
                type: "slider", startValue: months.length - capacity, endValue: months.length - 1,
                bottom: 0, height: 20, zoomLock: true, brushSelect: false, showDetail: false,
                borderColor: "transparent", fillerColor: "rgba(15,118,110,.15)"
            }] : [],
            xAxis: {
                type: "category", data: months, axisTick: { show: false },
                axisLine: { lineStyle: { color: "#dce6e7" }, onZero: false },
                axisLabel: {
                    interval: 0, margin: 12, color: CONFIG.colors.muted, lineHeight: 19,
                    rich: {
                        amount: { color: salesColor, fontWeight: 600, fontSize: 12, lineHeight: 20 },
                        units: { color: qtyColor, fontWeight: 600, fontSize: 12, lineHeight: 18 }
                    },
                    formatter: key => {
                        const label = year ? Number(key.slice(-2)) + " 月" : key;
                        if (!dashboard.reported.has(key)) return label + "\n—\n—";
                        const total = dashboard.monthlyTotals[key];
                        return label + "\n{amount|" + formatCurrency(total.sales) + "}\n{units|" + formatNumber(total.qty) + " 台}";
                    }
                }
            },
            yAxis: [
                {
                    type: "value", name: "销售额", splitNumber: 4,
                    axisLabel: { color: CONFIG.colors.muted, formatter: formatCompactCurrency },
                    splitLine: { lineStyle: { color: "#e5eded", type: "dashed" } }
                },
                {
                    type: "value", name: "销量", splitNumber: 4,
                    axisLabel: { color: CONFIG.colors.muted, formatter: value => formatNumber(value) },
                    splitLine: { show: false }
                }
            ],
            series: [
                {
                    name: "销售额", type: "bar", barMaxWidth: 30,
                    itemStyle: { color: salesColor, borderRadius: [5, 5, 0, 0] },
                    tooltip: { valueFormatter: value => metricValue("sales", value) },
                    data: seriesValues("sales")
                },
                {
                    name: "销量", type: "line", yAxisIndex: 1, symbolSize: 7,
                    lineStyle: { width: 2.5, color: qtyColor }, itemStyle: { color: qtyColor },
                    tooltip: { valueFormatter: value => metricValue("qty", value) },
                    data: seriesValues("qty")
                }
            ]
        }, true);

        els.monthlySummaryBody.innerHTML = dashboard.monthlyRows.filter(row => row.monthKey.startsWith(year)).map(row => {
            if (!dashboard.reported.has(row.monthKey)) {
                return '<tr><td>' + row.monthKey + '</td><td colspan="7">无进货记录</td></tr>';
            }
            return [
                "<tr>",
                "<td>" + row.monthKey + "</td>",
                "<td>" + formatNumber(row.qty) + "</td>",
                "<td>" + formatCurrency(row.sales) + "</td>",
                "<td>" + renderDelta(row.qtyMoM) + "</td>",
                "<td>" + renderDelta(row.salesMoM) + "</td>",
                "<td>" + renderDelta(row.qtyYoY) + "</td>",
                "<td>" + renderDelta(row.salesYoY) + "</td>",
                "<td>" + (row.topSku.sales > 0 ? escapeHtml(row.topSku.sku) + " / " + formatCurrency(row.topSku.sales) : "—") + "</td>",
                "</tr>"
            ].join("");
        }).join("");
    }

    function getTrendableSkus(dashboard) {
        return dashboard.baseSkus;
    }

    function getSkuQtyTotal(dashboard, sku) {
        return sumMetrics(dashboard.skuMonthly[sku], dashboard.yearKeys?.[2026] || dashboard.monthKeys).qty;
    }

    function getDefaultSkuTrendSelection(dashboard) {
        return getTrendableSkus(dashboard)
            .filter(sku => sku !== CONFIG.adjustmentLabel && getSkuQtyTotal(dashboard, sku) > 0)
            .sort((left, right) => getSkuQtyTotal(dashboard, right) - getSkuQtyTotal(dashboard, left))
            .slice(0, SKU_MULTI_TREND_DEFAULT_LIMIT);
    }

    function getSelectedSkuTrendList(dashboard) {
        const channelKey = dashboard.channel.key;
        const hasStoredSelection = Object.prototype.hasOwnProperty.call(state.selectedSkuTrendByChannel, channelKey);
        const trendableSkus = getTrendableSkus(dashboard);

        if (!hasStoredSelection) {
            state.selectedSkuTrendByChannel[channelKey] = getDefaultSkuTrendSelection(dashboard);
        }

        const previousSelection = Array.isArray(state.selectedSkuTrendByChannel[channelKey])
            ? state.selectedSkuTrendByChannel[channelKey]
            : [];
        let nextSelection = previousSelection.filter(sku => trendableSkus.includes(sku));

        if (previousSelection.length && !nextSelection.length) {
            nextSelection = getDefaultSkuTrendSelection(dashboard);
        }

        state.selectedSkuTrendByChannel[channelKey] = nextSelection;
        return nextSelection;
    }

    function getSkuMonthlyShare(dashboard, sku, monthKey) {
        const qty = (dashboard.skuMonthly[sku][monthKey] || { qty: 0 }).qty;
        const total = (dashboard.monthlyTotals[monthKey] || { qty: 0 }).qty;
        // Use the full channel total, never just the currently selected SKUs.
        return total > 0 ? qty / total * 100 : null;
    }

    function buildAnnualSkuShareModel(dashboards) {
        const rows = SKU_ANNUAL_CHANNEL_ORDER.map(channelKey => {
            const dashboard = dashboards[channelKey];
            const quantities = {};
            Object.keys(dashboard.skuMonthly).forEach(sku => {
                if (!isBaseProductSku(sku)) return;
                quantities[sku] = sumMetrics(dashboard.skuMonthly[sku], dashboard.yearKeys[2026]).qty;
            });
            return {
                key: channelKey,
                label: dashboard.channel.label,
                latestMonthKey: dashboard.latestMonthKey,
                total: Object.values(quantities).reduce((sum, qty) => sum + qty, 0),
                quantities: quantities,
                isTotal: false
            };
        });

        const allSkus = Array.from(new Set(rows.flatMap(row => Object.keys(row.quantities))));
        const totalQuantities = {};
        allSkus.forEach(sku => {
            totalQuantities[sku] = rows.reduce((total, row) => total + (row.quantities[sku] || 0), 0);
        });
        const totalRow = {
            key: "natm",
            label: "NATM 总量",
            latestMonthKey: rows.reduce((latest, row) => {
                return !latest || monthIndex(row.latestMonthKey) > monthIndex(latest) ? row.latestMonthKey : latest;
            }, ""),
            total: rows.reduce((total, row) => total + row.total, 0),
            quantities: totalQuantities,
            isTotal: true
        };

        const visibleSkus = allSkus.filter(sku => {
            return rows.some(row => Math.abs(row.quantities[sku] || 0) > 1e-9);
        });

        return {
            rows: rows.concat(totalRow),
            skus: visibleSkus.sort((left, right) => {
                const qtyDiff = Math.abs(totalQuantities[right] || 0) - Math.abs(totalQuantities[left] || 0);
                return qtyDiff || left.localeCompare(right);
            }),
            totalRow: totalRow
        };
    }

    function getAnnualSkuShare(row, sku) {
        return row.total > 0 ? (row.quantities[sku] || 0) / row.total * 100 : null;
    }

    function renderAnnualSkuShare() {
        if (!els.skuAnnualShareChart || !els.skuAnnualShareBody || !Object.keys(state.dashboards).length) {
            return;
        }

        const model = buildAnnualSkuShareModel(state.dashboards);
        const rows = model.rows;
        const skus = model.skus;
        state.skuColors = new Map(skus.map((sku, index) => [sku, SKU_SHARE_PALETTE[index % SKU_SHARE_PALETTE.length]]));
        const totalRow = model.totalRow;
        const cutoffMonths = Array.from(new Set(rows.filter(row => !row.isTotal).map(row => row.latestMonthKey)));
        const cutoffCopy = cutoffMonths.length === 1
            ? "统计范围：2026-01 至 " + cutoffMonths[0]
            : "各渠道按自身最新月份统计：" + rows.filter(row => !row.isTotal).map(row => row.label + " " + row.latestMonthKey).join("、");

        els.skuAnnualShareDescription.textContent = cutoffCopy + " · 四渠道与 NATM 合计";
        els.skuAnnualTotalBadge.textContent = "NATM 总量 " + formatNumber(totalRow.total) + " 台";
        els.skuAnnualShareNote.textContent = "按各渠道耳机净销量计算。点击图例可隐藏型号，占比分母固定。";

        els.skuAnnualShareBody.innerHTML = skus.map(sku => {
            const cells = rows.map(row => {
                const qty = row.quantities[sku] || 0;
                const share = getAnnualSkuShare(row, sku);
                const className = row.isTotal ? " class=\"sku-annual-total-column\"" : "";
                return "<td" + className + ">" + formatNumber(qty) + " / " + (share === null ? "—" : formatNumber(share, 1) + "%") + "</td>";
            }).join("");
            return "<tr><td><strong>" + escapeHtml(sku) + "</strong></td>" + cells + "</tr>";
        }).join("");

        if (!state.charts.skuAnnualShare) {
            state.charts.skuAnnualShare = echarts.init(els.skuAnnualShareChart);
        }

        const series = skus.map((sku, skuIndex) => ({
            name: sku,
            type: "bar",
            stack: "annual-share",
            barWidth: 34,
            emphasis: { focus: "series" },
            itemStyle: { color: SKU_SHARE_PALETTE[skuIndex % SKU_SHARE_PALETTE.length] },
            label: {
                show: true,
                position: "inside",
                color: "#fff",
                fontSize: 10,
                fontWeight: 700,
                formatter: params => Math.abs(params.value) >= 5 ? formatNumber(params.value, 1) + "%" : ""
            },
            labelLayout: { hideOverlap: true },
            data: rows.map(row => ({
                value: getAnnualSkuShare(row, sku),
                qty: row.quantities[sku] || 0,
                itemStyle: row.isTotal ? { borderColor: "rgba(255,255,255,0.78)", borderWidth: 1 } : undefined
            }))
        }));
        const stackedBounds = rows.map((row, rowIndex) => series.reduce((bounds, item) => {
            const value = Number(item.data[rowIndex].value) || 0;
            bounds[value < 0 ? "min" : "max"] += value;
            return bounds;
        }, { min: 0, max: 0 }));

        state.charts.skuAnnualShare.setOption({
            animationDuration: 650,
            animationDelay: index => index * 12,
            legend: {
                type: "scroll",
                top: 0,
                left: 8,
                right: 8,
                data: skus,
                textStyle: { color: CONFIG.colors.muted }
            },
            tooltip: {
                trigger: "axis",
                axisPointer: { type: "shadow" },
                confine: true,
                formatter: params => {
                    if (!params.length) return "";
                    const row = rows[params[0].dataIndex];
                    const visibleItems = params
                        .filter(item => Math.abs(Number(item.data.qty) || 0) > 0)
                        .sort((left, right) => Math.abs(right.data.qty) - Math.abs(left.data.qty));
                    const detailRows = visibleItems.slice(0, 14).map(item => item.marker + escapeHtml(item.seriesName) + ": " +
                        formatNumber(item.data.qty, 1) + " 台 · " + formatNumber(item.value, 1) + "%");
                    if (visibleItems.length > 14) detailRows.push("其余 " + (visibleItems.length - 14) + " 个 SKU 请查看下方明细表");
                    return ["<strong>" + escapeHtml(row.label) + " · 2026 YTD</strong>",
                        "渠道总销量：" + formatNumber(row.total, 1) + " 台", ...detailRows].join("<br>");
                }
            },
            grid: { left: 80, right: 22, top: 56, bottom: 28 },
            xAxis: {
                type: "value",
                min: Math.floor((Math.min(0, ...stackedBounds.map(item => item.min)) + 1e-9) / 20) * 20,
                max: Math.ceil((Math.max(100, ...stackedBounds.map(item => item.max)) - 1e-9) / 20) * 20,
                axisLabel: { color: CONFIG.colors.muted, formatter: value => formatNumber(value) + "%" },
                splitLine: { lineStyle: { color: "rgba(23,32,51,0.08)" } }
            },
            yAxis: {
                type: "category",
                inverse: true,
                data: rows.map(row => row.label + "|" + formatNumber(row.total)),
                axisTick: { show: false },
                axisLine: { show: false },
                axisLabel: {
                    color: CONFIG.colors.ink,
                    margin: 16,
                    formatter: value => {
                        const parts = value.split("|");
                        const style = parts[0] === "NATM 总量" ? "total" : "channel";
                        return "{" + style + "|" + parts[0] + "}\n{qty|" + parts[1] + " 台}";
                    },
                    rich: {
                        channel: { color: CONFIG.colors.ink, fontSize: 13, fontWeight: 700, lineHeight: 18 },
                        total: { color: CONFIG.colors.qty, fontSize: 14, fontWeight: 800, lineHeight: 18 },
                        qty: { color: CONFIG.colors.muted, fontSize: 10, lineHeight: 15 }
                    }
                }
            },
            series: series
        }, true);
    }

    function renderSkuMultiTrend(dashboard) {
        if (!els.skuMultiTrendPanel || !els.skuMultiTrendControls || !els.skuMultiTrendChart) {
            return;
        }

        const trendableSkus = getTrendableSkus(dashboard);
        const selectedSkuSet = new Set(getSelectedSkuTrendList(dashboard));
        const selectedSkus = trendableSkus.filter(sku => selectedSkuSet.has(sku));
        const showShare = state.skuTrendView === "share";
        const palette = [
            "#0f766e", "#2563eb", "#b45309", "#b42318", "#7c3aed",
            "#0e7490", "#15803d", "#c2410c", "#be185d", "#4338ca",
            "#475569", "#8b5c24", "#0f5964", "#5b7040", "#a34367",
            "#6271a0", "#735046", "#596a7b", "#827035", "#876289"
        ];
        const colorForSku = sku => state.skuColors?.get(sku) || palette[trendableSkus.indexOf(sku) % palette.length];

        els.skuMultiTrendPanel.style.setProperty("--channel-accent", dashboard.channel.accent);
        els.skuMultiTrendTitle.textContent = showShare ? "SKU 月度销量占比" : "SKU 月度销量趋势";
        els.skuMultiTrendDescription.textContent = showShare
            ? "点击型号多选，悬停查看台数与占比。"
            : "点击型号多选，拖动底部滑条调整月份。";
        els.skuMultiTrendNote.textContent = showShare
            ? "按当月耳机净销量计算。销量为零或负数时省略占比。"
            : "仅显示耳机型号，保留型号内的负数调整。切换“显示占比”可查看同月各 SKU 的销量贡献。";
        els.skuMultiTrendPanel.querySelectorAll("[data-sku-trend-view]").forEach(button => {
            const active = button.dataset.skuTrendView === state.skuTrendView;
            button.classList.toggle("active", active);
            button.setAttribute("aria-pressed", String(active));
        });
        els.skuMultiTrendControls.innerHTML = trendableSkus.map(sku => {
            const isActive = selectedSkuSet.has(sku);
            return [
                "<button class=\"sku-trend-chip" + (isActive ? " active" : "") + "\" type=\"button\"",
                " data-sku-trend-toggle=\"" + escapeHtml(sku) + "\"",
                " aria-pressed=\"" + isActive + "\" style=\"--sku-color:" + colorForSku(sku) + "\"",
                " title=\"累计销量 " + formatNumber(getSkuQtyTotal(dashboard, sku)) + "\">",
                escapeHtml(sku),
                "</button>"
            ].join("");
        }).join("");

        if (!state.charts.skuMultiTrend) {
            state.charts.skuMultiTrend = echarts.init(els.skuMultiTrendChart);
            state.charts.skuMultiTrend.on("legendselectchanged", event => {
                state.selectedSkuTrendByChannel[state.activeChannelKey] = Object.keys(event.selected).filter(sku => event.selected[sku]);
                renderSkuMultiTrend(getActiveDashboard());
            });
        }

        const reported = dashboard.reported || new Set(Object.keys(dashboard.monthlyTotals));
        const previousZoom = ((state.charts.skuMultiTrend.getOption() || {}).dataZoom || [])[0];
        const defaultMonthCount = els.skuMultiTrendChart.clientWidth < 480 ? 4 : 12;
        const zoomStart = previousZoom ? previousZoom.start
            : Math.max(0, (dashboard.monthKeys.length - defaultMonthCount) / Math.max(1, dashboard.monthKeys.length - 1) * 100);

        const series = selectedSkus.map(sku => ({
            name: sku,
            type: showShare ? "bar" : "line",
            stack: showShare ? "monthly-share" : undefined,
            barMaxWidth: 52,
            smooth: true,
            symbol: "circle",
            symbolSize: selectedSkus.length > 8 ? 5 : 7,
            lineStyle: { width: selectedSkus.length > 8 ? 2 : 3 },
            emphasis: { focus: "series" },
            itemStyle: { color: colorForSku(sku) },
            label: {
                show: showShare,
                position: "inside",
                color: "#fff",
                fontSize: 10,
                formatter: params => Math.abs(params.value) >= 5 ? formatNumber(params.value, 1) + "%" : ""
            },
            labelLayout: { hideOverlap: true },
            data: dashboard.monthKeys.map(monthKey => showShare
                ? getSkuMonthlyShare(dashboard, sku, monthKey)
                : reported.has(monthKey) ? (dashboard.skuMonthly[sku][monthKey]?.qty ?? 0) : null)
        }));
        const stackedBounds = dashboard.monthKeys.map((monthKey, index) => series.reduce((bounds, item) => {
            const value = item.data[index] || 0;
            bounds[value < 0 ? "min" : "max"] += value;
            return bounds;
        }, { min: 0, max: 0 }));

        state.charts.skuMultiTrend.setOption({
            animationDuration: 500,
            color: palette,
            title: selectedSkus.length ? { show: false } : {
                text: "请选择 SKU",
                subtext: showShare ? "点击上方 SKU 标签或“全选”，查看月度销量占比。" : "点击上方 SKU 标签后，这里会显示对应月度销量折线。",
                left: "center",
                top: "center",
                textStyle: {
                    color: CONFIG.colors.ink,
                    fontSize: 18
                },
                subtextStyle: {
                    color: CONFIG.colors.muted,
                    fontSize: 12
                }
            },
            tooltip: {
                trigger: "axis",
                confine: true,
                axisPointer: { type: showShare ? "shadow" : "line" },
                formatter: function(params) {
                    if (!params.length) return "";
                    const monthKey = params[0].axisValue;
                    if (!reported.has(monthKey)) return escapeHtml(monthKey) + " · 无进货记录";
                    const total = (dashboard.monthlyTotals[monthKey] || { qty: 0 }).qty;
                    const rows = params.slice().sort((a, b) => (Number(b.value) || 0) - (Number(a.value) || 0)).map(item => {
                        const qty = (dashboard.skuMonthly[item.seriesName][monthKey] || { qty: 0 }).qty;
                        const share = getSkuMonthlyShare(dashboard, item.seriesName, monthKey);
                        return item.marker + escapeHtml(item.seriesName) + ": " + formatNumber(qty, 1) + " 台" +
                            (showShare ? " · " + (share === null ? "不计算占比" : formatNumber(share, 1) + "%") : "");
                    });
                    return [escapeHtml(monthKey) + " · " + escapeHtml(dashboard.channel.label),
                        "当月渠道总销量：" + formatNumber(total, 1) + " 台", ...rows].join("<br>");
                }
            },
            legend: {
                type: "scroll",
                top: 0,
                left: 10,
                right: 10,
                data: selectedSkus,
                textStyle: { color: CONFIG.colors.muted }
            },
            grid: { left: 54, right: 28, top: 58, bottom: 84 },
            dataZoom: [{
                type: "slider",
                start: zoomStart,
                end: previousZoom ? previousZoom.end : 100,
                bottom: 0,
                height: 22,
                borderColor: "transparent",
                fillerColor: "rgba(15,118,110,0.12)",
                textStyle: { color: CONFIG.colors.muted },
                brushSelect: false
            }],
            xAxis: {
                type: "category",
                data: dashboard.monthKeys,
                boundaryGap: showShare,
                axisLine: { lineStyle: { color: "rgba(23,32,51,0.15)" } },
                axisLabel: { color: CONFIG.colors.muted, rotate: dashboard.monthKeys.length > 20 ? 38 : 0 }
            },
            yAxis: {
                type: "value",
                name: showShare ? "销量占比" : "销量",
                min: showShare ? Math.floor((Math.min(0, ...stackedBounds.map(item => item.min)) + 1e-9) / 20) * 20 : undefined,
                max: showShare ? Math.ceil((Math.max(100, ...stackedBounds.map(item => item.max)) - 1e-9) / 20) * 20 : undefined,
                axisLabel: {
                    color: CONFIG.colors.muted,
                    formatter: function(value) {
                        return formatNumber(value) + (showShare ? "%" : "");
                    }
                },
                splitLine: { lineStyle: { color: "rgba(23,32,51,0.08)" } }
            },
            series: series
        }, true);
    }

    function renderSkuTrend(dashboard) {
        const selectedSku = state.selectedSkuByChannel[dashboard.channel.key];
        if (!selectedSku) {
            state.charts.skuTrend?.clear();
            return;
        }

        if (!state.charts.skuTrend) {
            state.charts.skuTrend = echarts.init(document.getElementById("skuTrendChart"));
        }

        const metric = state.selectedMetric;
        const series = dashboard.monthKeys.map(key => dashboard.reported.has(key) ? dashboard.skuMonthly[selectedSku][key][metric] : null);
        const yoySeries = dashboard.monthKeys.map(monthKey => {
            if (!dashboard.reported.has(monthKey)) return null;
            const current = dashboard.skuMonthly[selectedSku][monthKey][metric];
            const previous = (dashboard.skuMonthly[selectedSku][sameMonthLastYearKey(monthKey)] || { qty: 0, sales: 0 })[metric];
            const growth = calculateGrowth(current, previous);
            return Number.isFinite(growth) ? Number((growth * 100).toFixed(1)) : null;
        });

        state.charts.skuTrend.setOption({
            animationDuration: 500,
            color: [dashboard.channel.accent, CONFIG.colors.yoy],
            tooltip: {
                trigger: "axis"
            },
            legend: {
                top: 0,
                textStyle: { color: CONFIG.colors.muted }
            },
            grid: { left: 54, right: 72, top: 42, bottom: 46 },
            xAxis: {
                type: "category",
                data: dashboard.monthKeys,
                axisLine: { lineStyle: { color: "rgba(23,32,51,0.15)" } },
                axisLabel: { color: CONFIG.colors.muted, rotate: dashboard.monthKeys.length > 20 ? 38 : 0 }
            },
            yAxis: [
                {
                    type: "value",
                    name: metric === "sales" ? "销售额" : "销量",
                    axisLabel: {
                        color: CONFIG.colors.muted,
                        formatter: function(value) {
                            return metric === "sales" ? formatCurrency(value, 0) : formatNumber(value);
                        }
                    },
                    splitLine: { lineStyle: { color: "rgba(23,32,51,0.08)" } }
                },
                {
                    type: "value",
                    name: "同比%",
                    axisLabel: {
                        color: CONFIG.colors.muted,
                        formatter: function(value) {
                            return value + "%";
                        }
                    },
                    splitLine: { show: false }
                }
            ],
            series: [
                {
                    name: selectedSku + " " + (metric === "sales" ? "销售额" : "销量"),
                    tooltip: { valueFormatter: value => metricValue(metric, value) },
                    type: "bar",
                    barMaxWidth: 26,
                    itemStyle: { borderRadius: [10, 10, 0, 0] },
                    data: series
                },
                {
                    name: "同比%",
                    tooltip: { valueFormatter: value => Number.isFinite(value) ? value + "%" : "—" },
                    type: "line",
                    yAxisIndex: 1,
                    smooth: true,
                    symbolSize: 8,
                    lineStyle: { width: 3 },
                    data: yoySeries
                }
            ]
        });
    }

    function renderSkuDetailTable(dashboard) {
        const selectedSku = state.selectedSkuByChannel[dashboard.channel.key];
        if (!selectedSku) {
            els.skuDetailBody.innerHTML = "";
            return;
        }

        els.skuDetailBody.innerHTML = dashboard.monthKeys.map(monthKey => {
            if (!dashboard.reported.has(monthKey)) {
                return '<tr><td>' + monthKey + '</td><td colspan="6">无进货记录</td></tr>';
            }
            const current = dashboard.skuMonthly[selectedSku][monthKey];
            const previous = dashboard.skuMonthly[selectedSku][previousMonthKey(monthKey)] || { qty: 0, sales: 0 };
            const lastYear = dashboard.skuMonthly[selectedSku][sameMonthLastYearKey(monthKey)] || { qty: 0, sales: 0 };
            return [
                "<tr>",
                "<td>" + monthKey + "</td>",
                "<td>" + formatNumber(current.qty) + "</td>",
                "<td>" + formatCurrency(current.sales) + "</td>",
                "<td>" + renderDelta(calculateGrowth(current.qty, previous.qty)) + "</td>",
                "<td>" + renderDelta(calculateGrowth(current.sales, previous.sales)) + "</td>",
                "<td>" + renderDelta(calculateGrowth(current.qty, lastYear.qty)) + "</td>",
                "<td>" + renderDelta(calculateGrowth(current.sales, lastYear.sales)) + "</td>",
                "</tr>"
            ].join("");
        }).join("");
    }

    function setStatus(text, tone) {
        els.statusBadge.textContent = text;
        els.statusBadge.className = "status-badge " + tone;
    }

    const subviews = {
        promoSection: ["sharedCalendar", "promoCalendarPanel"],
        matrixSection: ["skuMultiTrendPanel", "skuSummarySection", "skuTrendSection"],
        businessSection: ["businessOverviewGrid", "fullProductMixPanel", "channelStrategyGrid"],
        planSection: ["launchAndPop", "businessSupportGrid"],
        actionSection: ["topActionGrid", "executionSection"]
    };

    function route() {
        const requested = location.hash.slice(1);
        const aliases = {
            summarySection: "overviewSection", activeChannelSection: "monthlySection",
            insightSection: "monthlySection", kpiGrid: "overviewSection",
            skuAnnualShareBlock: "matrixSection", skuMatrixTable: "skuSummarySection",
            popPlanPanel: "planSection", launchPlanPanel: "planSection"
        };
        const view = Object.hasOwn(aliases, requested) ? aliases[requested] : requested;
        const section = Object.keys(subviews).find(key => subviews[key].includes(view)) || view;
        const page = byId(section)?.classList.contains("view") ? section : "overviewSection";
        return { page, part: subviews[page]?.includes(view) ? view : subviews[page]?.[0] };
    }

    function visibleTodos() {
        const module = findActionModule(ACTION_TODO_MODULE_ID);
        return (module?.rows || []).filter(item => matchesChannel(item.channel));
    }

    function matchesChannel(label) {
        if (state.activeChannelKey === "all") return true;
        const value = String(label || "").trim().toLowerCase();
        return !value || ["全部", "通用", "natm", "all"].includes(value) || value.includes(state.activeChannelKey);
    }

    function renderNavigation(page, part) {
        const active = getChannelConfig(state.activeChannelKey);
        const shared = part === "sharedCalendar" || page === "marketingSection";
        byId("scopeLabel").textContent = shared ? "四渠道共用" : page === "planSection" ? "全渠道计划" :
            active.key === "all" ? "全部渠道" : active.label;
        const hideSales = page === "promoSection" || page === "marketingSection" || page === "popUpdates";
        els.statusBadge.hidden = hideSales;
        els.refreshBtn.hidden = hideSales;
        byId("salesFooter").hidden = hideSales;
        byId("taskCount").textContent = visibleTodos().length;
        document.querySelectorAll("#workspaceNav a").forEach(link => {
            const current = link.hash === "#" + page;
            link.setAttribute("aria-current", current ? "page" : "false");
            if (current) byId("pageTitle").textContent = link.querySelector("span").textContent;
        });
        byId("periodField").hidden = hideSales || ["actionSection", "planSection"].includes(page) || part === "channelStrategyGrid";
        byId("dataNotice").hidden = !byId("dataNotice").textContent || byId("periodField").hidden;
        byId("salesBasis").hidden = byId("periodField").hidden;
        if (page === "returnsSection" && state.returnYear !== "2026") {
            byId("periodField").hidden = true;
            byId("dataNotice").hidden = !state.returnsFailed && !state.failed.length;
        }
        document.querySelector(".channel-picker").hidden = shared || page === "planSection";
        els.sidebarChannelSwitch.querySelectorAll("button").forEach(button => {
            button.setAttribute("aria-pressed", String(button.dataset.choose === active.key));
        });
        if (part) {
            subviews[page].forEach(id => { byId(id).hidden = id !== part; });
            byId(page).querySelectorAll(".subnav a").forEach((link, index) => {
                link.setAttribute("aria-current", subviews[page][index] === part ? "page" : "false");
            });
        }
    }

    function renderPage() {
        const { page, part } = route();
        renderNavigation(page, part);
        const dashboard = getActiveDashboard();
        const needsSales = byId(page).hasAttribute("data-sales") || part === "fullProductMixPanel";
        const unavailable = needsSales && !dashboard;
        const loading = byId("loadingView");
        loading.hidden = !unavailable;
        document.querySelectorAll(".view").forEach(view => { view.hidden = view.id !== page || unavailable; });
        if (unavailable) {
            loading.textContent = state.loading ? "正在读取销售明细…" : "当前范围数据暂缺，请刷新或选择已同步的渠道。";
            return;
        }
        if (page === "overviewSection") renderOverview(dashboard);
        if (page === "returnsSection") renderReturnAnalysis(dashboard);
        if (page === "monthlySection") {
            renderMonthlyOverview(dashboard);
            renderAnnualBreakdown(dashboard);
            renderInsights(dashboard);
        }
        if (page === "matrixSection") {
            if (part === "skuMultiTrendPanel") {
                byId("skuAnnualShareBlock").hidden = !state.dashboards.all;
                if (state.dashboards.all) renderAnnualSkuShare();
                renderSkuMultiTrend(dashboard);
            } else if (part === "skuSummarySection") {
                renderSkuTables();
            } else {
                populateSkuSelector(dashboard);
                renderSkuTrend(dashboard);
                renderSkuDetailTable(dashboard);
            }
        }
        if (part === "businessOverviewGrid") renderBusinessOverview();
        if (part === "channelStrategyGrid") renderChannelStrategyGrid();
        if (part === "fullProductMixPanel") renderFullProductMixPanel();
        if (part === "topActionGrid") renderTopActionGrid();
        if (part === "executionSection") renderExecutionGrid();
        if (part === "promoCalendarPanel") renderPromoCalendarPanel();
        if (part === "launchAndPop") renderLaunchPlanPanel();
        if (part === "launchAndPop" || page === "popUpdates") renderPopPlanPanel();
        if (part === "businessSupportGrid") renderBusinessSupportGrid();
        resizeCharts();
    }

    function resizeCharts() {
        for (const chart of Object.values(state.charts)) {
            const node = chart.getDom();
            if (node.clientWidth && (node.clientWidth !== chart.getWidth() || node.clientHeight !== chart.getHeight())) {
                chart.resize();
                if (chart === state.charts.monthlyOverview && getActiveDashboard()) renderMonthlyOverview(getActiveDashboard());
            }
        }
    }

    function selectMetric(groupId, value) {
        byId(groupId).querySelectorAll("button").forEach(button => {
            const active = (button.dataset.metric || button.dataset.mode) === value;
            button.classList.toggle("active", active);
            button.setAttribute("aria-pressed", String(active));
        });
    }

    function setActiveChannel(key) {
        state.activeChannelKey = getChannelConfig(key).key;
        const url = new URL(location.href);
        if (key === "all") url.searchParams.delete("channel");
        else url.searchParams.set("channel", key);
        history.replaceState(null, "", url);
        renderPage();
    }

    function navigate() {
        const key = new URL(location.href).searchParams.get("channel");
        state.activeChannelKey = getChannelConfig(key).key;
        renderPage();
        if (route().part === "sharedCalendar") loadCalendar();
        const anchor = location.hash.slice(1);
        if (["summarySection", "insightSection", "popPlanPanel", "skuMatrixTable"].includes(anchor)) {
            byId(anchor)?.scrollIntoView();
        } else {
            window.scrollTo(0, 0);
        }
        const current = document.querySelector('#workspaceNav [aria-current="page"]');
        if (current && byId("workspaceNav").scrollWidth > byId("workspaceNav").clientWidth) {
            byId("workspaceNav").scrollLeft = current.offsetLeft - 30;
        }
    }

    function initNavigation() {
        for (const [id, sheet] of [["sheetLink", CONFIG.sheets.sales], ["returnsLink", CONFIG.sheets.returns], ["returnSource", CONFIG.sheets.returns]]) {
            byId(id).href = "https://docs.google.com/spreadsheets/d/" + CONFIG.workbookId + "/edit#gid=" + sheet.gid;
        }
        for (const id of ["returnMetric", "returnLevel", "returnYear"]) {
            byId(id).addEventListener("click", event => {
                const button = event.target.closest("[data-mode]");
                if (!button) return;
                state[id] = button.dataset.mode;
                if (id === "returnYear") renderPage();
                else renderReturnAnalysis(getActiveDashboard());
            });
        }
        byId("refreshCalendar").addEventListener("click", loadCalendar);
        byId("calendarYear").addEventListener("change", event => {
            calendar.year = event.target.value;
            calendar.month = "all";
            renderCalendar();
        });
        byId("calendarMonths").addEventListener("click", event => {
            const button = event.target.closest("[data-period]");
            if (!button) return;
            calendar.month = button.dataset.period;
            renderCalendar();
            byId("calendarMonths").querySelector('[aria-pressed="true"]').focus({ preventScroll: true });
        });
        byId("calendarSearch").addEventListener("input", renderCalendarTable);
        els.sidebarChannelSwitch.innerHTML = [totalChannel, ...CONFIG.channels].map(channel =>
            '<button data-choose="' + channel.key + '" style="' + channelStyle(channel) + '"><i></i>' +
            (channel.key === "all" ? "全部渠道" : channel.label) + '</button>').join("");
        window.addEventListener("hashchange", navigate);
        window.addEventListener("resize", resizeCharts);
        byId("cutoff").addEventListener("change", event => {
            state.cutoff = event.target.value;
            applyCutoff();
        });
        byId("monthYear").addEventListener("change", () => renderMonthlyOverview(getActiveDashboard()));
        byId("skuSearch").addEventListener("input", renderSkuTables);
        byId("matrixYear").addEventListener("change", renderSkuTables);
        selectMetric("compareMetricToggle", state.compareMetric);
        selectMetric("summaryMetricToggle", state.compareMetric);
        selectMetric("metricToggle", state.selectedMetric);
        selectMetric("summaryMode", state.summaryMode);
        document.addEventListener("click", event => {
            const channel = event.target.closest("[data-choose]");
            if (channel) setActiveChannel(channel.dataset.choose);
            const summary = event.target.closest("[data-mode]");
            const details = event.target.closest("[data-return-details]");
            if (details || (summary && byId("summaryMode").contains(summary))) {
                state.summaryMode = details ? "returns" : summary.dataset.mode;
                selectMetric("summaryMode", state.summaryMode);
                renderChannelComparison();
                if (details) {
                    byId("summaryMode").querySelector('[data-mode="returns"]').focus({ preventScroll: true });
                    byId("summarySection").scrollIntoView({ block: "center" });
                }
            }
            const preview = event.target.closest("[data-preview]");
            if (preview) openActionEditor(ACTION_TODO_MODULE_ID, preview.dataset.preview);
            const detail = event.target.closest("[data-detail]");
            if (detail) {
                state.selectedSkuByChannel[state.activeChannelKey] = detail.dataset.detail;
                state.selectedMetric = detail.dataset.metric || state.selectedMetric;
                selectMetric("metricToggle", state.selectedMetric);
            }
            const metric = event.target.closest(".metric-toggle [data-metric]");
            if (metric) {
                if (metric.closest("#compareMetricToggle, #summaryMetricToggle")) {
                    state.compareMetric = metric.dataset.metric;
                    selectMetric("compareMetricToggle", state.compareMetric);
                    selectMetric("summaryMetricToggle", state.compareMetric);
                    renderOverview(getActiveDashboard());
                } else {
                    state.selectedMetric = metric.dataset.metric;
                    selectMetric("metricToggle", state.selectedMetric);
                    renderSkuTables();
                }
            }
        });
    }

    if (els.topActionGrid) {
        els.topActionGrid.addEventListener("click", event => {
            const addButton = event.target.closest("[data-action-add]");
            if (addButton) {
                addActionItem(addButton.dataset.actionAdd);
                return;
            }

            const completeButton = event.target.closest("[data-action-complete][data-action-module]");
            if (completeButton) {
                completeActionItem(completeButton.dataset.actionModule, completeButton.dataset.actionComplete);
                return;
            }

            const editButton = event.target.closest("[data-action-edit][data-action-module]");
            if (editButton) {
                editActionItem(editButton.dataset.actionModule, editButton.dataset.actionEdit);
                return;
            }

            const deleteButton = event.target.closest("[data-action-delete][data-action-module]");
            if (deleteButton) {
                deleteActionItem(deleteButton.dataset.actionModule, deleteButton.dataset.actionDelete);
                return;
            }

            const restoreButton = event.target.closest("[data-history-restore]");
            if (restoreButton) {
                restoreHistoryItem(restoreButton.dataset.historyRestore);
                return;
            }

            const historyDeleteButton = event.target.closest("[data-history-delete]");
            if (historyDeleteButton) {
                deleteHistoryItem(historyDeleteButton.dataset.historyDelete);
                return;
            }

            const clearButton = event.target.closest("[data-history-clear]");
            if (clearButton) {
                clearActionHistory();
                return;
            }

            const deletedRestoreButton = event.target.closest("[data-deleted-restore]");
            if (deletedRestoreButton) {
                restoreDeletedItem(deletedRestoreButton.dataset.deletedRestore);
                return;
            }

            const deletedDeleteButton = event.target.closest("[data-deleted-delete]");
            if (deletedDeleteButton) {
                deleteDeletedItem(deletedDeleteButton.dataset.deletedDelete);
                return;
            }

            const deletedClearButton = event.target.closest("[data-deleted-clear]");
            if (deletedClearButton) {
                clearDeletedActions();
            }
        });
    }

    if (els.actionEditorForm) {
        els.actionEditorForm.addEventListener("submit", submitActionEditorForm);
    }

    if (els.actionEditor) {
        els.actionEditor.addEventListener("click", event => {
            const closeButton = event.target.closest("[data-action-editor-close]");
            if (closeButton) {
                closeActionEditor();
            }
        });
    }

    if (els.requestPlanEditorForm) {
        els.requestPlanEditorForm.addEventListener("submit", submitRequestPlanEditorForm);
    }

    if (els.requestPlanEditor) {
        els.requestPlanEditor.addEventListener("click", event => {
            const closeButton = event.target.closest("[data-request-editor-close]");
            if (closeButton) {
                closeRequestPlanEditor();
            }
        });
    }

    if (els.popPlanEditorForm) {
        els.popPlanEditorForm.addEventListener("submit", submitPopPlanEditorForm);
    }

    if (els.popPlanEditor) {
        els.popPlanEditor.addEventListener("click", event => {
            const closeButton = event.target.closest("[data-pop-editor-close]");
            if (closeButton) {
                closePopPlanEditor();
            }
        });
    }

    if (els.popPlanTypeInput) {
        els.popPlanTypeInput.addEventListener("change", event => {
            const nextType = event.target.value || "combo";
            if (els.popPlanEditor) {
                els.popPlanEditor.classList.toggle("is-combo", nextType === "combo");
                els.popPlanEditor.classList.toggle("is-update", nextType !== "combo");
            }
        });
    }

    if (els.businessSupportGrid) {
        els.businessSupportGrid.addEventListener("click", event => {
            const addButton = event.target.closest("[data-request-add]");
            if (addButton) {
                openRequestPlanEditor();
                return;
            }

            const editButton = event.target.closest("[data-request-edit]");
            if (editButton) {
                openRequestPlanEditor(editButton.dataset.requestEdit);
                return;
            }

            const deleteButton = event.target.closest("[data-request-delete]");
            if (deleteButton) {
                deleteRequestPlanRow(deleteButton.dataset.requestDelete);
            }
        });
    }

    if (els.popPlanPanel) {
        const visitPhotos = [...byId("bsmPopVisit").querySelectorAll("a")];
        const viewer = byId("popPhotoViewer");
        let photoIndex = 0;
        function showPhoto(index) {
            photoIndex = (index + visitPhotos.length) % visitPhotos.length;
            const link = visitPhotos[photoIndex];
            const image = viewer.querySelector("img");
            image.src = link.href;
            image.alt = link.querySelector("img").alt;
            byId("popPhotoTitle").textContent = (photoIndex + 1) + " / " + visitPhotos.length + " · " + link.textContent.trim();
        }
        visitPhotos.forEach((link, index) => link.addEventListener("click", event => {
            if (!viewer.showModal || event.ctrlKey || event.metaKey || event.shiftKey || event.altKey) return;
            event.preventDefault();
            showPhoto(index);
            viewer.showModal();
        }));
        viewer.addEventListener("click", event => {
            if (event.target === viewer || event.target.hasAttribute("data-close-photo")) viewer.close();
            if (event.target.dataset.step) showPhoto(photoIndex + Number(event.target.dataset.step));
        });
        viewer.addEventListener("keydown", event => {
            if (event.key === "ArrowLeft") showPhoto(photoIndex - 1);
            if (event.key === "ArrowRight") showPhoto(photoIndex + 1);
        });

        els.popPlanPanel.addEventListener("click", event => {
            const addButton = event.target.closest("[data-pop-add]");
            if (addButton) {
                openPopPlanEditor(addButton.dataset.popAdd || "combo");
                return;
            }

            const comboEditButton = event.target.closest("[data-pop-edit-combo]");
            if (comboEditButton) {
                openPopPlanEditor("combo", comboEditButton.dataset.popEditCombo);
                return;
            }

            const updateEditButton = event.target.closest("[data-pop-edit-update]");
            if (updateEditButton) {
                openPopPlanEditor("update", updateEditButton.dataset.popEditUpdate);
                return;
            }

            const comboDeleteButton = event.target.closest("[data-pop-delete-combo]");
            if (comboDeleteButton) {
                deletePopPlanRow("combo", comboDeleteButton.dataset.popDeleteCombo);
                return;
            }

            const updateDeleteButton = event.target.closest("[data-pop-delete-update]");
            if (updateDeleteButton) {
                deletePopPlanRow("update", updateDeleteButton.dataset.popDeleteUpdate);
            }
        });
    }

    document.addEventListener("keydown", event => {
        if (event.key === "Escape" && els.actionEditor && !els.actionEditor.hidden) {
            closeActionEditor();
        }
        if (event.key === "Escape" && els.requestPlanEditor && !els.requestPlanEditor.hidden) {
            closeRequestPlanEditor();
        }
        if (event.key === "Escape" && els.popPlanEditor && !els.popPlanEditor.hidden) {
            closePopPlanEditor();
        }
    });

    els.promoCalendarPanel.addEventListener("click", event => {
        const monthButton = event.target.closest("[data-promo-month]");
        if (monthButton) {
            const nextMonth = monthButton.dataset.promoMonth || "all";
            if (state.selectedPromoMonth !== nextMonth) {
                state.selectedPromoMonth = nextMonth;
                renderPromoCalendarPanel();
            }
            return;
        }
    });
    els.fullProductMixPanel.addEventListener("change", event => {
        if (event.target.id !== "mixRange") return;
        state.includePriorMix = event.target.value === "history";
        renderFullProductMixPanel();
        byId("mixRange").focus({ preventScroll: true });
    });
    els.fullProductMixPanel.addEventListener("click", event => {
        const button = event.target.closest("[data-mix-channel][data-mix-base]");
        if (!button) {
            return;
        }
        const key = mixExpansionKey(button.dataset.mixChannel, button.dataset.mixBase);
        const expanded = !state.expandedMixBases[key];
        state.expandedMixBases[key] = expanded;
        button.setAttribute("aria-expanded", String(expanded));
        button.textContent = expanded ? "收起" : "展开";
        let next = button.closest("tr").nextElementSibling;
        while (next?.classList.contains("mix-detail-row")) {
            next.classList.toggle("is-hidden", !expanded);
            next = next.nextElementSibling;
        }
    });

    if (els.skuMultiTrendPanel) {
        els.skuMultiTrendPanel.addEventListener("click", event => {
            const dashboard = getActiveDashboard();
            if (!dashboard) {
                return;
            }

            const channelKey = dashboard.channel.key;
            const viewButton = event.target.closest("[data-sku-trend-view]");
            if (viewButton) {
                state.skuTrendView = viewButton.dataset.skuTrendView === "qty" ? "qty" : "share";
                renderSkuMultiTrend(dashboard);
                return;
            }
            const allButton = event.target.closest("[data-sku-trend-all]");
            if (allButton) {
                state.selectedSkuTrendByChannel[channelKey] = getTrendableSkus(dashboard).slice();
                renderSkuMultiTrend(dashboard);
                return;
            }
            const topButton = event.target.closest("[data-sku-trend-preset]");
            if (topButton) {
                state.selectedSkuTrendByChannel[channelKey] = getDefaultSkuTrendSelection(dashboard);
                renderSkuMultiTrend(dashboard);
                return;
            }

            const clearButton = event.target.closest("[data-sku-trend-clear]");
            if (clearButton) {
                state.selectedSkuTrendByChannel[channelKey] = [];
                renderSkuMultiTrend(dashboard);
                return;
            }

            const chip = event.target.closest("[data-sku-trend-toggle]");
            if (!chip) {
                return;
            }

            const sku = chip.dataset.skuTrendToggle;
            const currentSelection = getSelectedSkuTrendList(dashboard).slice();
            const existingIndex = currentSelection.indexOf(sku);
            if (existingIndex >= 0) {
                currentSelection.splice(existingIndex, 1);
            } else {
                currentSelection.push(sku);
            }
            state.selectedSkuTrendByChannel[channelKey] = currentSelection;
            renderSkuMultiTrend(dashboard);
        });
    }

    els.skuSelect.addEventListener("change", event => {
        const dashboard = getActiveDashboard();
        if (!dashboard) {
            return;
        }
        state.selectedSkuByChannel[dashboard.channel.key] = event.target.value;
        renderSkuTrend(dashboard);
        renderSkuDetailTable(dashboard);
    });

    els.skuMetricSelect.addEventListener("change", event => {
        state.selectedMetric = event.target.value;
        selectMetric("metricToggle", state.selectedMetric);
        const dashboard = getActiveDashboard();
        if (dashboard) renderSkuTrend(dashboard);
    });
    els.refreshBtn.addEventListener("click", loadData);

    initNavigation();
    navigate();
    loadData().catch(error => {
        console.error(error);
        setStatus("加载失败", "error");
        byId("dataNotice").hidden = false;
        byId("dataNotice").textContent = "销售数据加载失败，请刷新重试。";
    });
})();
