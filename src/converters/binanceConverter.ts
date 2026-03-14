import * as fs from "fs";
import * as path from "path";
import * as XLSX from "xlsx";
import dayjs from "dayjs";
import { parse } from "csv-parse";
import { AbstractConverter } from "./abstractconverter";
import { SecurityService } from "../securityService";
import { BinanceRecord } from "../models/binanceRecord";
import { GhostfolioExport } from "../models/ghostfolioExport";
import YahooFinanceRecord from "../models/yahooFinanceRecord";
import { GhostfolioOrderType } from "../models/ghostfolioOrderType";
import { getTags } from "../helpers/tagHelpers";

export class BinanceConverter extends AbstractConverter {

    constructor(securityService: SecurityService) {
        super(securityService);
    }

    /**
     * @inheritdoc
     * For .xlsx files reads binary and converts first sheet to CSV in memory; otherwise delegates to parent (UTF-8).
     */
    public readAndProcessFile(inputFile: string, successCallback: CallableFunction, errorCallback: CallableFunction): void {
        if (!fs.existsSync(inputFile)) {
            return errorCallback(new Error(`File ${inputFile} does not exist!`));
        }
        const ext = path.extname(inputFile).toLowerCase();
        if (ext === ".xlsx") {
            const buffer = fs.readFileSync(inputFile);
            const workbook = XLSX.read(buffer, { type: "buffer" });
            const firstSheetName = workbook.SheetNames[0];
            if (!firstSheetName) {
                return errorCallback(new Error("No sheet in workbook"));
            }
            const sheet = workbook.Sheets[firstSheetName];
            const csvString = XLSX.utils.sheet_to_csv(sheet);
            this.processFileContents(csvString, successCallback, errorCallback);
            return;
        }
        const contents = fs.readFileSync(inputFile, "utf-8");
        this.processFileContents(contents, successCallback, errorCallback);
    }

    /**
     * @inheritdoc
     */
    protected processHeaders(_input: string): string[] {
        return ["userId", "timeUtc", "account", "operation", "coin", "change", "remark"];
    }

    /**
     * @inheritdoc
     */
    public isIgnoredRecord(record: BinanceRecord): boolean {
        const op = (record.operation || "").toLowerCase();
        if (op === "deposit" || op === "withdraw") return true;
        if (op.includes("subscription") || op.includes("redemption")) return true;
        return false;
    }

    /**
     * Build set of "timeUtc|coin" keys for pairs that have same time, same coin, and change sum 0 (ignore both).
     */
    private buildIgnoreSameTimeSameCoinSet(records: BinanceRecord[]): Set<string> {
        const set = new Set<string>();
        const byTime = new Map<string, BinanceRecord[]>();
        for (const r of records) {
            const key = String(r.timeUtc || "").trim();
            if (!byTime.has(key)) byTime.set(key, []);
            byTime.get(key).push(r);
        }
        for (const [, group] of byTime) {
            if (group.length !== 2) continue;
            const [a, b] = group;
            if (a.coin !== b.coin) continue;
            const sum = (a.change || 0) + (b.change || 0);
            if (Math.abs(sum) > 1e-10) continue;
            set.add(`${a.timeUtc}|${a.coin}`);
        }
        return set;
    }

    /**
     * Build map of timeUtc -> { pos, neg } for conversion pairs (same time, 2 records, different coins, one positive one negative change).
     */
    private buildConversionPairs(records: BinanceRecord[]): Map<string, { pos: BinanceRecord; neg: BinanceRecord }> {
        const map = new Map<string, { pos: BinanceRecord; neg: BinanceRecord }>();
        const byTime = new Map<string, BinanceRecord[]>();
        for (const r of records) {
            const key = String(r.timeUtc || "").trim();
            if (!byTime.has(key)) byTime.set(key, []);
            byTime.get(key).push(r);
        }
        for (const [timeUtc, group] of byTime) {
            if (group.length !== 2) continue;
            const [a, b] = group;
            if (a.coin === b.coin) continue;
            const pos = (a.change > 0 ? a : b);
            const neg = (a.change > 0 ? b : a);
            if (pos.change <= 0 || neg.change >= 0) continue;
            map.set(timeUtc, { pos, neg });
        }
        return map;
    }

    /**
     * Look up a security with fallback to a reversed symbol pair.
     */
    private async findSecurityWithFallback(primarySymbol: string, fallbackSymbol: string, rowIdx: number): Promise<YahooFinanceRecord | null> {
        let security: YahooFinanceRecord;
        try {
            security = await this.securityService.getSecurity(null, primarySymbol, null, null, this.progress);
        } catch (e) {
            this.logQueryError(primarySymbol, rowIdx + 2);
            return null;
        }
        if (!security) {
            this.progress.log(`[i] No result found for ${primarySymbol}! Looking for reverse ${fallbackSymbol}..\n`);
            try {
                security = await this.securityService.getSecurity(null, fallbackSymbol, null, null, this.progress);
            } catch (e) {
                this.logQueryError(fallbackSymbol, rowIdx + 2);
                return null;
            }
        }
        if (!security) {
            this.progress.log(`[i] No result found for ${primarySymbol} or ${fallbackSymbol}! Please add this manually..\n`);
            return null;
        }
        return security;
    }

    /**
     * Parse change value (European format: space thousands, comma decimal).
     */
    private parseChange(value: string): number {
        if (value === "" || value === undefined || value === null) {
            return 0;
        }
        const normalized = String(value).replace(/\s/g, "").replace(/,/g, ".");
        return parseFloat(normalized) || 0;
    }

    /**
     * @inheritdoc
     */
    public processFileContents(input: string, successCallback: CallableFunction, errorCallback: CallableFunction): void {

        parse(input, {
            delimiter: ",",
            fromLine: 2,
            columns: this.processHeaders(input),
            cast: (columnValue, context) => {
                if (context.column === "change") {
                    return this.parseChange(columnValue);
                }
                return columnValue;
            }
        }, async (err, records: BinanceRecord[]) => {

            try {
                if (err || records === undefined || records.length === 0) {
                    let errorMsg = "An error occurred while parsing!";
                    if (err) {
                        errorMsg += ` Details: ${err.message}`;
                    }
                    return errorCallback(new Error(errorMsg));
                }

                console.log("[i] Read CSV file. Start processing..");
                const result: GhostfolioExport = {
                    meta: { date: new Date(), version: "v0" },
                    activities: []
                };

                const ignoreSameTimeSameCoinSet = this.buildIgnoreSameTimeSameCoinSet(records);
                const conversionPairs = this.buildConversionPairs(records);
                const processedConversionTimes = new Set<string>();

                const bar1 = this.progress.create(records.length, 0);

                for (let idx = 0; idx < records.length; idx++) {
                    const record = records[idx];
                    if (this.isIgnoredRecord(record)) {
                        bar1.increment();
                        continue;
                    }
                    const ignoreKey = `${record.timeUtc}|${record.coin}`;
                    if (ignoreSameTimeSameCoinSet.has(ignoreKey)) {
                        bar1.increment();
                        continue;
                    }
                    const timeKey = String(record.timeUtc || "").trim();
                    const pair = conversionPairs.get(timeKey);
                    if (pair) {
                        if (!processedConversionTimes.has(timeKey)) {
                            processedConversionTimes.add(timeKey);
                            const transactionDate = dayjs(record.timeUtc);
                            const formattedDate = transactionDate.format("YYYY-MM-DDTHH:mm:ssZ");

                            // SELL: the coin that was spent (negative change)
                            const sellSymbol = `${pair.neg.coin}-USD`;
                            const sellSecurity = await this.findSecurityWithFallback(sellSymbol, `USD-${pair.neg.coin}`, idx);
                            if (!sellSecurity) {
                                bar1.increment();
                                continue;
                            }
                            const sellPrice = await this.securityService.getHistoricalPrice(sellSecurity.symbol, transactionDate.toDate());
                            if (sellPrice === null) {
                                this.progress.log(`[i] No historical price found for ${sellSecurity.symbol}! Please add this manually..\n`);
                                bar1.increment();
                                continue;
                            }

                            // BUY: the coin that was received (positive change)
                            const buySymbol = `${pair.pos.coin}-USD`;
                            const buySecurity = await this.findSecurityWithFallback(buySymbol, `USD-${pair.pos.coin}`, idx);
                            if (!buySecurity) {
                                bar1.increment();
                                continue;
                            }
                            const buyPrice = await this.securityService.getHistoricalPrice(buySecurity.symbol, transactionDate.toDate());
                            if (buyPrice === null) {
                                this.progress.log(`[i] No historical price found for ${buySecurity.symbol}! Please add this manually..\n`);
                                bar1.increment();
                                continue;
                            }

                            result.activities.push({
                                accountId: process.env.GHOSTFOLIO_ACCOUNT_ID,
                                comment: "",
                                fee: 0,
                                quantity: Math.abs(pair.neg.change),
                                type: GhostfolioOrderType.sell,
                                unitPrice: sellPrice,
                                currency: sellSecurity.currency,
                                dataSource: "YAHOO",
                                date: formattedDate,
                                symbol: sellSecurity.symbol,
                                tags: getTags()
                            });
                            result.activities.push({
                                accountId: process.env.GHOSTFOLIO_ACCOUNT_ID,
                                comment: "",
                                fee: 0,
                                quantity: pair.pos.change,
                                type: GhostfolioOrderType.buy,
                                unitPrice: buyPrice,
                                currency: buySecurity.currency,
                                dataSource: "YAHOO",
                                date: formattedDate,
                                symbol: buySecurity.symbol,
                                tags: getTags()
                            });
                        }
                        bar1.increment();
                        continue;
                    }
                    const op = (record.operation || "").toLowerCase();
                    if (op.includes("earn") || op.includes("reward")) {
                        const primarySymbol = `${record.coin}-USD`;
                        const fallbackSymbol = `USD-${record.coin}`;
                        const security = await this.findSecurityWithFallback(primarySymbol, fallbackSymbol, idx);
                        if (!security) {
                            bar1.increment();
                            continue;
                        }
                        const transactionDate = dayjs(record.timeUtc);
                        const historicalPrice = await this.securityService.getHistoricalPrice(security.symbol, transactionDate.toDate());
                        if (historicalPrice === null) {
                            this.progress.log(`[i] No historical price found for ${security.symbol}! Please add this manually..\n`);
                            bar1.increment();
                            continue;
                        }
                        result.activities.push({
                            accountId: process.env.GHOSTFOLIO_ACCOUNT_ID,
                            comment: record.remark || "",
                            fee: 0,
                            quantity: Math.abs(record.change || 0),
                            type: GhostfolioOrderType.interest,
                            unitPrice: historicalPrice,
                            currency: security.currency,
                            dataSource: "YAHOO",
                            date: transactionDate.format("YYYY-MM-DDTHH:mm:ssZ"),
                            symbol: security.symbol,
                            tags: getTags()
                        });
                        bar1.increment();
                        continue;
                    }
                    bar1.increment();
                }

                this.progress.stop();
                successCallback(result);
            } catch (e) {
                console.log("[e] An error occurred while processing the file contents. Stack trace:");
                console.log(e.stack);
                this.progress.stop();
                errorCallback(e);
            }
        });
    }
}
