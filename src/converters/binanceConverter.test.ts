import * as fs from "fs";
import * as path from "path";
import * as XLSX from "xlsx";
import { SecurityService } from "../securityService";
import { GhostfolioExport } from "../models/ghostfolioExport";
import { GhostfolioOrderType } from "../models/ghostfolioOrderType";
import { BinanceConverter } from "./binanceConverter";
import YahooFinanceServiceMock from "../testing/yahooFinanceServiceMock";
import { BinanceRecord } from "../models/binanceRecord";
import YahooFinanceRecord from "../models/yahooFinanceRecord";

describe("binanceConverter", () => {

  let sut: BinanceConverter;

  beforeEach(() => {
    jest.spyOn(console, "log").mockImplementation(jest.fn());
    sut = new BinanceConverter(new SecurityService(new YahooFinanceServiceMock()));
  });

  afterEach(() => {
    jest.clearAllMocks();
  });

  it("should construct", () => {

    // Act & Assert
    expect(sut).toBeTruthy();
  });

  it("should call errorCallback when input file does not exist", (done) => {

    // Arrange
    const nonExistentPath = "tmp/testinput/binance-filedoesnotexist.csv";

    // Act
    sut.readAndProcessFile(nonExistentPath, () => { done.fail("Should not succeed!"); }, (err: Error) => {

      // Assert
      expect(err).toBeTruthy();
      expect(err.message).toContain("does not exist");
      done();
    });
  });

  describe("isIgnoredRecord", () => {

    it("should return true for Deposit operation", () => {

      // Arrange
      const record: BinanceRecord = {
        userId: "1",
        timeUtc: "2021-12-22 17:10:32",
        account: "Spot",
        operation: "Deposit",
        coin: "BTC",
        change: 1,
        remark: ""
      };

      // Act
      const result = sut.isIgnoredRecord(record);

      // Assert
      expect(result).toBe(true);
    });

    it("should return true for Withdraw operation", () => {

      // Arrange
      const record: BinanceRecord = {
        userId: "1",
        timeUtc: "2021-12-22 17:10:32",
        account: "Spot",
        operation: "Withdraw",
        coin: "BTC",
        change: -1,
        remark: ""
      };

      // Act
      const result = sut.isIgnoredRecord(record);

      // Assert
      expect(result).toBe(true);
    });

    it("should return false for other operations", () => {

      // Arrange
      const record: BinanceRecord = {
        userId: "1",
        timeUtc: "2021-12-22 17:42:26",
        account: "Spot",
        operation: "Binance Convert",
        coin: "NEAR",
        change: 2.67,
        remark: ""
      };

      // Act
      const result = sut.isIgnoredRecord(record);

      // Assert
      expect(result).toBe(false);
    });

    it("should return true for operation containing subscription", () => {

      // Arrange
      const record: BinanceRecord = {
        userId: "1",
        timeUtc: "2021-12-22 17:00:00",
        account: "Spot",
        operation: "Simple Earn Flexible Subscription",
        coin: "BTC",
        change: -0.001,
        remark: ""
      };

      // Act
      const result = sut.isIgnoredRecord(record);

      // Assert
      expect(result).toBe(true);
    });
  });

  describe("processHeaders", () => {

    it("should return Binance column names", () => {

      // Act
      const headers = (sut as any).processHeaders("");

      // Assert
      expect(headers).toEqual(["userId", "timeUtc", "account", "operation", "coin", "change", "remark"]);
    });
  });

  describe("processFileContents", () => {

    const binanceCsvHeader = "User ID,Time (UTC),Account,Operation,Coin,Change,Remark\n";

    it("should call errorCallback when CSV has no data rows", (done) => {

      // Arrange
      const csvOnlyHeader = binanceCsvHeader;

      // Act
      sut.processFileContents(csvOnlyHeader, () => { done.fail("Should not succeed!"); }, (err: Error) => {

        // Assert
        expect(err).toBeTruthy();
        expect(err.message).toContain("An error occurred while parsing");
        done();
      });
    });

    it("should produce 0 activities when CSV has one Deposit row", (done) => {

      // Arrange
      const csvWithDeposit = binanceCsvHeader + '39333283,2021-12-22 17:10:32,Spot,Deposit,BTC,1,\n';

      // Act
      sut.processFileContents(csvWithDeposit, (actualExport: GhostfolioExport) => {

        // Assert
        expect(actualExport).toBeTruthy();
        expect(actualExport.activities.length).toBe(0);
        done();
      }, () => { done.fail("Should not have an error!"); });
    });

    it("should produce 0 activities when two rows have same time, same coin, and change sum to 0", (done) => {

      // Arrange
      const csvSameTimeSameCoin =
        binanceCsvHeader +
        "39333283,2021-12-22 17:52:09,Spot,Some Op,ETH,-0.1,\n" +
        "39333283,2021-12-22 17:52:09,Spot,Some Op,ETH,0.1,\n";

      // Act
      sut.processFileContents(csvSameTimeSameCoin, (actualExport: GhostfolioExport) => {

        // Assert
        expect(actualExport).toBeTruthy();
        expect(actualExport.activities.length).toBe(0);
        done();
      }, () => { done.fail("Should not have an error!"); });
    });

    it("should produce 2 activities (SELL + BUY) for a conversion with historical prices", (done) => {

      // Arrange
      const securityService = new SecurityService(new YahooFinanceServiceMock());
      const busdSecurity: YahooFinanceRecord = {
        symbol: "BUSD-USD",
        exchange: "Yahoo",
        price: 1,
        currency: "USD",
        name: "BUSD/USD"
      };
      const nearSecurity: YahooFinanceRecord = {
        symbol: "NEAR-USD",
        exchange: "Yahoo",
        price: 11.23,
        currency: "USD",
        name: "NEAR/USD"
      };
      jest.spyOn(securityService, "getSecurity")
        .mockImplementation(async (_isin, symbol) => {
          if (symbol === "BUSD-USD") return busdSecurity;
          if (symbol === "NEAR-USD") return nearSecurity;
          return null;
        });
      jest.spyOn(securityService, "getHistoricalPrice")
        .mockImplementation(async (symbol) => {
          if (symbol === "BUSD-USD") return 1.0;
          if (symbol === "NEAR-USD") return 11.23;
          return null;
        });

      sut = new BinanceConverter(securityService);
      const csvConversion =
        binanceCsvHeader +
        "39333283,2021-12-22 17:42:26,Spot,Binance Convert,NEAR,2.67,\n" +
        "39333283,2021-12-22 17:42:26,Spot,Binance Convert,BUSD,-30,\n";

      // Act
      sut.processFileContents(csvConversion, (actualExport: GhostfolioExport) => {

        // Assert
        expect(actualExport).toBeTruthy();
        expect(actualExport.activities.length).toBe(2);

        const sellActivity = actualExport.activities[0];
        expect(sellActivity.type).toBe(GhostfolioOrderType.sell);
        expect(sellActivity.symbol).toBe("BUSD-USD");
        expect(sellActivity.quantity).toBe(30);
        expect(sellActivity.unitPrice).toBe(1.0);
        expect(sellActivity.currency).toBe("USD");

        const buyActivity = actualExport.activities[1];
        expect(buyActivity.type).toBe(GhostfolioOrderType.buy);
        expect(buyActivity.symbol).toBe("NEAR-USD");
        expect(buyActivity.quantity).toBe(2.67);
        expect(buyActivity.unitPrice).toBe(11.23);
        expect(buyActivity.currency).toBe("USD");
        done();
      }, () => { done.fail("Should not have an error!"); });
    });

    it("should produce 1 INTEREST activity with historical price", (done) => {

      // Arrange
      const securityService = new SecurityService(new YahooFinanceServiceMock());
      const mockSecurity: YahooFinanceRecord = {
        symbol: "BTC-USD",
        exchange: "Yahoo",
        price: 50000,
        currency: "USD",
        name: "Bitcoin"
      };
      jest.spyOn(securityService, "getSecurity").mockResolvedValue(mockSecurity);
      jest.spyOn(securityService, "getHistoricalPrice").mockResolvedValue(48943.5);

      sut = new BinanceConverter(securityService);
      const csvInterest =
        binanceCsvHeader +
        "39333283,2021-12-22 18:00:00,Spot,Simple Earn Flexible Interest,BTC,0.001,Binance Earn\n";

      // Act
      sut.processFileContents(csvInterest, (actualExport: GhostfolioExport) => {

        // Assert
        expect(actualExport).toBeTruthy();
        expect(actualExport.activities.length).toBe(1);
        expect(actualExport.activities[0].type).toBe(GhostfolioOrderType.interest);
        expect(actualExport.activities[0].symbol).toBe("BTC-USD");
        expect(actualExport.activities[0].quantity).toBe(0.001);
        expect(actualExport.activities[0].unitPrice).toBe(48943.5);
        expect(actualExport.activities[0].currency).toBe("USD");
        done();
      }, () => { done.fail("Should not have an error!"); });
    });

    it("should produce 0 activities when CSV has one Subscription row", (done) => {

      // Arrange
      const csvSubscription =
        binanceCsvHeader +
        "39333283,2021-12-22 17:00:00,Spot,Simple Earn Flexible Subscription,BTC,-0.001,Binance Earn\n";

      // Act
      sut.processFileContents(csvSubscription, (actualExport: GhostfolioExport) => {

        // Assert
        expect(actualExport).toBeTruthy();
        expect(actualExport.activities.length).toBe(0);
        done();
      }, () => { done.fail("Should not have an error!"); });
    });

    it("should skip conversion when Yahoo Finance throws an error", (done) => {

      // Arrange
      const securityService = new SecurityService(new YahooFinanceServiceMock());
      jest.spyOn(securityService, "getSecurity").mockRejectedValue(new Error("Yahoo Finance error"));

      sut = new BinanceConverter(securityService);
      const csvConversion =
        binanceCsvHeader +
        "39333283,2021-12-22 17:42:26,Spot,Binance Convert,NEAR,2.67,\n" +
        "39333283,2021-12-22 17:42:26,Spot,Binance Convert,BUSD,-30,\n";

      // Act
      sut.processFileContents(csvConversion, (actualExport: GhostfolioExport) => {

        // Assert
        expect(actualExport).toBeTruthy();
        expect(actualExport.activities.length).toBe(0);
        done();
      }, () => { done.fail("Should not have an error!"); });
    });

    it("should skip conversion when Yahoo Finance returns no result and fallback also fails", (done) => {

      // Arrange
      const securityService = new SecurityService(new YahooFinanceServiceMock());
      jest.spyOn(securityService, "getSecurity").mockResolvedValue(null);

      sut = new BinanceConverter(securityService);
      const csvConversion =
        binanceCsvHeader +
        "39333283,2021-12-22 17:42:26,Spot,Binance Convert,NEAR,2.67,\n" +
        "39333283,2021-12-22 17:42:26,Spot,Binance Convert,BUSD,-30,\n";

      // Act
      sut.processFileContents(csvConversion, (actualExport: GhostfolioExport) => {

        // Assert
        expect(actualExport).toBeTruthy();
        expect(actualExport.activities.length).toBe(0);
        done();
      }, () => { done.fail("Should not have an error!"); });
    });

    it("should use fallback symbol when primary lookup returns null", (done) => {

      // Arrange
      const securityService = new SecurityService(new YahooFinanceServiceMock());
      const nearSecurity: YahooFinanceRecord = {
        symbol: "USD-NEAR",
        exchange: "Yahoo",
        price: 0.089,
        currency: "USD",
        name: "USD/NEAR"
      };
      const busdSecurity: YahooFinanceRecord = {
        symbol: "BUSD-USD",
        exchange: "Yahoo",
        price: 1,
        currency: "USD",
        name: "BUSD/USD"
      };
      jest.spyOn(securityService, "getSecurity")
        .mockImplementation(async (_isin, symbol) => {
          if (symbol === "BUSD-USD") return busdSecurity;
          if (symbol === "NEAR-USD") return null;
          if (symbol === "USD-NEAR") return nearSecurity;
          return null;
        });
      jest.spyOn(securityService, "getHistoricalPrice")
        .mockImplementation(async (symbol) => {
          if (symbol === "BUSD-USD") return 1.0;
          if (symbol === "USD-NEAR") return 0.089;
          return null;
        });

      sut = new BinanceConverter(securityService);
      const csvConversion =
        binanceCsvHeader +
        "39333283,2021-12-22 17:42:26,Spot,Binance Convert,NEAR,2.67,\n" +
        "39333283,2021-12-22 17:42:26,Spot,Binance Convert,BUSD,-30,\n";

      // Act
      sut.processFileContents(csvConversion, (actualExport: GhostfolioExport) => {

        // Assert
        expect(actualExport).toBeTruthy();
        expect(actualExport.activities.length).toBe(2);
        expect(actualExport.activities[1].symbol).toBe("USD-NEAR");
        expect(actualExport.activities[1].unitPrice).toBe(0.089);
        done();
      }, () => { done.fail("Should not have an error!"); });
    });

    it("should produce 2 activities (SELL + BUY) for stablecoin-to-stablecoin conversion", (done) => {

      // Arrange
      const securityService = new SecurityService(new YahooFinanceServiceMock());
      const usdtSecurity: YahooFinanceRecord = {
        symbol: "USDT-USD",
        exchange: "Yahoo",
        price: 1,
        currency: "USD",
        name: "USDT/USD"
      };
      const busdSecurity: YahooFinanceRecord = {
        symbol: "BUSD-USD",
        exchange: "Yahoo",
        price: 1,
        currency: "USD",
        name: "BUSD/USD"
      };
      jest.spyOn(securityService, "getSecurity")
        .mockImplementation(async (_isin, symbol) => {
          if (symbol === "USDT-USD") return usdtSecurity;
          if (symbol === "BUSD-USD") return busdSecurity;
          return null;
        });
      jest.spyOn(securityService, "getHistoricalPrice")
        .mockImplementation(async (symbol) => {
          if (symbol === "USDT-USD") return 1.0;
          if (symbol === "BUSD-USD") return 1.0;
          return null;
        });

      sut = new BinanceConverter(securityService);
      const csvConversion =
        binanceCsvHeader +
        "39333283,2021-12-22 17:42:26,Spot,Binance Convert,BUSD,100,\n" +
        "39333283,2021-12-22 17:42:26,Spot,Binance Convert,USDT,-100,\n";

      // Act
      sut.processFileContents(csvConversion, (actualExport: GhostfolioExport) => {

        // Assert
        expect(actualExport).toBeTruthy();
        expect(actualExport.activities.length).toBe(2);

        const sellActivity = actualExport.activities[0];
        expect(sellActivity.type).toBe(GhostfolioOrderType.sell);
        expect(sellActivity.symbol).toBe("USDT-USD");
        expect(sellActivity.quantity).toBe(100);
        expect(sellActivity.unitPrice).toBe(1.0);

        const buyActivity = actualExport.activities[1];
        expect(buyActivity.type).toBe(GhostfolioOrderType.buy);
        expect(buyActivity.symbol).toBe("BUSD-USD");
        expect(buyActivity.quantity).toBe(100);
        expect(buyActivity.unitPrice).toBe(1.0);
        done();
      }, () => { done.fail("Should not have an error!"); });
    });

    it("should produce 2 activities for crypto-to-stablecoin conversion (BTC->USDT)", (done) => {

      // Arrange
      const securityService = new SecurityService(new YahooFinanceServiceMock());
      const btcSecurity: YahooFinanceRecord = {
        symbol: "BTC-USD",
        exchange: "Yahoo",
        price: 50000,
        currency: "USD",
        name: "Bitcoin"
      };
      const usdtSecurity: YahooFinanceRecord = {
        symbol: "USDT-USD",
        exchange: "Yahoo",
        price: 1,
        currency: "USD",
        name: "USDT/USD"
      };
      jest.spyOn(securityService, "getSecurity")
        .mockImplementation(async (_isin, symbol) => {
          if (symbol === "BTC-USD") return btcSecurity;
          if (symbol === "USDT-USD") return usdtSecurity;
          return null;
        });
      jest.spyOn(securityService, "getHistoricalPrice")
        .mockImplementation(async (symbol) => {
          if (symbol === "BTC-USD") return 50000;
          if (symbol === "USDT-USD") return 1.0;
          return null;
        });

      sut = new BinanceConverter(securityService);
      const csvConversion =
        binanceCsvHeader +
        "39333283,2021-12-22 17:42:26,Spot,Binance Convert,USDT,50,\n" +
        "39333283,2021-12-22 17:42:26,Spot,Binance Convert,BTC,-0.001,\n";

      // Act
      sut.processFileContents(csvConversion, (actualExport: GhostfolioExport) => {

        // Assert
        expect(actualExport).toBeTruthy();
        expect(actualExport.activities.length).toBe(2);

        const sellActivity = actualExport.activities[0];
        expect(sellActivity.type).toBe(GhostfolioOrderType.sell);
        expect(sellActivity.symbol).toBe("BTC-USD");
        expect(sellActivity.unitPrice).toBe(50000);

        const buyActivity = actualExport.activities[1];
        expect(buyActivity.type).toBe(GhostfolioOrderType.buy);
        expect(buyActivity.symbol).toBe("USDT-USD");
        expect(buyActivity.unitPrice).toBe(1.0);
        done();
      }, () => { done.fail("Should not have an error!"); });
    });

    it("should call getHistoricalPrice for both sides of crypto-to-crypto conversion (BTC->ETH)", (done) => {

      // Arrange
      const securityService = new SecurityService(new YahooFinanceServiceMock());
      const btcSecurity: YahooFinanceRecord = {
        symbol: "BTC-USD",
        exchange: "Yahoo",
        price: 50000,
        currency: "USD",
        name: "Bitcoin"
      };
      const ethSecurity: YahooFinanceRecord = {
        symbol: "ETH-USD",
        exchange: "Yahoo",
        price: 4000,
        currency: "USD",
        name: "Ethereum"
      };
      jest.spyOn(securityService, "getSecurity")
        .mockImplementation(async (_isin, symbol) => {
          if (symbol === "BTC-USD") return btcSecurity;
          if (symbol === "ETH-USD") return ethSecurity;
          return null;
        });
      const historicalPriceSpy = jest.spyOn(securityService, "getHistoricalPrice")
        .mockImplementation(async (symbol) => {
          if (symbol === "BTC-USD") return 50000;
          if (symbol === "ETH-USD") return 4000;
          return null;
        });

      sut = new BinanceConverter(securityService);
      const csvConversion =
        binanceCsvHeader +
        "39333283,2021-12-22 17:42:26,Spot,Binance Convert,ETH,8,\n" +
        "39333283,2021-12-22 17:42:26,Spot,Binance Convert,BTC,-0.5,\n";

      // Act
      sut.processFileContents(csvConversion, (actualExport: GhostfolioExport) => {

        // Assert
        expect(actualExport).toBeTruthy();
        expect(actualExport.activities.length).toBe(2);
        expect(historicalPriceSpy).toHaveBeenCalledWith("BTC-USD", expect.any(Date), expect.anything());
        expect(historicalPriceSpy).toHaveBeenCalledWith("ETH-USD", expect.any(Date), expect.anything());
        done();
      }, () => { done.fail("Should not have an error!"); });
    });

    it("should pass progress to getHistoricalPrice for earn operations", (done) => {

      // Arrange
      const securityService = new SecurityService(new YahooFinanceServiceMock());
      const mockSecurity: YahooFinanceRecord = {
        symbol: "BTC-USD",
        exchange: "Yahoo",
        price: 50000,
        currency: "USD",
        name: "Bitcoin"
      };
      jest.spyOn(securityService, "getSecurity").mockResolvedValue(mockSecurity);
      const historicalPriceSpy = jest.spyOn(securityService, "getHistoricalPrice").mockResolvedValue(48943.5);

      sut = new BinanceConverter(securityService);
      const csvInterest =
        binanceCsvHeader +
        "39333283,2021-12-22 18:00:00,Spot,Simple Earn Flexible Interest,BTC,0.001,Binance Earn\n";

      // Act
      sut.processFileContents(csvInterest, (actualExport: GhostfolioExport) => {

        // Assert
        expect(actualExport).toBeTruthy();
        expect(actualExport.activities.length).toBe(1);
        // Verify that progress was passed as the 3rd argument
        expect(historicalPriceSpy).toHaveBeenCalledWith("BTC-USD", expect.any(Date), expect.anything());
        done();
      }, () => { done.fail("Should not have an error!"); });
    });

    it("should skip conversion when historical price is not available", (done) => {

      // Arrange
      const securityService = new SecurityService(new YahooFinanceServiceMock());
      const mockSecurity: YahooFinanceRecord = {
        symbol: "BUSD-USD",
        exchange: "Yahoo",
        price: 1,
        currency: "USD",
        name: "BUSD/USD"
      };
      jest.spyOn(securityService, "getSecurity").mockResolvedValue(mockSecurity);
      jest.spyOn(securityService, "getHistoricalPrice").mockResolvedValue(null);

      sut = new BinanceConverter(securityService);
      const csvConversion =
        binanceCsvHeader +
        "39333283,2021-12-22 17:42:26,Spot,Binance Convert,NEAR,2.67,\n" +
        "39333283,2021-12-22 17:42:26,Spot,Binance Convert,BUSD,-30,\n";

      // Act
      sut.processFileContents(csvConversion, (actualExport: GhostfolioExport) => {

        // Assert
        expect(actualExport).toBeTruthy();
        expect(actualExport.activities.length).toBe(0);
        done();
      }, () => { done.fail("Should not have an error!"); });
    });
  });

  it("should process sample CSV file", (done) => {

    // Arrange
    const inputFile = "samples/binance-export.csv";

    // Act
    sut.readAndProcessFile(inputFile, (actualExport: GhostfolioExport) => {

      // Assert
      expect(actualExport).toBeTruthy();
      expect(actualExport.meta).toBeTruthy();
      expect(Array.isArray(actualExport.activities)).toBe(true);
      done();
    }, (err: Error) => { done.fail(`Should not error: ${err?.message}`); });
  });

  it("should read .xlsx file and process contents (same result as CSV with one Deposit)", (done) => {

    // Arrange
    const tmpDir = path.join(process.cwd(), "tmp");
    if (!fs.existsSync(tmpDir)) {
      fs.mkdirSync(tmpDir, { recursive: true });
    }
    const xlsxPath = path.join(tmpDir, "binance-read-xlsx-test.xlsx");
    const wb = XLSX.utils.book_new();
    const data = [
      ["User ID", "Time (UTC)", "Account", "Operation", "Coin", "Change", "Remark"],
      ["39333283", "2021-12-22 17:10:32", "Spot", "Deposit", "BTC", "1", ""]
    ];
    const ws = XLSX.utils.aoa_to_sheet(data);
    XLSX.utils.book_append_sheet(wb, ws, "Sheet1");
    XLSX.writeFile(wb, xlsxPath);

    // Act
    sut.readAndProcessFile(xlsxPath, (actualExport: GhostfolioExport) => {

      // Assert
      expect(actualExport).toBeTruthy();
      expect(actualExport.activities.length).toBe(0);
      done();
    }, (err: Error) => { done.fail(`Should not error: ${err?.message}`); });
  });
});
