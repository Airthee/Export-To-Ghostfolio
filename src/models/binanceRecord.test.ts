import { BinanceRecord } from "./binanceRecord";

describe("BinanceRecord", () => {
  it("should have all required fields: userId, timeUtc, account, operation, coin, change, remark", () => {
    const record: BinanceRecord = {
      userId: "12345",
      timeUtc: "2024-01-15 12:00:00",
      account: "Spot",
      operation: "Buy",
      coin: "BTC",
      change: "0.001",
      remark: "Test",
    };

    expect(record.userId).toBe("12345");
    expect(record.timeUtc).toBe("2024-01-15 12:00:00");
    expect(record.account).toBe("Spot");
    expect(record.operation).toBe("Buy");
    expect(record.coin).toBe("BTC");
    expect(record.change).toBe("0.001");
    expect(record.remark).toBe("Test");
  });
});
