from fastapi import FastAPI, Query
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel
from typing import List, Optional
import pandas as pd
import numpy as np
import yfinance as yf
from ta.momentum import RSIIndicator
from ta.trend import EMAIndicator, MACD
from ta.volatility import BollingerBands
from backtesting import Backtest, Strategy
from backtesting.lib import crossover

app = FastAPI(title="Forex Scalper API", version="0.1.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

class Signal(BaseModel):
    timestamp: str
    side: str
    price: float
    rsi: float
    ema_fast: float
    ema_slow: float
    macd: float
    macd_signal: float

class BacktestRequest(BaseModel):
    symbol: str
    timeframe: str = "15m"
    start: Optional[str] = None
    end: Optional[str] = None
    rsi_period: int = 14
    rsi_buy: int = 30
    rsi_sell: int = 70
    ema_fast: int = 9
    ema_slow: int = 21

class BacktestResult(BaseModel):
    return_pct: float
    win_rate: float
    num_trades: int
    equity_curve: List[float]


TIMEFRAME_TO_YF = {
    "1m": "1m",
    "5m": "5m",
    "15m": "15m",
    "30m": "30m",
    "1h": "60m",
    "4h": "240m",
    "1d": "1d",
}


def download(symbol: str, timeframe: str, start: Optional[str], end: Optional[str]) -> pd.DataFrame:
    interval = TIMEFRAME_TO_YF.get(timeframe, "15m")
    df = yf.download(symbol, interval=interval, start=start, end=end, progress=False)
    if df.empty:
        return df
    df = df.rename(columns={"Open": "open", "High": "high", "Low": "low", "Close": "close", "Volume": "volume"})
    df.dropna(inplace=True)
    return df


def compute_indicators(df: pd.DataFrame, rsi_period: int, ema_fast: int, ema_slow: int) -> pd.DataFrame:
    df = df.copy()
    rsi = RSIIndicator(close=df["close"], window=rsi_period).rsi()
    ema_f = EMAIndicator(close=df["close"], window=ema_fast).ema_indicator()
    ema_s = EMAIndicator(close=df["close"], window=ema_slow).ema_indicator()
    macd_ind = MACD(close=df["close"], window_slow=26, window_fast=12, window_sign=9)
    macd = macd_ind.macd()
    macd_signal = macd_ind.macd_signal()
    bb = BollingerBands(close=df["close"], window=20, window_dev=2)
    df["rsi"] = rsi
    df["ema_fast"] = ema_f
    df["ema_slow"] = ema_s
    df["macd"] = macd
    df["macd_signal"] = macd_signal
    df["bb_high"] = bb.bollinger_hband()
    df["bb_low"] = bb.bollinger_lband()
    return df.dropna()


def generate_signals(df: pd.DataFrame, rsi_buy: int, rsi_sell: int) -> List[Signal]:
    signals: List[Signal] = []
    for ts, row in df.iterrows():
        buy = (row["rsi"] <= rsi_buy) and (row["ema_fast"] > row["ema_slow"]) and (row["macd"] > row["macd_signal"]) and (row["close"] <= row["bb_low"])
        sell = (row["rsi"] >= rsi_sell) and (row["ema_fast"] < row["ema_slow"]) and (row["macd"] < row["macd_signal"]) and (row["close"] >= row["bb_high"])
        side = "buy" if buy else ("sell" if sell else "")
        if side:
            signals.append(Signal(
                timestamp=str(ts),
                side=side,
                price=float(row["close"]),
                rsi=float(row["rsi"]),
                ema_fast=float(row["ema_fast"]),
                ema_slow=float(row["ema_slow"]),
                macd=float(row["macd"]),
                macd_signal=float(row["macd_signal"]),
            ))
    return signals


@app.get("/health")
def health():
    return {"status": "ok"}


@app.get("/indicators")
def indicators(symbol: str = Query(...), timeframe: str = Query("15m")):
    df = download(symbol, timeframe, None, None)
    if df.empty:
        return {"symbol": symbol, "timeframe": timeframe, "data": []}
    df = compute_indicators(df, 14, 9, 21)
    df = df.tail(300)
    out = []
    for ts, row in df.iterrows():
        out.append({
            "t": str(ts),
            "o": float(row["open"]),
            "h": float(row["high"]),
            "l": float(row["low"]),
            "c": float(row["close"]),
            "rsi": float(row["rsi"]),
            "ema_fast": float(row["ema_fast"]),
            "ema_slow": float(row["ema_slow"]),
            "macd": float(row["macd"]),
            "macd_signal": float(row["macd_signal"]),
            "bb_high": float(row["bb_high"]),
            "bb_low": float(row["bb_low"]),
        })
    return {"symbol": symbol, "timeframe": timeframe, "data": out}


@app.get("/signals", response_model=List[Signal])
def signals(symbol: str = Query(...), timeframe: str = Query("15m"), rsi_buy: int = 30, rsi_sell: int = 70, rsi_period: int = 14, ema_fast: int = 9, ema_slow: int = 21):
    df = download(symbol, timeframe, None, None)
    if df.empty:
        return []
    df = compute_indicators(df, rsi_period, ema_fast, ema_slow)
    sigs = generate_signals(df, rsi_buy, rsi_sell)
    return sigs[-50:]


@app.post("/backtest", response_model=BacktestResult)
def backtest(req: BacktestRequest):
    df = download(req.symbol, req.timeframe, req.start, req.end)
    if df.empty:
        return BacktestResult(return_pct=0.0, win_rate=0.0, num_trades=0, equity_curve=[])

    df_ind = compute_indicators(df, req.rsi_period, req.ema_fast, req.ema_slow)

    class RsiEmaMacdStrategy(Strategy):
        rsi_buy = req.rsi_buy
        rsi_sell = req.rsi_sell

        def init(self):
            close = self.data.Close
            rsi = self.I(lambda s: RSIIndicator(s, window=req.rsi_period).rsi(), close)
            ema_fast = self.I(lambda s: EMAIndicator(s, window=req.ema_fast).ema_indicator(), close)
            ema_slow = self.I(lambda s: EMAIndicator(s, window=req.ema_slow).ema_indicator(), close)
            macd_line = self.I(lambda s: MACD(s, window_slow=26, window_fast=12, window_sign=9).macd(), close)
            macd_signal = self.I(lambda s: MACD(s, window_slow=26, window_fast=12, window_sign=9).macd_signal(), close)
            bb_high = self.I(lambda s: BollingerBands(s, window=20, window_dev=2).bollinger_hband(), close)
            bb_low = self.I(lambda s: BollingerBands(s, window=20, window_dev=2).bollinger_lband(), close)
            self.rsi = rsi
            self.ema_fast = ema_fast
            self.ema_slow = ema_slow
            self.macd_line = macd_line
            self.macd_signal = macd_signal
            self.bb_high = bb_high
            self.bb_low = bb_low

        def next(self):
            price = self.data.Close[-1]
            buy = (self.rsi[-1] <= req.rsi_buy) and (self.ema_fast[-1] > self.ema_slow[-1]) and (self.macd_line[-1] > self.macd_signal[-1]) and (price <= self.bb_low[-1])
            sell = (self.rsi[-1] >= req.rsi_sell) and (self.ema_fast[-1] < self.ema_slow[-1]) and (self.macd_line[-1] < self.macd_signal[-1]) and (price >= self.bb_high[-1])
            if buy and not self.position.is_long:
                self.position.close()
                self.buy()
            elif sell and not self.position.is_short:
                self.position.close()
                self.sell()

    bt = Backtest(
        df_ind.rename(columns={"open": "Open", "high": "High", "low": "Low", "close": "Close", "volume": "Volume"}),
        RsiEmaMacdStrategy,
        cash=10000,
        commission=.0002,
        trade_on_close=False,
        exclusive_orders=True,
    )
    stats = bt.run()
    equity_curve = stats._equity_curve["Equity"].tolist() if hasattr(stats, "_equity_curve") else []

    win_rate = float(stats["Win Rate [%]"]) if "Win Rate [%]" in stats else 0.0
    return_pct = float(stats["Return [%]"]) if "Return [%]" in stats else 0.0
    num_trades = int(stats["# Trades"]) if "# Trades" in stats else 0

    return BacktestResult(
        return_pct=return_pct,
        win_rate=win_rate,
        num_trades=num_trades,
        equity_curve=equity_curve,
    )


if __name__ == "__main__":
    import uvicorn
    uvicorn.run("main:app", host="0.0.0.0", port=8001, reload=True)