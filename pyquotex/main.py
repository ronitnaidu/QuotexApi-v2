import argparse
import asyncio
import os
import time
from datetime import datetime
from pathlib import Path
from openpyxl import Workbook

from pyquotex.stable_api import Quotex
from pyquotex.utils.account_type import AccountType
from pyquotex.db import init_db, save_candles
from pyquotex.config import credentials


def _load_dotenv(path: str | Path) -> None:
    """Lightweight .env loader: set values in os.environ if not already set."""
    p = Path(path)
    try:
        with p.open("r", encoding="utf-8") as fh:
            for raw in fh:
                line = raw.strip()
                if not line or line.startswith("#"):
                    continue
                if "=" not in line:
                    continue
                key, val = line.split("=", 1)
                key = key.strip()
                val = val.strip().strip('"').strip("'")
                if key and os.getenv(key) is None:
                    os.environ[key] = val
    except FileNotFoundError:
        return


def save_candles_to_excel(candles: list[dict], filepath: str) -> None:
    """Save candle data to a real Excel .xlsx file."""
    if not candles:
        return

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Candles"

    fieldnames = list(candles[0].keys())
    worksheet.append(fieldnames)

    for candle in candles:
        row = []
        for key in fieldnames:
            if key == "time":
                raw_time = candle.get(key, "")
                try:
                    timestamp = int(raw_time)
                    value = datetime.fromtimestamp(timestamp).strftime(
                        "%Y-%m-%d %H:%M:%S"
                    )
                except (TypeError, ValueError, OSError):
                    value = raw_time
            else:
                value = candle.get(key, "")
            row.append(value)
        worksheet.append(row)

    workbook.save(filepath)


def save_candles_to_db(db_path: str, asset: str, candles: list[dict]) -> int:
    """Save candle list to SQLite database using helper."""
    return save_candles(db_path, asset, candles)


async def print_realtime_sentiment(client: Quotex, asset: str, duration: int = 10, interval: float = 0.5) -> None:
    """Print sentiment updates for the given asset for a short duration."""
    asset, _ = await client.get_available_asset(asset, force_open=True)
    print(f"Starting sentiment updates for {asset}...")
    await client.start_realtime_sentiment(asset)
    try:
        count = duration
        while count > 0:
            sentiment_data = await client.get_realtime_sentiment(asset)
            if sentiment_data:
                sell = sentiment_data.get("put", sentiment_data.get("bears"))
                buy = sentiment_data.get("call", sentiment_data.get("bulls"))
                print(f"Sell: {sell} | Buy: {buy}")
            else:
                print("Sell: None | Buy: None")
            await asyncio.sleep(interval)
            count -= 1
    finally:
        await client.stop_candles_stream(asset)


async def print_recent_candles(client: Quotex, asset: str, minutes: int = 60) -> None:
    """Fetch and print recent candle data using get_candles()."""
    asset, _ = await client.get_available_asset(asset, force_open=True)
    end_time = time.time()
    offset = minutes * 60
    period = 60

    print(f"Fetching the last {minutes} minutes of candles for {asset}...")
    candles = await client.get_candles(asset, end_time, offset, period)
    if not candles:
        print("No candle data received.")
        return

    print(f"Received {len(candles)} candles")
    for candle in candles[-10:]:
        ts = candle.get("time")
        if ts is not None:
            time_str = datetime.fromtimestamp(int(ts)).strftime("%Y-%m-%d %H:%M:%S")
        else:
            time_str = "N/A"
        print(
            f"{time_str} | open={candle.get('open')} "
            f"close={candle.get('close')} high={candle.get('high')} low={candle.get('low')}"
        )


async def main():
    parser = argparse.ArgumentParser(description="Download historical candles and store them.")
    parser.add_argument("--once", action="store_true", help="Run once and exit (no daily loop)")
    args = parser.parse_args()

    # Prefer credentials from environment variables for non-interactive runs.
    # Load .env at repository root if present (helps CI / local dev).
    DOTENV_PATH = Path(__file__).resolve().parents[1] / ".env"
    _load_dotenv(DOTENV_PATH)

    email = os.getenv("QUOTEX_EMAIL")
    password = os.getenv("QUOTEX_PASSWORD")
    if not email or not password:
        # Fallback to config prompt/file if env vars are not set.
        email, password = credentials()

    client = Quotex(
        email=email,
        password=password,
        lang="en"  # or "en", "es"
    )

    # DB file placed in repository root
    DB_PATH = str(Path(__file__).resolve().parents[1] / "candles.db")
    init_db(DB_PATH)

    try:
        # Connect
        connected, reason = await client.connect()

        if not connected:
            print(f"Failed to connect: {reason}")
            return

        # Get balance
        balance = await client.get_balance()
        print(f"Balance: {balance}")

        # Switch to tournament/demo account
        await client.change_account(
            AccountType.DEMO,
            tournament_id=1
        )

        # Print sentiment updates for the asset
        #await print_realtime_sentiment(client, "ATOUSD_otc", duration=10, interval=0.5)

        # Fetch and print recent candles with get_candles()
        #await print_recent_candles(client, "ATOUSD_otc", minutes=60)

        async def run_job():
            asset_name = "ATOUSD_otc"
            candles = await client.get_historical_candles(
                asset_name,
                amount_of_seconds=864000,
                period=60,
                max_workers=5,  # Recommended: 2–5
            )

            print(f"Downloaded {len(candles) if candles else 0} candles for {asset_name}")
            if candles:
                inserted = save_candles_to_db(DB_PATH, asset_name, candles)
                print(f"Inserted {inserted} rows into DB: {DB_PATH}")
            else:
                print("No candles to save.")

        # Run once or daily loop
        if args.once:
            await run_job()
        else:
            while True:
                await run_job()
                print("Job completed — sleeping 24 hours until next run.")
                await asyncio.sleep(24 * 3600)
    finally:
        await client.close()


if __name__ == "__main__":
    asyncio.run(main())