"""
portfolio_price_refresh.py
Lightweight standalone job: run frequently during market hours via its
own Render cron job so portfolio P&L stays current without re-running
the full Elliott Wave scan each time.
"""
from supabase_writer import update_portfolio_prices_and_check_alerts

if __name__ == "__main__":
    update_portfolio_prices_and_check_alerts()
