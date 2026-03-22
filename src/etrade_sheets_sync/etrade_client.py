"""E*TRADE OAuth1 session and transaction list API."""

from __future__ import annotations

import datetime as dt
import json
import webbrowser
from pathlib import Path
from typing import Any, Iterator, List, Optional, Tuple

from rauth import OAuth1Service

DEFAULT_TOKEN_PATH = Path.home() / ".config" / "etrade-sheets-sync" / "oauth_tokens.json"


def _oauth_urls() -> Tuple[str, str, str]:
    # Match E*TRADE’s sample apps: OAuth endpoints stay on api.etrade.com even when
    # using the sandbox REST host for API calls.
    host = "https://api.etrade.com"
    return (
        f"{host}/oauth/request_token",
        f"{host}/oauth/access_token",
        "https://us.etrade.com/e/t/etws/authorize?key={}&token={}",
    )


def build_service(
    consumer_key: str,
    consumer_secret: str,
    base_url: str,
) -> OAuth1Service:
    req, acc, auth = _oauth_urls()
    return OAuth1Service(
        name="etrade",
        consumer_key=consumer_key,
        consumer_secret=consumer_secret,
        request_token_url=req,
        access_token_url=acc,
        authorize_url=auth,
        base_url=base_url,
    )


def authorize_interactive(
    consumer_key: str,
    consumer_secret: str,
    base_url: str,
    sandbox: bool,
    token_path: Path,
) -> None:
    """Run browser OAuth once; save access token pair for non-interactive sync."""
    etrade = build_service(consumer_key, consumer_secret, base_url)
    request_token, request_token_secret = etrade.get_request_token(
        params={"oauth_callback": "oob", "format": "json"}
    )
    url = etrade.authorize_url.format(etrade.consumer_key, request_token)
    webbrowser.open(url)
    verifier = input(
        "Log in to E*TRADE in the browser, approve access, then paste the verification code here: "
    ).strip()
    session = etrade.get_auth_session(
        request_token,
        request_token_secret,
        params={"oauth_verifier": verifier},
    )

    token_path.parent.mkdir(parents=True, mode=0o700, exist_ok=True)
    payload = {
        "access_token": session.access_token,
        "access_token_secret": session.access_token_secret,
        "sandbox": sandbox,
    }
    token_path.write_text(json.dumps(payload, indent=2))
    try:
        token_path.chmod(0o600)
    except OSError:
        pass
    print(f"Saved tokens to {token_path}")


def load_session(
    consumer_key: str,
    consumer_secret: str,
    base_url: str,
    sandbox: bool,
    token_path: Path,
):
    if not token_path.is_file():
        raise SystemExit(
            f"No OAuth token file at {token_path}. Run:\n"
            "  python -m etrade_sheets_sync authorize"
        )
    data = json.loads(token_path.read_text())
    if data.get("sandbox") is not None and bool(data["sandbox"]) != sandbox:
        raise SystemExit(
            "Token file was created with a different sandbox/prod setting. "
            "Re-run authorize with matching --sandbox/--no-sandbox."
        )
    etrade = build_service(consumer_key, consumer_secret, base_url)
    # Backward compatibility with older oauth_token key names
    ak = data.get("access_token") or data.get("oauth_token")
    ask = data.get("access_token_secret") or data.get("oauth_token_secret")
    if not ak or not ask:
        raise SystemExit("Token file is missing access_token / access_token_secret.")
    return etrade.get_session((ak, ask))


def list_accounts(session, base_url: str) -> List[dict]:
    url = base_url + "/v1/accounts/list.json"
    response = session.get(url, header_auth=True, headers={"Accept": "application/json"})
    if response.status_code != 200:
        raise SystemExit(f"Account list failed: {response.status_code} {response.text[:500]}")
    data = response.json()
    block = data.get("AccountListResponse", {}).get("Accounts", {}).get("Account")
    if block is None:
        return []
    if isinstance(block, dict):
        return [block]
    return [a for a in block if a.get("accountStatus") != "CLOSED"]


def _normalize_one(tx: dict) -> dict:
    ms = tx.get("transactionDate")
    if ms is None:
        date_str = ""
    else:
        d = dt.datetime.fromtimestamp(int(ms) / 1000.0, tz=dt.timezone.utc)
        date_str = d.strftime("%m/%d/%Y")

    br = tx.get("brokerage") or {}
    prod = br.get("product") or {}
    symbol = prod.get("symbol") or prod.get("displaySymbol") or ""
    return {
        "transactionId": str(tx.get("transactionId", "")),
        "TransactionDate": date_str,
        "TransactionType": str(tx.get("transactionType", "")),
        "SecurityType": str(prod.get("securityType", "")),
        "Symbol": str(symbol),
        "Quantity": "" if br.get("quantity") is None else str(br.get("quantity")),
        "Amount": "" if tx.get("amount") is None else str(tx.get("amount")),
        "Price": "" if br.get("price") is None else str(br.get("price")),
        "Commission": "" if br.get("fee") is None else str(br.get("fee")),
        "Description": str(tx.get("description", "")),
    }


def iter_transactions(
    session,
    base_url: str,
    account_id_key: str,
    start_mmddyyyy: str,
    end_mmddyyyy: str,
) -> Iterator[dict]:
    """Paginate GET /v1/accounts/{accountIdKey}/transactions."""
    url = base_url + "/v1/accounts/" + account_id_key + "/transactions"
    marker: Optional[str] = None
    headers = {"Accept": "application/json"}

    while True:
        params: dict = {
            "startDate": start_mmddyyyy,
            "endDate": end_mmddyyyy,
        }
        if marker:
            params["marker"] = marker

        response = session.get(url, header_auth=True, headers=headers, params=params)
        if response.status_code == 204:
            return
        if response.status_code != 200:
            raise SystemExit(
                f"Transactions API error: {response.status_code} {response.text[:800]}"
            )

        body = response.json()
        tlr = body.get("TransactionListResponse") or {}
        raw = tlr.get("Transaction")
        if raw is None:
            return
        if isinstance(raw, dict):
            items: List[Any] = [raw]
        else:
            items = list(raw)

        for tx in items:
            if isinstance(tx, dict):
                yield _normalize_one(tx)

        if not tlr.get("moreTransactions"):
            return
        marker = tlr.get("marker")
        if not marker:
            return


def yyyymmdd_to_mmddyyyy(s: str) -> str:
    """Convert YYYY-MM-DD to MMDDYYYY for the E*TRADE API."""
    d = dt.datetime.strptime(s, "%Y-%m-%d").date()
    return d.strftime("%m%d%Y")
