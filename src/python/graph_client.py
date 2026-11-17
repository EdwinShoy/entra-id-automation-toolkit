"""
graph_client.py

Handles OAuth 2.0 client credentials auth against Microsoft Entra ID and
provides a thin wrapper for calling Microsoft Graph API endpoints.

Also owns audit logging: every call made through `GraphClient.request` is
logged with timestamp, method, endpoint, and outcome.
"""

import json
import logging
import os
import random
import time
from pathlib import Path

import msal
import requests

CONFIG_PATH = Path(__file__).resolve().parents[2] / "config" / "config.json"

# Status codes worth retrying: 429 = Graph is throttling us; 503/504 = the
# service is temporarily unavailable or timed out. Anything else (400, 403,
# 404, ...) is a real error that retrying won't fix, so it fails immediately.
RETRYABLE_STATUS_CODES = {429, 503, 504}
DEFAULT_MAX_RETRIES = 5
DEFAULT_BACKOFF_BASE_SECONDS = 1.0
MAX_BACKOFF_SECONDS = 60.0


def load_config() -> dict:
    if not CONFIG_PATH.exists():
        raise FileNotFoundError(
            f"Missing {CONFIG_PATH}. Copy config.example.json to config.json and fill it in."
        )
    with open(CONFIG_PATH) as f:
        return json.load(f)


def setup_logger(log_path: str) -> logging.Logger:
    logger = logging.getLogger("entra_toolkit")
    logger.setLevel(logging.INFO)
    if not logger.handlers:
        os.makedirs(os.path.dirname(log_path), exist_ok=True)
        handler = logging.FileHandler(log_path)
        handler.setFormatter(
            logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")
        )
        logger.addHandler(handler)
        logger.addHandler(logging.StreamHandler())
    return logger


class DryRunResponse:
    """Stand-in for requests.Response when GraphClient is in dry-run mode.

    Echoes back the request body (with a synthetic 'id' if none was given)
    so calling code that reads response.json()["id"] etc. keeps working
    without ever hitting the network.
    """

    def __init__(self, method: str, endpoint: str, body: dict | None = None):
        self.ok = True
        self.status_code = 200
        self._body = dict(body or {})
        self._body.setdefault("id", "dryrun-id")
        self.text = f"[DRY RUN] {method.upper()} {endpoint}"

    def json(self) -> dict:
        return self._body

    def raise_for_status(self) -> None:
        pass


class GraphClient:
    """Thin authenticated wrapper around the Microsoft Graph REST API."""

    def __init__(self, config: dict | None = None, dry_run: bool = False):
        self.config = config or load_config()

        # logFilePath in config.json is relative to the config/ directory
        # (e.g. "../logs/audit.log" -> <repo root>/logs/audit.log), not to
        # whatever directory the script happens to be invoked from.
        log_path = Path(self.config.get("logFilePath", "../logs/audit.log"))
        if not log_path.is_absolute():
            log_path = (CONFIG_PATH.parent / log_path).resolve()
        self.logger = setup_logger(str(log_path))

        self.dry_run = dry_run
        self._token = None

        self.max_retries = int(self.config.get("maxRetries", DEFAULT_MAX_RETRIES))
        self.backoff_base = float(
            self.config.get("backoffBaseSeconds", DEFAULT_BACKOFF_BASE_SECONDS)
        )

    def _retry_delay(self, response: requests.Response, attempt: int) -> float:
        """How long to wait before retry number `attempt` (0-based).

        If Graph sent a Retry-After header, honor it exactly: that's the
        server telling us when it will accept requests again. Otherwise use
        exponential backoff (1s, 2s, 4s, 8s, ...) plus random jitter so that
        several scripts throttled at the same moment don't all retry in sync.
        """
        retry_after = response.headers.get("Retry-After")
        if retry_after is not None:
            try:
                return min(float(retry_after), MAX_BACKOFF_SECONDS)
            except ValueError:
                pass  # header was an HTTP date or garbage; fall back to backoff

        delay = self.backoff_base * (2 ** attempt)
        jitter = random.uniform(0, self.backoff_base)
        return min(delay + jitter, MAX_BACKOFF_SECONDS)

    def _get_token(self) -> str:
        if self._token:
            return self._token

        app = msal.ConfidentialClientApplication(
            client_id=self.config["clientId"],
            client_credential=self.config["clientSecret"],
            authority=f"https://login.microsoftonline.com/{self.config['tenantId']}",
        )
        result = app.acquire_token_for_client(
            scopes=["https://graph.microsoft.com/.default"]
        )
        if "access_token" not in result:
            raise RuntimeError(f"Token acquisition failed: {result.get('error_description')}")

        self._token = result["access_token"]
        return self._token

    def request(self, method: str, endpoint: str, **kwargs) -> requests.Response:
        """
        Make an authenticated Graph API call and log the outcome.

        endpoint: path relative to graphBaseUrl, e.g. "/users"
        """
        if self.dry_run:
            self.logger.info("[DRY RUN] %s %s -> no network call made", method.upper(), endpoint)
            return DryRunResponse(method, endpoint, kwargs.get("json"))

        url = f"{self.config['graphBaseUrl']}{endpoint}"
        headers = kwargs.pop("headers", {})
        headers["Authorization"] = f"Bearer {self._get_token()}"
        headers.setdefault("Content-Type", "application/json")

        for attempt in range(self.max_retries + 1):
            response = requests.request(method, url, headers=headers, **kwargs)

            if response.status_code not in RETRYABLE_STATUS_CODES or attempt == self.max_retries:
                break

            delay = self._retry_delay(response, attempt)
            self.logger.warning(
                "%s %s -> %s (RETRY %d/%d in %.1fs)",
                method.upper(), endpoint, response.status_code,
                attempt + 1, self.max_retries, delay,
            )
            time.sleep(delay)

        outcome = "SUCCESS" if response.ok else "FAILED"
        self.logger.info(
            "%s %s -> %s (%s)", method.upper(), endpoint, response.status_code, outcome
        )
        if not response.ok:
            self.logger.info("Response body: %s", response.text)

        return response
