"""Configuration loader combining .env variables and CLI overrides."""

from __future__ import annotations

import logging
import os
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

from dotenv import load_dotenv

logger = logging.getLogger(__name__)


def _get_env_float(name: str, default: float) -> float:
    raw = os.getenv(name, "").strip()
    if not raw:
        return default
    try:
        return float(raw)
    except ValueError:
        logger.warning("Invalid float for %s=%r; using default %s", name, raw, default)
        return default


def _get_env_int(name: str, default: int) -> int:
    raw = os.getenv(name, "").strip()
    if not raw:
        return default
    try:
        return int(raw)
    except ValueError:
        logger.warning("Invalid int for %s=%r; using default %s", name, raw, default)
        return default


@dataclass
class Config:
    """Runtime configuration for muasamcong-price-checker."""

    # LLM
    gemini_api_key: str = ""
    gemini_model: str = "gemini-3.5-flash-lite"

    # Search providers
    search_provider: str = "auto"  # auto | tavily | serpapi | google_cse
    tavily_api_key: str = ""
    serpapi_key: str = ""
    google_cse_api_key: str = ""
    google_cse_id: str = ""
    search_max_results: int = 6

    # Exchange rates to VND
    usd_to_vnd_rate: float = 25400.0
    eur_to_vnd_rate: float = 27500.0

    # Comparison thresholds
    alert_threshold_pct: float = 20.0
    min_valid_sources: int = 2
    min_match_confidence: int = 60

    # Scraper & safety
    muasamcong_url: str = (
        "https://muasamcong.mof.gov.vn/web/guest/contractor-selection?render=index"
    )
    request_delay_min: float = 2.0
    request_delay_max: float = 5.0
    request_timeout_sec: int = 30
    max_retries: int = 3
    browser_profile_dir: Path = field(default_factory=lambda: Path("data/browser_profile"))
    download_dir: Path = field(default_factory=lambda: Path("data/downloads"))
    db_path: Path = field(default_factory=lambda: Path("data/muasamcong.db"))
    output_dir: Path = field(default_factory=lambda: Path("reports"))

    # CLI flags
    keyword: str = ""
    limit: int = 5
    input_excel: Optional[Path] = None
    headless: bool = True
    mock: bool = False
    force: bool = False

    def ensure_dirs(self) -> None:
        """Create required runtime directories if missing."""
        self.browser_profile_dir.mkdir(parents=True, exist_ok=True)
        self.download_dir.mkdir(parents=True, exist_ok=True)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.output_dir.mkdir(parents=True, exist_ok=True)

    def resolved_search_provider(self) -> str:
        """Return the active search provider based on configuration."""
        if self.mock:
            return "mock"
        pref = (self.search_provider or "auto").lower().strip()
        if pref in {"tavily", "serpapi", "google_cse"}:
            return pref
        if self.tavily_api_key:
            return "tavily"
        if self.serpapi_key:
            return "serpapi"
        if self.google_cse_api_key and self.google_cse_id:
            return "google_cse"
        return "none"

    def currency_rate(self, currency: str) -> float:
        """Return exchange rate to VND for a given currency code."""
        code = (currency or "VND").upper().strip()
        if code == "VND":
            return 1.0
        if code == "USD":
            return self.usd_to_vnd_rate
        if code == "EUR":
            return self.eur_to_vnd_rate
        return 1.0


def load_config(env_path: Optional[Path] = None, **overrides) -> Config:
    """Load configuration from `.env` and apply explicit overrides."""
    load_dotenv(dotenv_path=env_path, override=False)

    delay_min = max(0.0, _get_env_float("REQUEST_DELAY_MIN", 2.0))
    delay_max = max(delay_min, _get_env_float("REQUEST_DELAY_MAX", 5.0))

    cfg = Config(
        gemini_api_key=os.getenv("GEMINI_API_KEY", "").strip(),
        gemini_model=os.getenv("GEMINI_MODEL", "gemini-3.5-flash-lite").strip() or "gemini-3.5-flash-lite",
        search_provider=os.getenv("SEARCH_PROVIDER", "auto").strip() or "auto",
        tavily_api_key=os.getenv("TAVILY_API_KEY", "").strip(),
        serpapi_key=os.getenv("SERPAPI_KEY", "").strip(),
        google_cse_api_key=os.getenv("GOOGLE_CSE_API_KEY", "").strip(),
        google_cse_id=os.getenv("GOOGLE_CSE_ID", "").strip(),
        search_max_results=max(1, _get_env_int("SEARCH_MAX_RESULTS", 6)),
        usd_to_vnd_rate=_get_env_float("USD_TO_VND_RATE", 25400.0),
        eur_to_vnd_rate=_get_env_float("EUR_TO_VND_RATE", 27500.0),
        alert_threshold_pct=_get_env_float("ALERT_THRESHOLD_PCT", 20.0),
        min_valid_sources=max(1, _get_env_int("MIN_VALID_SOURCES", 2)),
        min_match_confidence=max(0, min(100, _get_env_int("MIN_MATCH_CONFIDENCE", 60))),
        muasamcong_url=(
            os.getenv(
                "MUASAMCONG_URL",
                "https://muasamcong.mof.gov.vn/web/guest/contractor-selection?render=index",
            ).strip()
        ),
        request_delay_min=delay_min,
        request_delay_max=delay_max,
        request_timeout_sec=max(5, _get_env_int("REQUEST_TIMEOUT_SEC", 30)),
        max_retries=max(1, _get_env_int("MAX_RETRIES", 3)),
        browser_profile_dir=Path(os.getenv("BROWSER_PROFILE_DIR", "data/browser_profile")),
        download_dir=Path(os.getenv("DOWNLOAD_DIR", "data/downloads")),
        db_path=Path(os.getenv("DB_PATH", "data/muasamcong.db")),
        output_dir=Path(os.getenv("OUTPUT_DIR", "reports")),
    )

    for key, val in overrides.items():
        if val is not None and hasattr(cfg, key):
            if key in {"browser_profile_dir", "download_dir", "db_path", "output_dir", "input_excel"}:
                setattr(cfg, key, Path(val))
            else:
                setattr(cfg, key, val)

    return cfg
