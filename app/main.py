import time
import uuid
import httpx
import ssl
import socket
import structlog
from datetime import datetime, timezone
from contextlib import asynccontextmanager
from fastapi import FastAPI, HTTPException, status
from pydantic import BaseModel, HttpUrl
from prometheus_client import (
    Counter,
    Histogram,
    Gauge,
    generate_latest,
    CONTENT_TYPE_LATEST,
)
from starlette.responses import Response
from starlette.middleware.base import BaseHTTPMiddleware

from app.logging_config import setup_logging

setup_logging()
logger = structlog.get_logger("site_health_monitor")

# ---------------------------------------------------------------------------
# Prometheus metrics
# ---------------------------------------------------------------------------
REQUEST_COUNT = Counter(
    "http_requests_total",
    "Total HTTP requests",
    ["method", "endpoint", "status_code"],
)
REQUEST_LATENCY = Histogram(
    "http_request_duration_seconds",
    "HTTP request latency in seconds",
    ["method", "endpoint"],
)
MONITORED_SITES = Gauge("monitored_sites_total", "Number of monitored sites")
SITE_UP = Gauge("site_up", "Whether the site is reachable (1=up, 0=down)", ["url"])
SITE_RESPONSE_TIME = Gauge(
    "site_response_time_seconds", "Latest response time of a monitored site", ["url"]
)

# ---------------------------------------------------------------------------
# In-memory store
# ---------------------------------------------------------------------------
sites_db: dict[str, dict] = {}


# ---------------------------------------------------------------------------
# Middleware – collect request metrics
# ---------------------------------------------------------------------------
class MetricsMiddleware(BaseHTTPMiddleware):
    async def dispatch(self, request, call_next):
        start = time.perf_counter()
        response = await call_next(request)
        duration = time.perf_counter() - start

        endpoint = request.url.path
        REQUEST_COUNT.labels(
            method=request.method,
            endpoint=endpoint,
            status_code=response.status_code,
        ).inc()
        REQUEST_LATENCY.labels(method=request.method, endpoint=endpoint).observe(
            duration
        )
        return response


# ---------------------------------------------------------------------------
# Lifespan
# ---------------------------------------------------------------------------
@asynccontextmanager
async def lifespan(app: FastAPI):
    logger.info("application_started", student="MOHAMMED EL KASIM – 20232022996")
    yield
    logger.info("application_stopped")


# ---------------------------------------------------------------------------
# App
# ---------------------------------------------------------------------------
app = FastAPI(
    title="Site Health Monitor",
    description="Monitor website health – ESOF401 Final Project by Mohammed El Kasim (20232022996)",
    version="1.0.0",
    lifespan=lifespan,
)
app.add_middleware(MetricsMiddleware)


# ---------------------------------------------------------------------------
# Schemas
# ---------------------------------------------------------------------------
class SiteCreate(BaseModel):
    url: HttpUrl
    name: str


class SiteResponse(BaseModel):
    id: str
    url: str
    name: str
    created_at: str


class HealthCheck(BaseModel):
    url: str
    status_code: int | None
    response_time_ms: float | None
    ssl_expiry_days: int | None
    is_up: bool
    checked_at: str
    error: str | None = None


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def check_ssl_expiry(hostname: str) -> int | None:
    try:
        ctx = ssl.create_default_context()
        with ctx.wrap_socket(socket.socket(), server_hostname=hostname) as s:
            s.settimeout(5)
            s.connect((hostname, 443))
            cert = s.getpeercert()
            expire_date = datetime.strptime(
                cert["notAfter"], "%b %d %H:%M:%S %Y %Z"
            ).replace(tzinfo=timezone.utc)
            return (expire_date - datetime.now(timezone.utc)).days
    except Exception:
        return None


async def probe_site(url: str) -> HealthCheck:
    checked_at = datetime.now(timezone.utc).isoformat()
    try:
        async with httpx.AsyncClient(timeout=10, follow_redirects=True) as client:
            start = time.perf_counter()
            resp = await client.get(url)
            elapsed_ms = (time.perf_counter() - start) * 1000

        from urllib.parse import urlparse

        hostname = urlparse(url).hostname
        ssl_days = check_ssl_expiry(hostname) if url.startswith("https") else None

        is_up = 200 <= resp.status_code < 400
        SITE_UP.labels(url=url).set(1 if is_up else 0)
        SITE_RESPONSE_TIME.labels(url=url).set(elapsed_ms / 1000)

        logger.info(
            "site_probed",
            url=url,
            status_code=resp.status_code,
            response_time_ms=round(elapsed_ms, 2),
            is_up=is_up,
        )
        return HealthCheck(
            url=url,
            status_code=resp.status_code,
            response_time_ms=round(elapsed_ms, 2),
            ssl_expiry_days=ssl_days,
            is_up=is_up,
            checked_at=checked_at,
        )
    except Exception as exc:
        SITE_UP.labels(url=url).set(0)
        logger.error("site_probe_failed", url=url, error=str(exc))
        return HealthCheck(
            url=url,
            status_code=None,
            response_time_ms=None,
            ssl_expiry_days=None,
            is_up=False,
            checked_at=checked_at,
            error=str(exc),
        )


# ---------------------------------------------------------------------------
# Endpoints
# ---------------------------------------------------------------------------
@app.get("/health")
async def health():
    logger.info("health_check")
    return {
        "status": "healthy",
        "timestamp": datetime.now(timezone.utc).isoformat(),
        "version": "1.0.0",
        "student": "MOHAMMED EL KASIM – 20232022996",
    }


@app.post("/sites", response_model=SiteResponse, status_code=status.HTTP_201_CREATED)
async def add_site(site: SiteCreate):
    site_id = str(uuid.uuid4())[:8]
    record = {
        "id": site_id,
        "url": str(site.url),
        "name": site.name,
        "created_at": datetime.now(timezone.utc).isoformat(),
    }
    sites_db[site_id] = record
    MONITORED_SITES.set(len(sites_db))
    logger.info("site_added", site_id=site_id, url=str(site.url), name=site.name)
    return record


@app.get("/sites", response_model=list[SiteResponse])
async def list_sites():
    logger.info("sites_listed", count=len(sites_db))
    return list(sites_db.values())


@app.delete("/sites/{site_id}", status_code=status.HTTP_204_NO_CONTENT)
async def delete_site(site_id: str):
    if site_id not in sites_db:
        logger.warning("site_not_found", site_id=site_id)
        raise HTTPException(status_code=404, detail="Site not found")
    removed = sites_db.pop(site_id)
    MONITORED_SITES.set(len(sites_db))
    logger.info("site_deleted", site_id=site_id, url=removed["url"])


@app.get("/sites/{site_id}/status", response_model=HealthCheck)
async def check_site(site_id: str):
    if site_id not in sites_db:
        logger.warning("site_not_found", site_id=site_id)
        raise HTTPException(status_code=404, detail="Site not found")
    site = sites_db[site_id]
    return await probe_site(site["url"])


@app.get("/metrics")
async def metrics():
    return Response(content=generate_latest(), media_type=CONTENT_TYPE_LATEST)
