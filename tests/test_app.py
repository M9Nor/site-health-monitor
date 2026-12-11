import pytest
from httpx import ASGITransport, AsyncClient
from app.main import app


@pytest.fixture
def anyio_backend():
    return "asyncio"


@pytest.mark.asyncio
async def test_health_endpoint():
    """Health endpoint returns status healthy with student info."""
    async with AsyncClient(
        transport=ASGITransport(app=app), base_url="http://test"
    ) as client:
        resp = await client.get("/health")
    assert resp.status_code == 200
    data = resp.json()
    assert data["status"] == "healthy"
    assert "20232022996" in data["student"]


@pytest.mark.asyncio
async def test_add_and_list_sites():
    """Adding a site returns 201 and it appears in the list."""
    async with AsyncClient(
        transport=ASGITransport(app=app), base_url="http://test"
    ) as client:
        resp = await client.post(
            "/sites",
            json={"url": "https://example.com", "name": "Example"},
        )
        assert resp.status_code == 201
        site = resp.json()
        assert site["name"] == "Example"
        site_id = site["id"]

        resp = await client.get("/sites")
        assert resp.status_code == 200
        urls = [s["url"] for s in resp.json()]
        assert "https://example.com/" in urls or "https://example.com" in urls

        resp = await client.delete(f"/sites/{site_id}")
        assert resp.status_code == 204


@pytest.mark.asyncio
async def test_site_not_found():
    """Requesting a non-existent site returns 404."""
    async with AsyncClient(
        transport=ASGITransport(app=app), base_url="http://test"
    ) as client:
        resp = await client.get("/sites/nonexistent/status")
    assert resp.status_code == 404


@pytest.mark.asyncio
async def test_metrics_endpoint():
    """Metrics endpoint returns Prometheus text format."""
    async with AsyncClient(
        transport=ASGITransport(app=app), base_url="http://test"
    ) as client:
        resp = await client.get("/metrics")
    assert resp.status_code == 200
    assert "http_requests_total" in resp.text
