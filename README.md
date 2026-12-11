# Site Health Monitor

**ESOF401 – Software Deployment and Maintenance – Final Project**
**Student:** Mohammed El Kasim – 20232022996
**University:** Istanbul Nisantasi University – 2026-27

A lightweight API that monitors website health (response time, status code, SSL certificate expiry). Built with Python/FastAPI and deployed with Docker, GitHub Actions, Prometheus/Grafana and Grafana Loki.

---

## Quick Start

### Prerequisites

- [Docker](https://docs.docker.com/get-docker/) and [Docker Compose](https://docs.docker.com/compose/install/)
- The **Loki Docker logging driver** plugin:

```bash
docker plugin install grafana/loki-docker-driver:3.3.2 --alias loki --grant-all-permissions
```

### Run everything

```bash
git clone https://github.com/YOUR_USERNAME/site-health-monitor.git
cd site-health-monitor
docker compose up --build -d
```

### Access the services

| Service              | URL                        |
| -------------------- | -------------------------- |
| Application API      | http://localhost:8000      |
| Health endpoint      | http://localhost:8000/health |
| Prometheus           | http://localhost:9090      |
| Grafana dashboards   | http://localhost:3000      |
| Grafana Loki         | (via Grafana → Explore)    |

Grafana default credentials: `admin` / `admin`

---

## API Endpoints

| Method   | Path                    | Description                        |
| -------- | ----------------------- | ---------------------------------- |
| `GET`    | `/health`               | Application health check           |
| `POST`   | `/sites`                | Add a site to monitor              |
| `GET`    | `/sites`                | List all monitored sites           |
| `DELETE` | `/sites/{id}`           | Remove a monitored site            |
| `GET`    | `/sites/{id}/status`    | Check a site's health now          |
| `GET`    | `/metrics`              | Prometheus metrics                 |

### Example usage

```bash
# Add a site
curl -X POST http://localhost:8000/sites \
  -H "Content-Type: application/json" \
  -d '{"url": "https://noursky.com", "name": "NourSky"}'

# Check its status (use the id from the response above)
curl http://localhost:8000/sites/<id>/status

# Generate some traffic for monitoring
for i in $(seq 1 20); do curl -s http://localhost:8000/health > /dev/null; done
```

---

## Architecture

```
┌─────────────┐    HTTP     ┌───────────────────┐
│   Client     │───────────▶│  FastAPI App       │
│  (curl/      │            │  :8000             │
│   browser)   │            │  /health           │
└─────────────┘            │  /sites            │
                            │  /metrics          │
                            └──┬────────┬────────┘
                               │        │
                    stdout logs│        │ /metrics
                               ▼        ▼
                    ┌──────────┐  ┌──────────────┐
                    │  Loki    │  │  Prometheus   │
                    │  :3100   │  │  :9090        │
                    └────┬─────┘  └──────┬───────┘
                         │               │
                         ▼               ▼
                    ┌────────────────────────────┐
                    │        Grafana :3000        │
                    │  Dashboards + Log Explorer  │
                    └────────────────────────────┘
```

---

## Tools Used

| Phase        | Tool                | Why                                                        |
| ------------ | ------------------- | ---------------------------------------------------------- |
| Packaging    | Docker              | Industry standard; single command to run the whole stack    |
| Deployment   | GitHub Actions      | Free for public repos; built into GitHub; YAML is simple   |
| Monitoring   | Prometheus + Grafana | Prometheus scrapes metrics natively; Grafana visualises them|
| Logging      | Grafana Loki (bonus)| Lightweight; integrates with the same Grafana instance      |

---

## Running Tests Locally

```bash
pip install -r requirements.txt
pytest tests/ -v
```

---

## Project Structure

```
site-health-monitor/
├── app/
│   ├── __init__.py
│   ├── main.py              # FastAPI application
│   └── logging_config.py    # Structured JSON logging
├── tests/
│   └── test_app.py          # Automated tests
├── prometheus/
│   └── prometheus.yml       # Prometheus scrape config
├── grafana/
│   ├── provisioning/
│   │   ├── datasources/
│   │   │   └── datasources.yml
│   │   └── dashboards/
│   │       └── dashboards.yml
│   └── dashboards/
│       └── site-health.json # Pre-built Grafana dashboard
├── .github/
│   └── workflows/
│       └── ci.yml           # GitHub Actions CI/CD pipeline
├── Dockerfile
├── docker-compose.yml
├── requirements.txt
└── README.md
```
