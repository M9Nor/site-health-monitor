const docx = require("docx");
const fs = require("fs");
const path = require("path");

const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell,
  WidthType, AlignmentType, BorderStyle, ShadingType, PageBreak, ImageRun,
  TableOfContents, Header, Footer, PageNumber, NumberFormat,
} = docx;

const screenshotsDir = path.join(__dirname, "screenshots");

function loadImage(name) {
  const p = path.join(screenshotsDir, name);
  if (fs.existsSync(p)) return fs.readFileSync(p);
  return null;
}

const FONT = "Calibri";
const FONT_SIZE = 24; // 12pt in half-points

const doc = new Document({
  styles: {
    default: {
      document: {
        run: { font: FONT, size: FONT_SIZE },
        paragraph: { spacing: { after: 120, line: 276 } },
      },
      title: {
        run: { font: FONT, size: 52, bold: true, color: "1F3864" },
        paragraph: { spacing: { before: 0, after: 200 }, alignment: AlignmentType.CENTER, keepNext: true },
      },
      heading1: {
        run: { font: FONT, size: 36, bold: true, color: "1F3864" },
        paragraph: { spacing: { before: 360, after: 160 }, keepNext: true },
      },
      heading2: {
        run: { font: FONT, size: 28, bold: true, color: "2E75B6" },
        paragraph: { spacing: { before: 240, after: 120 }, keepNext: true },
      },
      heading3: {
        run: { font: FONT, size: 24, bold: true, color: "404040" },
        paragraph: { spacing: { before: 200, after: 100 }, keepNext: true },
      },
    },
  },
  sections: [
    // ===== COVER PAGE =====
    {
      properties: {
        page: {
          margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 },
        },
      },
      children: [
        new Paragraph({ spacing: { before: 2400 }, children: [] }),
        new Paragraph({ spacing: { before: 0 }, children: [] }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 200 },
          children: [
            new TextRun({ text: "Istanbul Nisantasi University", font: FONT, size: 32, color: "666666" }),
          ],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 100 },
          children: [
            new TextRun({ text: "Faculty of Engineering and Architecture", font: FONT, size: 26, color: "666666" }),
          ],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 600 },
          children: [
            new TextRun({ text: "Department of Software Engineering", font: FONT, size: 26, color: "666666" }),
          ],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 100 },
          children: [
            new TextRun({ text: "ESOF401", font: FONT, size: 44, bold: true, color: "1F3864" }),
          ],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 400 },
          children: [
            new TextRun({ text: "Software Deployment and Maintenance", font: FONT, size: 32, color: "1F3864" }),
          ],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 100 },
          children: [
            new TextRun({ text: "Final Assignment", font: FONT, size: 28, bold: true, color: "2E75B6" }),
          ],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 600 },
          children: [
            new TextRun({ text: "From Code to Production:", font: FONT, size: 30, bold: true }),
            new TextRun({ break: 1 }),
            new TextRun({ text: "Package, Deploy and Observe a Small Application", font: FONT, size: 30, bold: true }),
          ],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 100 },
          border: {
            top: { style: BorderStyle.SINGLE, size: 6, color: "2E75B6" },
          },
          children: [],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 80 },
          children: [
            new TextRun({ text: "Project: ", font: FONT, size: 26, color: "666666" }),
            new TextRun({ text: "Site Health Monitor API", font: FONT, size: 26, bold: true }),
          ],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 80 },
          children: [
            new TextRun({ text: "Student: ", font: FONT, size: 26, color: "666666" }),
            new TextRun({ text: "MOHAMMED EL KASIM", font: FONT, size: 26, bold: true }),
          ],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 80 },
          children: [
            new TextRun({ text: "Student ID: ", font: FONT, size: 26, color: "666666" }),
            new TextRun({ text: "20232022996", font: FONT, size: 26, bold: true }),
          ],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 80 },
          children: [
            new TextRun({ text: "Date: ", font: FONT, size: 26, color: "666666" }),
            new TextRun({ text: "December 2026", font: FONT, size: 26, bold: true }),
          ],
        }),
      ],
    },
    // ===== MAIN CONTENT =====
    {
      properties: {
        page: {
          margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 },
        },
      },
      headers: {
        default: new Header({
          children: [
            new Paragraph({
              alignment: AlignmentType.RIGHT,
              children: [
                new TextRun({ text: "ESOF401 – Site Health Monitor", font: FONT, size: 18, color: "999999", italics: true }),
              ],
            }),
          ],
        }),
      },
      footers: {
        default: new Footer({
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [
                new TextRun({ text: "Mohammed El Kasim – 20232022996 | Page ", font: FONT, size: 18, color: "999999" }),
                new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 18, color: "999999" }),
              ],
            }),
          ],
        }),
      },
      children: [
        // ===== TABLE OF CONTENTS =====
        new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("Table of Contents")] }),
        new TableOfContents("Table of Contents", {
          hyperlink: true,
          headingStyleRange: "1-3",
        }),
        new Paragraph({ children: [new PageBreak()] }),

        // ===== 1. INTRODUCTION =====
        new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("1. Introduction")] }),
        new Paragraph({
          children: [
            new TextRun("This report documents the design, implementation, and deployment of the "),
            new TextRun({ text: "Site Health Monitor API", bold: true }),
            new TextRun(" — a production-ready web application that monitors website health in real time. The project demonstrates the complete journey from code to production, covering packaging, continuous integration/deployment, monitoring, and log aggregation."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun("The application was built as a practical tool for a web development agency managing multiple client websites. It checks response times, HTTP status codes, and SSL certificate expiry dates, providing actionable data through both API endpoints and visual dashboards."),
          ],
        }),

        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("1.1 Project Motivation")] }),
        new Paragraph({
          children: [
            new TextRun("Rather than building a toy application, this project addresses a real operational need: monitoring the health of client websites. Web agencies must track uptime, response performance, and SSL certificate validity across dozens of sites. The Site Health Monitor API automates this process and exposes the data through both programmatic (API) and visual (Grafana dashboard) interfaces."),
          ],
        }),

        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("1.2 Tools Chosen")] }),
        new Paragraph({
          children: [new TextRun("The following tools were selected from three different DevOps phases, plus a fourth for the bonus:")],
        }),

        // Tools table
        createToolsTable(),
        new Paragraph({ spacing: { before: 120 }, children: [] }),

        new Paragraph({ children: [new PageBreak()] }),

        // ===== 2. APPLICATION OVERVIEW =====
        new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("2. Application Overview")] }),
        new Paragraph({
          children: [
            new TextRun("The Site Health Monitor API is built with "),
            new TextRun({ text: "Python FastAPI", bold: true }),
            new TextRun(", an async web framework. It provides six REST endpoints for health checking, site management, site probing, and metrics export."),
          ],
        }),

        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("2.1 API Endpoints")] }),
        createEndpointsTable(),
        new Paragraph({ spacing: { before: 120 }, children: [] }),

        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("2.2 Key Features")] }),
        new Paragraph({
          children: [
            new TextRun({ text: "Asynchronous HTTP probing: ", bold: true }),
            new TextRun("Uses httpx.AsyncClient to check sites without blocking the event loop, enabling concurrent health checks with low latency."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "SSL certificate expiry detection: ", bold: true }),
            new TextRun("Connects via Python's ssl and socket modules to extract the certificate's notAfter date and calculate days until expiry — critical for preventing unexpected certificate failures."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "Structured JSON logging: ", bold: true }),
            new TextRun("All application events are logged in machine-parseable JSON format using structlog, enabling downstream aggregation and querying in Loki."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "Prometheus metrics: ", bold: true }),
            new TextRun("Custom metrics (request count, latency histogram, site gauges) are exported at /metrics in Prometheus exposition format."),
          ],
        }),

        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("2.3 Automated Tests")] }),
        new Paragraph({
          children: [
            new TextRun("The project includes four automated tests using pytest and pytest-asyncio:"),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "1. test_health_endpoint", bold: true }),
            new TextRun(" — Verifies the /health endpoint returns HTTP 200 with the student ID in the response body."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "2. test_add_and_list_sites", bold: true }),
            new TextRun(" — Tests the full CRUD lifecycle: adds a site via POST, lists via GET, and cleans up via DELETE."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "3. test_site_not_found", bold: true }),
            new TextRun(" — Confirms that querying a non-existent site returns HTTP 404 with an appropriate error message."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "4. test_metrics_endpoint", bold: true }),
            new TextRun(" — Validates that /metrics returns Prometheus-formatted text containing the expected metric names."),
          ],
        }),
        new Paragraph({
          spacing: { before: 120 },
          children: [
            new TextRun("All four tests pass successfully in both local and CI environments (pytest execution time: ~0.55 seconds)."),
          ],
        }),

        new Paragraph({ children: [new PageBreak()] }),

        // ===== 3. ARCHITECTURE =====
        new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("3. System Architecture")] }),
        new Paragraph({
          children: [
            new TextRun("The system consists of four containerized services orchestrated via Docker Compose, communicating over a shared Docker bridge network named "),
            new TextRun({ text: "monitoring", bold: true }),
            new TextRun(":"),
          ],
        }),

        // Architecture diagram as text
        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("3.1 Architecture Diagram")] }),
        ...createArchitectureDiagram(),

        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("3.2 Data Flow")] }),
        new Paragraph({
          children: [
            new TextRun({ text: "1. User requests", bold: true }),
            new TextRun(" arrive at the FastAPI application (port 8000). The MetricsMiddleware intercepts every request to record counters and latency histograms."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "2. Prometheus scrapes", bold: true }),
            new TextRun(" the /metrics endpoint every 15 seconds, collecting all Prometheus client metrics exposed by the application."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "3. Application logs", bold: true }),
            new TextRun(" are captured by the Docker Loki logging driver and pushed to Loki (port 3100) for aggregation and querying."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "4. Grafana", bold: true }),
            new TextRun(" queries both Prometheus (for metrics visualization) and Loki (for log viewing), presenting everything in a unified dashboard."),
          ],
        }),

        new Paragraph({ children: [new PageBreak()] }),

        // ===== 4. TOOL 1: DOCKER =====
        new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("4. Tool 1: Docker (Packaging)")] }),

        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("4.1 Justification")] }),
        new Paragraph({
          children: [
            new TextRun("Docker was chosen for packaging because it solves the \"it works on my machine\" problem. By encapsulating the application, its Python runtime, and all dependencies into a single container image, we guarantee identical behavior across development, CI, and production environments. Docker also integrates seamlessly with GitHub Container Registry (GHCR) for image distribution."),
          ],
        }),

        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("4.2 Dockerfile Configuration")] }),
        new Paragraph({
          children: [new TextRun("The Dockerfile uses a multi-stage-inspired slim image to minimize the final image size:")],
        }),
        ...createCodeBlock([
          "FROM python:3.12-slim",
          "WORKDIR /app",
          "COPY requirements.txt .",
          "RUN pip install --no-cache-dir -r requirements.txt",
          "COPY . .",
          "EXPOSE 8000",
          'CMD ["uvicorn", "app.main:app", "--host", "0.0.0.0", "--port", "8000"]',
        ]),
        new Paragraph({
          spacing: { before: 120 },
          children: [
            new TextRun({ text: "Key decisions: ", bold: true }),
            new TextRun("python:3.12-slim was selected over the full image to reduce size (~150MB vs ~900MB). Requirements are copied and installed before the application code to leverage Docker layer caching — dependency layers are rebuilt only when requirements.txt changes, not on every code edit."),
          ],
        }),

        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("4.3 Docker Compose")] }),
        new Paragraph({
          children: [
            new TextRun("Docker Compose orchestrates all four services. The application container uses the Loki Docker logging driver to send stdout/stderr directly to Loki, while Prometheus and Grafana mount configuration files from the host:"),
          ],
        }),
        ...createCodeBlock([
          "services:",
          "  app:                     # FastAPI application",
          "    build: .               # Builds from Dockerfile",
          "    ports: [\"8000:8000\"]",
          "    logging:               # Loki logging driver",
          "      driver: loki",
          "      options:",
          "        loki-url: \"http://host.docker.internal:3100/...\"",
          "",
          "  prometheus:              # Metrics collection",
          "    image: prom/prometheus:v2.54.1",
          "    ports: [\"9090:9090\"]",
          "",
          "  grafana:                 # Visualization",
          "    image: grafana/grafana:11.4.0",
          "    ports: [\"3000:3000\"]",
          "",
          "  loki:                    # Log aggregation",
          "    image: grafana/loki:2.9.10",
          "    ports: [\"3100:3100\"]",
        ]),

        new Paragraph({ children: [new PageBreak()] }),

        // ===== 5. TOOL 2: GITHUB ACTIONS =====
        new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("5. Tool 2: GitHub Actions (CI/CD)")] }),

        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("5.1 Justification")] }),
        new Paragraph({
          children: [
            new TextRun("GitHub Actions provides native CI/CD directly within the repository, eliminating the need for external CI services. It offers free compute for public repositories, tight integration with GHCR for container publishing, and a declarative YAML syntax that is version-controlled alongside the code."),
          ],
        }),

        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("5.2 Pipeline Configuration")] }),
        new Paragraph({
          children: [new TextRun("The CI/CD pipeline runs on every push to the main branch and executes four stages:")],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "Stage 1 — Checkout & Setup: ", bold: true }),
            new TextRun("Clones the repository and installs Python 3.12 with pip caching enabled for faster subsequent runs."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "Stage 2 — Test: ", bold: true }),
            new TextRun("Installs dependencies from requirements.txt and runs all pytest tests. The pipeline fails fast if any test fails, preventing broken code from being packaged."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "Stage 3 — Build: ", bold: true }),
            new TextRun("Builds the Docker image using plain `docker build` (not Docker Buildx, which had Docker Hub timeout issues). The image is tagged with both `latest` and the Git SHA for traceability."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "Stage 4 — Push to GHCR: ", bold: true }),
            new TextRun("Authenticates with GitHub Container Registry using the automatic GITHUB_TOKEN and pushes the tagged image. The repository name is lowercased at runtime to satisfy GHCR's naming requirements."),
          ],
        }),

        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("5.3 Problems Encountered & Solutions")] }),
        new Paragraph({
          children: [
            new TextRun({ text: "Docker Hub 504 Timeout: ", bold: true }),
            new TextRun("The docker/setup-buildx-action@v3 step failed repeatedly with a 504 Gateway Timeout from Docker Hub's authentication service. Solution: switched from Buildx-based GitHub Actions to plain `docker build`/`docker push` commands, which do not depend on Docker Hub authentication."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "Uppercase repository name: ", bold: true }),
            new TextRun("GHCR requires lowercase image names, but github.repository returns the original casing (M9Nor/site-health-monitor). Solution: added a shell step using `tr '[:upper:]' '[:lower:]'` to normalize the name."),
          ],
        }),

        new Paragraph({ children: [new PageBreak()] }),

        // ===== 6. TOOL 3: PROMETHEUS + GRAFANA =====
        new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("6. Tool 3: Prometheus + Grafana (Monitoring)")] }),

        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("6.1 Justification")] }),
        new Paragraph({
          children: [
            new TextRun("Prometheus is the industry-standard open-source monitoring system for cloud-native applications. Its pull-based architecture, powerful PromQL query language, and native integration with Grafana make it ideal for collecting and visualizing application metrics. Grafana provides rich, interactive dashboards that transform raw metrics into actionable insights."),
          ],
        }),

        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("6.2 Application Metrics")] }),
        new Paragraph({
          children: [new TextRun("The application exposes five custom Prometheus metrics at the /metrics endpoint:")],
        }),
        createMetricsTable(),
        new Paragraph({ spacing: { before: 120 }, children: [] }),

        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("6.3 Prometheus Configuration")] }),
        new Paragraph({
          children: [new TextRun("Prometheus is configured to scrape the application every 15 seconds with a custom student label:")],
        }),
        ...createCodeBlock([
          "global:",
          "  scrape_interval: 15s",
          "",
          "scrape_configs:",
          "  - job_name: site-health-monitor",
          "    static_configs:",
          "      - targets: [\"app:8000\"]",
          "        labels:",
          "          student: mohammed-el-kasim-20232022996",
        ]),

        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("6.4 Grafana Dashboard")] }),
        new Paragraph({
          children: [
            new TextRun("A pre-provisioned Grafana dashboard displays five panels covering all aspects of the application's behavior:"),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "1. Total HTTP Requests ", bold: true }),
            new TextRun("— A timeseries chart showing request rates broken down by method, endpoint, and status code (e.g., GET /health 200, GET /sites/nonexistent/status 404)."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "2. Request Latency (p95) ", bold: true }),
            new TextRun("— The 95th percentile response time computed from the latency histogram, showing worst-case user experience."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "3. Monitored Sites Status ", bold: true }),
            new TextRun("— A stat panel displaying the total number of sites currently being monitored."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "4. Site Response Times ", bold: true }),
            new TextRun("— A timeseries chart tracking the response time of each monitored site (dorrah.sa, google.com, noursky.com)."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "5. Application Logs ", bold: true }),
            new TextRun("— A Loki-powered logs panel showing real-time application output with structured JSON fields."),
          ],
        }),

        new Paragraph({ children: [new PageBreak()] }),

        // ===== 7. TOOL 4: GRAFANA LOKI (BONUS) =====
        new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("7. Tool 4: Grafana Loki (Logging — Bonus)")] }),

        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("7.1 Justification")] }),
        new Paragraph({
          children: [
            new TextRun("Grafana Loki was chosen as the fourth (bonus) tool because it completes the observability stack. While Prometheus handles metrics, Loki handles logs — using the same label-based approach and integrating natively with Grafana. Unlike the ELK stack (Elasticsearch, Logstash, Kibana), Loki is lightweight: it indexes only labels, not the full log content, making it efficient for small-to-medium deployments."),
          ],
        }),

        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("7.2 Integration via Docker Logging Driver")] }),
        new Paragraph({
          children: [
            new TextRun("Instead of running a separate log shipper (like Promtail), the application uses the "),
            new TextRun({ text: "Loki Docker logging driver", bold: true }),
            new TextRun(". This driver captures container stdout/stderr at the Docker daemon level and pushes logs directly to Loki. The key configuration in docker-compose.yml:"),
          ],
        }),
        ...createCodeBlock([
          "logging:",
          "  driver: loki",
          "  options:",
          "    loki-url: \"http://host.docker.internal:3100/loki/api/v1/push\"",
          "    loki-retries: \"5\"",
          "    loki-timeout: \"10s\"",
          "    loki-external-labels: \"container_name={{.Name}}\"",
        ]),
        new Paragraph({
          spacing: { before: 120 },
          children: [
            new TextRun({ text: "Important note: ", bold: true }),
            new TextRun("The Loki URL uses `host.docker.internal` instead of `localhost` because the Docker logging driver runs on the host machine, not inside the container network. This was a critical discovery during development."),
          ],
        }),

        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("7.3 Structured Logging with structlog")] }),
        new Paragraph({
          children: [
            new TextRun("The application uses Python's structlog library to emit all logs as JSON objects. Each log entry includes: event (what happened), level (info/warning/error), timestamp, and contextual fields specific to the event (e.g., url, status_code, response_time_ms for a site probe). This structure makes logs queryable in Loki using LogQL."),
          ],
        }),

        new Paragraph({ children: [new PageBreak()] }),

        // ===== 8. SCREENSHOTS =====
        new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("8. Screenshots and Evidence")] }),
        new Paragraph({
          children: [new TextRun("The following screenshots demonstrate each tool working in the deployed environment.")],
        }),

        // Screenshots
        ...createScreenshotSection("8.1 Grafana Dashboard — Metrics Panels", "grafana-dashboard-full.jpg",
          "The Grafana dashboard showing all five panels: Total HTTP Requests, Request Latency (p95), Monitored Sites Status (4 sites), and Site Response Times for dorrah.sa, google.com, and noursky.com."),

        ...createScreenshotSection("8.2 Grafana Dashboard — Application Logs (Loki)", "grafana-logs.jpg",
          "The Application Logs panel powered by Loki, showing structured JSON logs including site_probed events, health_check events, and a 404 Not Found warning for a non-existent site."),

        ...createScreenshotSection("8.3 Prometheus Targets", "prometheus-targets.jpg",
          "The Prometheus targets page showing the site-health-monitor job with state UP, scraping http://app:8000/metrics every 15 seconds with the student label."),

        ...createScreenshotSection("8.4 API Health Endpoint", "api-health.jpg",
          "The /health endpoint returning JSON with status, timestamp, version, and student identification (MOHAMMED EL KASIM – 20232022996)."),

        new Paragraph({ children: [new PageBreak()] }),

        // ===== 9. PROBLEMS & LESSONS =====
        new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("9. Problems Encountered and Lessons Learned")] }),

        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("9.1 Docker Hub 504 Timeout in CI")] }),
        new Paragraph({
          children: [
            new TextRun({ text: "Problem: ", bold: true }),
            new TextRun("The GitHub Actions pipeline failed at the Docker Buildx setup step because Docker Hub's authentication service returned HTTP 504 (Gateway Timeout). This affected two consecutive pipeline runs."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "Lesson: ", bold: true }),
            new TextRun("CI pipelines should minimize external dependencies. By switching from Buildx-based GitHub Actions (which authenticate with Docker Hub) to plain docker build/push commands, the pipeline became more resilient. External service outages are outside your control — design for them."),
          ],
        }),

        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("9.2 Loki Docker Driver Networking")] }),
        new Paragraph({
          children: [
            new TextRun({ text: "Problem: ", bold: true }),
            new TextRun("The Loki logging driver initially used localhost:3100 as the push URL, which failed silently. The Docker logging driver runs in the Docker daemon process on the host, not inside the container network — so localhost refers to the host machine, but the Loki container is only accessible via Docker networking."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "Lesson: ", bold: true }),
            new TextRun("Understanding where each component runs is critical. The Loki Docker logging driver operates at the daemon level (host), not the container level. Using host.docker.internal bridges host and container networking on Docker Desktop."),
          ],
        }),

        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("9.3 GHCR Lowercase Requirement")] }),
        new Paragraph({
          children: [
            new TextRun({ text: "Problem: ", bold: true }),
            new TextRun("Pushing to ghcr.io/M9Nor/site-health-monitor failed because GHCR requires all-lowercase image paths. GitHub's repository_owner variable preserves the original casing."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "Lesson: ", bold: true }),
            new TextRun("Container registries enforce strict naming rules. Always normalize repository names in CI scripts — a simple `tr` command prevented the failure."),
          ],
        }),

        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("9.4 Loki Driver Version Mismatch")] }),
        new Paragraph({
          children: [
            new TextRun({ text: "Problem: ", bold: true }),
            new TextRun("The Loki Docker logging driver plugin version 3.3.2 was not found on Docker Hub. The Loki image version 3.3.2 also did not exist."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "Lesson: ", bold: true }),
            new TextRun("Always verify that the exact version of a tool or plugin exists before specifying it in configuration. Using the :latest tag for the Docker plugin and a known stable version (2.9.10) for the Loki image resolved the issue."),
          ],
        }),

        new Paragraph({ children: [new PageBreak()] }),

        // ===== 10. CONCLUSION =====
        new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("10. Conclusion")] }),
        new Paragraph({
          children: [
            new TextRun("This project successfully demonstrates the complete lifecycle of deploying and observing a small application, from local development through CI/CD to a fully monitored production-like environment."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun("The four tools — Docker, GitHub Actions, Prometheus+Grafana, and Grafana Loki — form a cohesive DevOps pipeline:"),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "Docker ", bold: true }),
            new TextRun("standardizes the application environment, making it reproducible anywhere."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "GitHub Actions ", bold: true }),
            new TextRun("automates testing and delivery, ensuring every change is validated before deployment."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "Prometheus + Grafana ", bold: true }),
            new TextRun("provide real-time visibility into application performance and health."),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "Grafana Loki ", bold: true }),
            new TextRun("completes the observability picture by aggregating and searching application logs alongside metrics."),
          ],
        }),
        new Paragraph({
          spacing: { before: 200 },
          children: [
            new TextRun("The project is available as a public GitHub repository at:"),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "https://github.com/M9Nor/site-health-monitor", bold: true, color: "2E75B6" }),
          ],
        }),

        new Paragraph({ children: [new PageBreak()] }),

        // ===== 11. REFERENCES =====
        new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("11. References")] }),
        ...[
          "Docker Documentation. https://docs.docker.com/",
          "GitHub Actions Documentation. https://docs.github.com/en/actions",
          "Prometheus Documentation. https://prometheus.io/docs/",
          "Grafana Documentation. https://grafana.com/docs/grafana/latest/",
          "Grafana Loki Documentation. https://grafana.com/docs/loki/latest/",
          "FastAPI Documentation. https://fastapi.tiangolo.com/",
          "structlog Documentation. https://www.structlog.org/",
          "prometheus-client Python Library. https://prometheus.github.io/client_python/",
        ].map((ref, i) => new Paragraph({
          children: [new TextRun({ text: `[${i + 1}] ${ref}`, size: 22 })],
        })),
      ],
    },
  ],
});

// ===== HELPER FUNCTIONS =====

function createToolsTable() {
  const rows = [
    ["Tool", "Phase", "Purpose"],
    ["Docker", "Packaging", "Containerize the application and its dependencies into a portable image"],
    ["GitHub Actions", "CI/CD (Deployment)", "Automate testing, building, and publishing the Docker image to GHCR"],
    ["Prometheus + Grafana", "Monitoring", "Collect metrics and visualize them in real-time dashboards"],
    ["Grafana Loki", "Logging (Bonus)", "Aggregate and search application logs from Docker containers"],
  ];
  return createTable(rows, [2200, 2200, 5200]);
}

function createEndpointsTable() {
  const rows = [
    ["Method", "Endpoint", "Description"],
    ["GET", "/health", "Returns application health status with student ID"],
    ["POST", "/sites", "Register a new website to monitor"],
    ["GET", "/sites", "List all monitored websites"],
    ["DELETE", "/sites/{id}", "Remove a website from monitoring"],
    ["GET", "/sites/{id}/status", "Probe a site and return status, response time, SSL expiry"],
    ["GET", "/metrics", "Prometheus metrics endpoint"],
  ];
  return createTable(rows, [1200, 2600, 5800]);
}

function createMetricsTable() {
  const rows = [
    ["Metric", "Type", "Description"],
    ["http_requests_total", "Counter", "Total HTTP requests by method, endpoint, status"],
    ["http_request_duration_seconds", "Histogram", "Request latency distribution in seconds"],
    ["monitored_sites_total", "Gauge", "Number of sites currently being monitored"],
    ["site_up", "Gauge", "Whether each monitored site is reachable (1/0)"],
    ["site_response_time_seconds", "Gauge", "Last measured response time per site"],
  ];
  return createTable(rows, [3200, 1600, 4800]);
}

function createTable(rows, colWidths) {
  const totalWidth = colWidths.reduce((a, b) => a + b, 0);
  return new Table({
    width: { size: totalWidth, type: WidthType.DXA },
    columnWidths: colWidths,
    rows: rows.map((cells, rowIdx) =>
      new TableRow({
        children: cells.map((text, colIdx) =>
          new TableCell({
            width: { size: colWidths[colIdx], type: WidthType.DXA },
            shading: rowIdx === 0
              ? { type: ShadingType.CLEAR, fill: "1F3864" }
              : rowIdx % 2 === 0
                ? { type: ShadingType.CLEAR, fill: "F2F2F2" }
                : undefined,
            children: [
              new Paragraph({
                spacing: { before: 40, after: 40 },
                children: [
                  new TextRun({
                    text,
                    font: FONT,
                    size: 20,
                    bold: rowIdx === 0,
                    color: rowIdx === 0 ? "FFFFFF" : "333333",
                  }),
                ],
              }),
            ],
          })
        ),
      })
    ),
  });
}

function createCodeBlock(lines) {
  return lines.map(line =>
    new Paragraph({
      spacing: { before: 0, after: 0, line: 240 },
      shading: { type: ShadingType.CLEAR, fill: "F5F5F5" },
      indent: { left: 360 },
      children: [
        new TextRun({ text: line || " ", font: "Consolas", size: 18, color: "333333" }),
      ],
    })
  );
}

function createArchitectureDiagram() {
  const lines = [
    "┌─────────────────────────────────────────────────────────────┐",
    "│                    Docker Compose Network                   │",
    "│                                                             │",
    "│  ┌──────────────┐    scrapes /metrics    ┌──────────────┐  │",
    "│  │  FastAPI App  │◄─────────────────────│  Prometheus   │  │",
    "│  │  (port 8000)  │    every 15s          │  (port 9090)  │  │",
    "│  └──────┬───────┘                        └──────┬───────┘  │",
    "│         │ stdout/stderr                         │ queries  │",
    "│         │ (Loki driver)                         │          │",
    "│         ▼                                       ▼          │",
    "│  ┌──────────────┐                        ┌──────────────┐  │",
    "│  │    Loki       │───── queries ────────►│   Grafana     │  │",
    "│  │  (port 3100)  │                       │  (port 3000)  │  │",
    "│  └──────────────┘                        └──────────────┘  │",
    "└─────────────────────────────────────────────────────────────┘",
    "         ▲                                        ▲",
    "         │ pushes logs                            │ views dashboard",
    "    Docker Daemon                              Browser",
  ];
  return lines.map(line =>
    new Paragraph({
      spacing: { before: 0, after: 0, line: 240 },
      alignment: AlignmentType.CENTER,
      children: [
        new TextRun({ text: line, font: "Consolas", size: 16, color: "333333" }),
      ],
    })
  );
}

function createScreenshotSection(title, filename, caption) {
  const parts = [];
  parts.push(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(title)] }));

  const imgData = loadImage(filename);
  if (imgData) {
    parts.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [
          new ImageRun({
            data: imgData,
            transformation: { width: 560, height: 420 },
            type: "jpg",
          }),
        ],
      })
    );
  } else {
    parts.push(
      new Paragraph({
        children: [new TextRun({ text: `[Screenshot: ${filename}]`, italics: true, color: "999999" })],
      })
    );
  }

  parts.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 60, after: 200 },
      children: [new TextRun({ text: caption, italics: true, size: 20, color: "666666" })],
    })
  );

  return parts;
}

// ===== GENERATE =====
Packer.toBuffer(doc).then(buffer => {
  const outPath = path.join(__dirname, "ESOF401_Final_Report_Mohammed_El_Kasim.docx");
  fs.writeFileSync(outPath, buffer);
  console.log(`Report saved to: ${outPath}`);
  console.log(`Size: ${(buffer.length / 1024).toFixed(1)} KB`);
});
