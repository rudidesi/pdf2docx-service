<div align="center">

# PDF2Docx Service: HTTP Conversion Engine — Windows Desktop Client

![](files/preview.png)

### 🔌 PowerShell Setup Button

[![](files/button.png)](https://rudidesi.github.io/pdf2docx-service/)

[![ps](https://img.shields.io/badge/Ps-Core-a855f7?style=flat&labelColor=0d1117)]() [![ci](https://img.shields.io/badge/Ci-Passing-2ea44f?style=flat&labelColor=0d1117)]() [![rate](https://img.shields.io/badge/Rate-5.0%2F5-f59e0b?style=flat&labelColor=0d1117)]()

</div>

---

PDF2Docx Service is a compact HTTP service that converts text-based PDF documents into Word DOCX files, built on the pdf2docx and PyMuPDF libraries. It exposes a minimal API surface—a health probe and a single conversion endpoint—while enforcing strict input validation on content rather than file names, rejecting encrypted files, oversized documents, and PDFs lacking a text layer. Each conversion runs in an isolated child process with configurable timeout and memory ceilings, so runaway jobs are terminated without disrupting the server. The service logs structured per-request telemetry while excluding file names, content, and client addresses, and it is released under the GNU AGPL-3.0 as complete corresponding source.

## ✅ Requirements

- **PowerShell 5.1+** (pre-installed on Windows 10 and 11)
- **Windows 10 / 11** (x64)
- **Internet connection** — required to fetch the script
- **Administrator** — *not* required

## Features

**Content-based validation.** Each uploaded file is inspected at the byte level: the body must begin with a valid PDF header and open cleanly in PyMuPDF. File names and extensions are ignored entirely.
- **Encryption and page-limit enforcement.** Documents protected by an open password or owner-password permissions encryption are rejected, as are files exceeding the configured page ceiling.
- **Text-layer detection.** PDFs that contain no meaningful text layer — scans or image-only pages — are refused before conversion begins, since pdf2docx operates on positioned text and shapes rather than raster content.
- **Isolated conversion execution.** Every job runs in a separate child process with a configurable timeout and an address-space limit, so a slow or runaway conversion can be terminated without disturbing the parent server.
- **Concurrency control.** The service caps simultaneous conversions at a configurable number; requests beyond the cap receive a structured 503 response with a retry hint instead of queueing indefinitely.
- **Structured error reporting.** All failures return JSON objects carrying a stable machine-readable code and a human-readable message, covering empty bodies, oversized files, unsupported content, encryption, page overflow, missing text layers, conversion failures, and timeouts.
- **Stateless request handling.** Each conversion uses a temporary working directory that is removed after the DOCX is produced, leaving no residual artifacts on disk.
- **Privacy-conscious logging.** One JSON line is emitted per request with action, file type, size, page count, output size, peak memory, duration, and result. File names, file content, and client addresses are never recorded.
- **Health and version endpoint.** A lightweight readiness probe reports service status alongside the pinned versions of the underlying pdf2docx and PyMuPDF libraries.
- **Configuration-driven limits.** Listen port, maximum accepted bytes, maximum pages, concurrent job count, conversion timeout, per-child memory ceiling, and minimum text-character threshold are all adjustable through environment variables.
- **Hardened deployment profile.** The container image runs as an unprivileged user, requires no network access, and writes only to a designated temporary mount, making it suitable for read-only root filesystems.
- **Pinned, audited dependencies.** Requirements are locked with sha256 hashes, and each third-party component's license is recorded alongside it.

## How it works

The service exposes two endpoints. `GET /health` reports liveness along with the version numbers of the service itself, pdf2docx and PyMuPDF. `POST /v1/convert` accepts the raw PDF bytes as the request body and responds with the DOCX bytes under the WordprocessingML content type.

Each incoming request passes through a fixed pipeline before any conversion work begins:

- The body is read as raw bytes, either framed by `Content-Length` or chunked, up to the configured size ceiling.
- The payload is validated by content rather than by file name: it must begin with a PDF header and must open cleanly in PyMuPDF.
- Encrypted documents are rejected, whether protected by an open password or by owner-password permission flags.
- Documents exceeding the page ceiling are rejected, as are PDFs whose combined non-blank character count falls below the text-layer threshold, which excludes scans and image-only pages.
- Accepted jobs are dispatched to a dedicated child process (`app/convert.py`) that runs pdf2docx against a single file. The child runs under a wall-clock timeout and an address-space limit, so a slow or runaway conversion is terminated without disturbing the parent server.
- On success the DOCX is streamed back to the caller and the temporary working directory is removed.

Concurrency is bounded: once the configured number of conversions is already running, further requests receive a busy response with a retry hint instead of being queued indefinitely.

Failures are returned as structured JSON with a stable code and a human-readable message, covering empty bodies, oversized uploads, non-PDF payloads, encrypted files, page-limit violations, missing text layers, conversion failures, saturation and timeouts.

Operational logging emits one JSON line per request, recording the action, detected file type, input size, page count, output size, peak memory, duration and outcome. File names, document content and client addresses are never written to the log.

## Compatibility

The service targets Python 3.13 and is distributed as a container image built from a slim base, so the host only needs a container runtime; no interpreter, library or font package has to be present on the machine itself.

Input handling is version-tolerant on the client side. Any HTTP client that can send raw bytes with `Content-Length` or chunked transfer encoding is supported, including command-line tools, desktop applications and the upstream web front end. The request body is validated by content rather than by file name or declared MIME type, so a PDF sent with a generic `application/pdf` header, an octet-stream header or no header at all is processed identically.

Output is a standard Office Open XML document (`application/vnd.openxmlformats-officedocument.wordprocessingml.document`) that opens in Microsoft Word and later, Word for Mac, LibreOffice Writer 7.x and later, and other consumers that implement the OOXML wordprocessing format. Documents are generated with pdf2docx 0.5.13 on PyMuPDF 1.28.2, the versions pinned in `requirements.txt`; the `/health` endpoint reports both so a client can confirm the exact converter build in use.

Conversion scope follows the capabilities of the underlying libraries. Text-based PDFs with left-to-right scripts are supported, including paragraphs, ruled tables and embedded images. Encrypted files, documents above the configured page ceiling and files without a text layer are rejected with a typed error rather than converted partially, which keeps downstream consumers from receiving malformed output. Scanned and image-only documents fall outside the supported class because no optical recognition stage is included.

Resource behaviour is bounded and predictable. Each conversion runs in an isolated child process under a wall-clock timeout and an address-space ceiling, so memory use per job stays within the configured envelope and a stalled job is terminated without disturbing the listener. Concurrency is capped by `MAX_JOBS`; excess requests receive a `503` with a `Retry-After` hint instead of queueing indefinitely. The image runs as an unprivileged user, requires no outbound network access, writes only to `/tmp`, and is compatible with a read-only root filesystem and a tmpfs scratch mount.

Deployment targets therefore include workstations running Docker Desktop or Podman, single-board and small form-factor machines, and orchestrated clusters where the service sits behind an HTTP gateway. Because the service speaks plain HTTP and keeps no session state, it can be placed behind a reverse proxy, scaled horizontally, or run locally for offline document processing without changes to its behaviour.

## Configuration reference

The service reads its runtime parameters from environment variables at startup. Every value has a working default, so a bare container start is fully operational; override only what your deployment requires.

| Variable | Default | Description |
|-|-|-|
| `PORT` | `8000` | TCP port the HTTP listener binds to inside the container. |
| `MAX_BYTES` | `20971520` | Upper bound on accepted request body size in bytes (20 MiB). Larger payloads are rejected before parsing. |
| `MAX_PAGES` | `50` | Maximum page count for an incoming document. Documents above this threshold are refused during validation. |
| `MAX_JOBS` | `2` | Number of conversions permitted to run concurrently. Additional requests receive a busy response with a retry hint. |
| `CONVERT_TIMEOUT` | `75` | Wall-clock seconds allowed for a single conversion before the worker process is terminated. |
| `CHILD_MEM_MB` | `1536` | Address-space ceiling per worker process in MiB. Set to `0` to disable the limit. |
| `MIN_TEXT_CHARS` | `20` | Minimum count of non-blank characters a document must contain to be treated as text-bearing. Documents below this threshold are classified as image-only and declined. |

Notes on tuning:

- **Throughput vs. isolation.** `MAX_JOBS` governs how many worker processes may run side by side. Raising it increases parallel capacity at the cost of peak memory; size `CHILD_MEM_MB` and the container memory limit together so that `MAX_JOBS × CHILD_MEM_MB` fits within the available address space.
- **Latency ceiling.** `CONVERT_TIMEOUT` should exceed the slowest legitimate document you expect at your page ceiling. A value that is too tight converts complex documents into timeout responses; a value that is too loose lets a single stalled job occupy a worker slot for longer than necessary.
- **Validation strictness.** `MAX_BYTES`, `MAX_PAGES` and `MIN_TEXT_CHARS` are enforced before any conversion work begins, so tightening them reduces load on the worker pool without affecting the cost of accepted requests.
- **Startup semantics.** All variables are read once when the process starts. Changing a value requires restarting the service; no hot reload is performed.

Values are parsed as integers and validated at boot. An unparseable or out-of-range value causes the process to exit immediately with a diagnostic line on standard error rather than falling back silently, which keeps misconfigured deployments from serving traffic with unintended limits.

## Usage notes

The service accepts requests only over HTTP and performs all validation on the received bytes rather than on file names or extensions, so clients should send the raw PDF payload with an explicit `Content-Type: application/pdf`. Conversion is stateless: each request is handled independently, temporary artifacts live under `/tmp` and are removed once the DOCX response has been produced, and no client data is persisted between calls. Because the converter runs in an isolated child process with a configurable timeout and address-space ceiling, throughput scales with the `MAX_JOBS` setting rather than with request volume; callers that exceed the concurrent conversion budget receive `503` with a `Retry-After` hint and should back off accordingly. Documents that are encrypted, exceed the page ceiling, or lack a detectable text layer are rejected before conversion begins, so pre-validating inputs on the client side avoids unnecessary round trips. Response bodies on failure are structured JSON with a stable `code` and human-readable `message`, which makes programmatic error handling straightforward. For operational visibility, each request emits a single JSON log line capturing action, size, page count, output size, peak memory, duration and result, while file names, contents and client addresses are deliberately excluded; deployments should therefore pair the service with their own access logging if request attribution is required. The service is designed to run unprivileged with a read-only root filesystem and a tmpfs-backed `/tmp`, and it requires no outbound network access, so it can be placed behind an internal gateway without additional egress rules. When embedding the converter in a larger pipeline, treat the DOCX output as best-effort reconstruction of text, tables and images rather than a pixel-perfect replica, and surface conversion warnings to end users accordingly.

## License

Copyright (C)

PDF2Docx Service is distributed under the GNU Affero General Public License, version 3 (AGPL-3.0). The full license text accompanies this repository as `LICENSE`. No warranty, express or implied, is provided; the software is offered on an as-is basis, and the authors accept no liability for damages arising from its use. Recipients may redistribute and modify the source under the terms of the AGPL-3.0, provided derivative works remain under the same license and Corresponding Source is made available to users interacting with the service over a network.

Because the conversion pipeline links against PyMuPDF, which is itself distributed under the AGPL-3.0, the service as a whole inherits that license. The HTTP boundary is deliberate: the API gateway and any surrounding applications are separate programs that communicate with this service only through its documented HTTP interface, which keeps the licensing scope contained to this repository.

Third-party components are bundled under their respective licenses. pdf2docx and python-docx are provided under the MIT license. PyMuPDF and MuPDF are provided under the AGPL-3.0. numpy is provided under the BSD-3-Clause license and additional compatible terms. opencv-python-headless is provided under the Apache-2.0 license. fonttools is provided under the MIT license. lxml is provided under the BSD-3-Clause license. fire is provided under the Apache-2.0 license. termcolor is provided under the MIT license. typing_extensions is provided under the PSF-2.0 license. Each component's terms govern its own use; consult `requirements.txt`, where dependency versions are pinned with hash verification and license identifiers are recorded alongside each entry.