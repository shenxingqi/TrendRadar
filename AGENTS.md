# AGENTS.md

## Cursor Cloud specific instructions

### Project overview

TrendRadar is a Chinese news/trending topic aggregation tool. It scrapes hot topics from 11+ Chinese platforms (Zhihu, Weibo, Douyin, Bilibili, Baidu, etc.), filters by keywords, and pushes notifications. It also includes an MCP (Model Context Protocol) AI analysis server.

Two main components:
- **`main.py`** — Monolithic Python crawler + notifier (~4500 lines). Run with `python3 main.py`.
- **`mcp_server/`** — FastMCP 2.0 server with 13 AI analysis tools. Run with `uv run python -m mcp_server.server --transport http --port 3333`.

### Running services

| Service | Command | Notes |
|---------|---------|-------|
| Crawler | `python3 main.py` | Fetches data from all configured platforms, saves to `output/` |
| MCP Server (HTTP) | `uv run python -m mcp_server.server --transport http --port 3333` | Serves MCP tools at `http://localhost:3333/mcp` |
| MCP Server (stdio) | `uv run python -m mcp_server.server` | Default stdio mode for MCP clients like Cherry Studio |

### Lint

No linter is configured in the project. Use `ruff check .` for basic Python linting (42 pre-existing warnings).

### Tests

No automated test suite exists in this repository.

### Key caveats

- `uv` must be on PATH. After install, ensure `$HOME/.local/bin` is in PATH: `export PATH="$HOME/.local/bin:$PATH"`.
- The crawler (`main.py`) requires network access to the newsnow API (`https://newsnow.busiyi.world/`). It will fail silently for individual platforms if the API is unreachable.
- Notification channels (Feishu, DingTalk, WeChat Work, Telegram, Email, ntfy) are all optional. Without any configured, the crawler runs data-only mode.
- Config files at `config/config.yaml` and `config/frequency_words.txt` must exist. They ship with defaults in the repo.
- The MCP server reads data from `output/` directory. Run the crawler at least once before querying the MCP server for meaningful results.
- The MCP HTTP endpoint requires `Accept: application/json, text/event-stream` header for proper Streamable-HTTP protocol communication.
