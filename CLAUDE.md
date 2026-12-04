# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Commands

### Backend
```bash
cd backend
source venv/bin/activate
python main.py                  # dev (port 5176)
./restart_backend.sh            # kill + restart with logging to backend.log
tail -f backend/backend.log     # watch logs
```

Production (systemd):
```bash
sudo systemctl start|stop|restart stock-backend
sudo journalctl -u stock-backend -f
```

### Frontend
```bash
cd frontend
npm run dev     # dev server (Vite, port 5173)
npm run build   # tsc + vite build
npm run preview # preview built output
```

### Leadtimes update
```bash
cd backend
python update_leadtimes.py   # reads ../nombresjiji.csv + ../clasificacion proveedores.csv → leadtimes.json
```

## Architecture

### Data flow
```
Odoo (JSON-RPC) → OptimizedOdooSync → last_sync_cache.json (18-20MB) → /api/products → React frontend
```

- Frontend **never** queries Odoo directly. All data comes from `/api/products`, which reads the cache file.
- Auto-sync fires 30 min **after** the previous sync finishes (`auto_sync_task()`).
- `_sync_lock` (physical lock, not just a flag) prevents overlapping syncs. **Corrected
  2026-09-03**: `sync_watchdog_task()` does NOT reset or release the lock if a cycle is
  stuck (that behavior was removed — see "P0-1" comments in `main.py`, `SYNC_TIMEOUT_SEC`).
  It only logs `WATCHDOG STALLED` after 600s. The only thing that releases the lock is
  `fetch_active_products_data()` itself, in its own `finally`. See
  `/home/gabrielb/.claude/plans/ok-puedes-revisar-el-shimmering-fountain.md` for the
  2026-08-31 incident (host crashed twice, load avg 78/32) and the stability plan
  (Docker `cpus` limit + `nice`/`ionice`, mid-cycle `_try_release_memory()` calls,
  `MID_CYCLE_ABORT_MODE`) that came out of it — phases 1-3 are deployed, phase 4
  (`ROTATION_LOCATION_FILTER_MODE`, acota el domain de rotación/devoluciones a las
  ubicaciones "Existencias") is deployed in `off` as of 2026-09-03, pending validation.
- Next sync time is exposed via `X-Next-Sync` response header and tiny sidecar `backend/next_sync.json` — never by rewriting the full cache.

### Backend (`backend/main.py`)

FastAPI app on port 5176. Key responsibilities:
- Auth: token-based (`/api/login`, `/api/verify_token`). Users from `VALID_USERS` env var or `users_data.json`.
- Products: `/api/products` — serves from in-memory `_data_cache` (loaded from `last_sync_cache.json`). `?sync=true` triggers a manual sync.
- Sync status: `/api/sync/status`, `/api/sync/reset`.
- AI analysis: `/api/analyze_product`, `/api/analyze_transfers`, `/api/analyze_all_transfers` — calls OpenAI.
- Purchase orders: `/api/purchase-orders`, `/api/purchase-suggestion`.
- Movements: `/api/movements/{product_id}`.

`OdooClient` (class at `main.py:242`) handles JSON-RPC session auth and `call_kw()` calls.

### Sync (`fetch_active_products_data()` in `backend/main.py`)

**Corrected 2026-09-03**: there is no `optimized_sync.py` / `sync_optimizer.py` — those
files don't exist in this repo (verified: no such files, no `USE_OPTIMIZED_SYNC` var
anywhere). Everything lives inline in `main.py`'s single ~6000-line file. Real phases,
in order (see `_set_sync_phase()` calls): `discovery` → `rotation` (rotation/returns/
stock/POS-value, chunked by product_id range to bound RAM) → `xyz` → `pending_po` →
`last_rule_runs` → `product_details` → `abc` → `final_assembly` → `cache_write`.

Three independent `off|shadow|on` feature flags exist for optimizing the heaviest,
historically-full-refetch-every-cycle parts — all currently `off` in production, each
with its own shadow-mode diff logging exposed at `/api/sync/metrics`:
- `ROTATION_SIDECAR_MODE` (ATI-SYNC-OPT-001): serve rotation 30/90/180d from a daily
  sidecar cache (`daily_sales_cache.json`, rebuilt every few hours by
  `daily_sales_builder_task()`) instead of re-fetching the full window from Odoo every
  cycle. **Paused deliberately** — coincided with the 2026-08-31 incident (see plan
  above), not confirmed as sole cause but not re-enabled since.
- `XYZ_CACHE_MODE` (ATI-SYNC-OPT-002): same idea for the 12 monthly XYZ buckets — 11 of
  12 months are closed and never change. Same pause as above.
- `ROTATION_LOCATION_FILTER_MODE` (ATI-SYNC-OPT-003, Fase 4 of the stability plan):
  narrows the rotation/returns Odoo query domain to just the ~47 "Existencias" sale
  locations instead of all internal locations (today's approach fetches everything then
  discards non-Existencias rows in Python — the phase that spiked to +14GB RSS in the
  incident). Deployed in `off` 2026-09-03; not yet validated in `shadow`.

### Frontend (`frontend/src/App.tsx`)

Single large React component file. Key patterns:
- API calls use relative paths (`/api/...`) — proxied by nginx in production, direct to `:5176` in dev (via Vite proxy or same-origin).
- Excel export uses `xlsx-js-style`.
- AI transfer analysis rendered inline per product/warehouse pair.
- Framer Motion for animations; Tailwind CSS v4 for styles.

### Odoo integration notes
- Use `read_group` for aggregation (rotation, stock, POS sales, POs) — avoid fetching raw records.
- Dotted paths (e.g. `order_id.picking_type_id.warehouse_id`) work in **domains** but NOT reliably in `read_group` groupby.
- Per-warehouse POS/PO queries submitted as separate futures — requires enough workers to run concurrently.

### Env vars (`.env` at project root)
| Var | Purpose |
|-----|---------|
| `ODOO_URL` | Odoo instance URL |
| `ODOO_DB` | Database name |
| `ODOO_USER` / `ODOO_PASS` | Odoo credentials |
| `OPENAI_API_KEY` | For AI analysis endpoints |
| `SECRET_TOKEN` | JWT-style auth token |
| `VALID_USERS` | `user:pass,user2:pass2` format |
| `USE_OPTIMIZED_SYNC` | `true` (default) or `false` for legacy path |

### Static data files
- `backend/leadtimes.json` — supplier lead times, built from root CSV files via `update_leadtimes.py`.
- `backend/last_sync_cache.json` — live Odoo snapshot, regenerated by sync. Never commit this.
- `backend/purchase_orders_cache.json` — PO cache sidecar.

### Deployment
Nginx proxies `/api` → `localhost:5176` (backend) and `/stock` → `localhost:5173` (frontend). See `nginx-stock.conf`.
