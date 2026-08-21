# Planner API — Credentials & Endpoints

Reference for env credentials, each HTTP endpoint, and the code that runs it.

`/api/planner/*` and `/api/admin/*` need a `session` cookie (`requireAuth`). Graph uses **app** credentials, not the user token.

---

## 1. Credentials (`backend/.env`)

Same keys as the real `.env`. Values below are **dummies** — never commit real secrets.

```env
PORT=5000

# Microsoft Graph Planner (app-only / client credentials)
CLIENT_ID=xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx
CLIENT_SECRET=your-graph-client-secret
TENANT_ID=xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx

# Microsoft user login
AZURE_CLIENT_ID=xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx
AZURE_TENANT_ID=xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx
AZURE_CLIENT_SECRET=your-login-client-secret
AZURE_REDIRECT_URI=http://localhost:5000/api/auth/redirect
# AZURE_REDIRECT_URI=https://your-api-host/api/auth/redirect
JWT_SECRET=replace-with-a-long-random-string

# Only this origin is allowed to call the backend
FRONTEND_ORIGIN=http://localhost:5173

# MySQL
DB_HOST=localhost
DB_PORT=3306
DB_NAME=npd_planner_db
DB_USER=root
DB_PASSWORD=your-mysql-password
```

`frontend/.env`:

```env
VITE_API_BASE_URL=http://localhost:5000
```

| Keys | Used for | Azure permission |
|---|---|---|
| `CLIENT_ID`, `CLIENT_SECRET`, `TENANT_ID` | Graph Planner fetch (`graphConfig.js`) | Application `Tasks.Read.All` + admin consent |
| `AZURE_CLIENT_ID`, `AZURE_CLIENT_SECRET`, `AZURE_TENANT_ID`, `AZURE_REDIRECT_URI`, `JWT_SECRET` | User login (`authConfig.js`) | `openid profile email User.Read` |
| `FRONTEND_ORIGIN` | CORS + post-login redirect | must match Vite URL |
| `DB_*` | `planner_plan_ids` | — |

Redirect URI in Azure portal must equal `AZURE_REDIRECT_URI`.

---

## 2. Endpoint list

| Method | Path | Cookie | Credentials | File |
|---|---|---|---|---|
| `GET` | `/api/planner/dashboard` | yes | Graph + DB | `plannerRoutes.js` |
| `GET` | `/api/planner/dashboard?refresh=true` | yes | same, skip cache | same |
| `GET` | `/api/admin/planner-ids` | yes | DB | `adminRoutes.js` |
| `POST` | `/api/admin/planner-ids` | yes | DB | same |
| `PUT` | `/api/admin/planner-ids/:plan_id` | yes | DB | same |
| `GET` | `/api/auth/login` | no | `AZURE_*` | `authRoutes.js` |
| `GET` | `/api/auth/redirect` | no | `AZURE_*` | same |
| `GET` | `/api/auth/me` | yes | `JWT_SECRET` | same |
| `POST` | `/api/auth/logout` | no | — | same |
| `GET` | `/api/health` | no | — | `healthRoutes.js` |

Mount (`backend/src/routes/index.js`):

```javascript
router.use('/health', healthRoutes);
router.use('/auth', authRoutes);
router.use('/planner', requireAuth, plannerRoutes);
router.use('/admin', requireAuth, adminRoutes);
```

Shared fetch (`frontend/src/api/client.js`) — cookies + `401` → `/login`:

```javascript
const API_BASE = import.meta.env.VITE_API_BASE_URL || '';

async function apiFetch(path, options = {}) {
  const { authRedirect = true, headers, ...rest } = options;
  const res = await fetch(`${API_BASE}${path}`, {
    credentials: 'include',
    ...rest,
    headers: { ...headers },
  });
  if (authRedirect && res.status === 401) {
    window.location.href = `/login?returnTo=${encodeURIComponent(window.location.pathname + window.location.search)}`;
    throw new Error('Not logged in');
  }
  return res;
}
```

`requireAuth` (`backend/src/middleware/requireAuth.js`):

```javascript
function requireAuth(req, res, next) {
  const token = req.cookies?.session;
  if (!token) {
    return res.status(401).json({ ok: false, message: 'Not logged in' });
  }
  try {
    req.user = verifySession(token);
    return next();
  } catch {
    return res.status(401).json({ ok: false, message: 'Invalid session' });
  }
}
```

---

## 3. `GET /api/planner/dashboard`

Fetches Planner from Graph, returns products / buckets / teams / rows.

**Query:** `refresh=true` clears memory cache and bypasses HTTP cache.

**Route** — `backend/src/routes/plannerRoutes.js`

```javascript
router.get('/dashboard', cacheMiddleware, plannerController.getDashboard);
```

**Frontend** — `frontend/src/api/plannerApi.js`

```javascript
async function getDashboard({ refresh = false } = {}) {
  const path = refresh
    ? '/api/planner/dashboard?refresh=true'
    : '/api/planner/dashboard';
  return plannerGet(path);
}
```

**Controller** — `backend/src/controllers/plannerController.js`

```javascript
async function getDashboard(req, res) {
  try {
    const forceRefresh = req.query.refresh === 'true';
    const payload = await plannerService.getDashboardData({ forceRefresh });
    if (payload.hasErrors) res.setHeader('X-Cache-Skip', 'true');
    const { hasErrors, ...body } = payload;
    res.json(body);
  } catch (err) {
    console.error(err);
    res.status(500).json({ error: err.message });
  }
}
```

**Service** — `backend/src/services/plannerService.js`

```javascript
async function getDashboardData({ forceRefresh = false } = {}) {
  const { rows, hasErrors } = await getPlannerTasks({ forceRefresh });
  return {
    products: uniqueSorted(rows.map((r) => r.productName)),
    buckets: uniqueSorted(rows.map((r) => r.bucket)),
    teams: uniqueSorted(rows.map((r) => r.team)),
    data: toPresentationRows(rows),
    hasErrors,
  };
}
```

**200**

```json
{
  "products": ["Serum Launch"],
  "buckets": ["Design"],
  "teams": ["NPD Phase"],
  "data": [
    {
      "Product Name": "Serum Launch",
      "Bucket": "Design",
      "Status": "🔄 In Progress",
      "Team": "NPD Phase",
      "Created Date": "15-Jan-2025",
      "Due Date": "28-Feb-2025",
      "Open Task Link": "[Design](https://tasks.office.com/...)"
    }
  ]
}
```

| Status | When |
|---|---|
| `401` | no / invalid `session` cookie |
| `500` | missing Graph env, token, or Graph hard fail |

---

## 4. Graph fetch (used by dashboard)

**Env:** `CLIENT_ID`, `CLIENT_SECRET`, `TENANT_ID`

**Token** — `plannerService.acquireToken`

```javascript
async function acquireToken() {
  assertGraphEnv();
  const cca = new msal.ConfidentialClientApplication(getMsalConfig());
  const tokenResponse = await cca.acquireTokenByClientCredential({
    scopes: ['https://graph.microsoft.com/.default'],
  });
  return tokenResponse && tokenResponse.accessToken;
}
```

**Plan IDs from MySQL** (`is_active = 1` only):

```sql
SELECT plan_id FROM planner_plan_ids WHERE is_active = 1 ORDER BY id
```

**Per plan — 3 Graph GETs** (`fetchPlanRows`):

```
GET https://graph.microsoft.com/v1.0/planner/plans/{planId}
GET https://graph.microsoft.com/v1.0/planner/plans/{planId}/buckets
GET https://graph.microsoft.com/v1.0/planner/plans/{planId}/tasks
Header: Authorization: Bearer {access_token}
```

```javascript
async function fetchPlanRows(planId, token) {
  const { tenantId } = getGraphAuth();
  const planData = await fetchJsonWithRetry(plannerUrl(planId), token);
  const planName = planData.title || `Plan ${planId}`;
  const groupId = planData.owner;
  if (!groupId) return [];

  const bucketsData = await fetchJsonWithRetry(plannerUrl(planId, 'buckets'), token);
  const bucketMap = {};
  (bucketsData.value || []).forEach((b) => { bucketMap[b.id] = b.name; });

  const tasksData = await fetchJsonWithRetry(plannerUrl(planId, 'tasks'), token);

  const rows = [];
  for (const task of tasksData.value || []) {
    const status = taskStatusLabel(task);
    if (status.includes('Completed')) continue; // percentComplete === 100
    rows.push({
      productName: task.title || '',
      bucket: bucketMap[task.bucketId] || 'Unknown',
      status,
      team: planName,
      createdDate: task.createdDateTime || null,
      dueDate: task.dueDateTime || null,
      taskLink: taskLink({ tenantId, groupId, planId, taskId: task.id || '' }),
    });
  }
  return rows;
}
```

`plannerUrl` / `taskLink` — `backend/src/config/graphConfig.js`:

```javascript
const GRAPH_BASE_URL = 'https://graph.microsoft.com/v1.0';

function plannerUrl(planId, suffix = '') {
  const base = `${GRAPH_BASE_URL}/planner/plans/${planId}`;
  return suffix ? `${base}/${suffix}` : base;
}

function taskLink({ tenantId, groupId, planId, taskId }) {
  return `https://tasks.office.com/${tenantId}/en-US/Home/Planner/#/plantaskboard?groupId=${groupId}&planId=${planId}&taskId=${taskId}`;
}
```

| Graph | Dashboard |
|---|---|
| `task.title` | Product Name |
| bucket name | Bucket |
| `percentComplete` 0 / 1–99 / 100 | 🟡 Not Started / 🔄 In Progress / skipped |
| `plan.title` | Team |
| dates | `dd-Mon-yyyy` (empty due → `No Due Date`) |

Concurrency **4**. HTTP **429** retried 3 times. One plan failing does not fail the rest (`X-Cache-Skip` if any failed). Cache TTL **30 min**.

---

## 5. Admin — `/api/admin/planner-ids`

**Env:** `DB_HOST`, `DB_PORT`, `DB_NAME`, `DB_USER`, `DB_PASSWORD`  
Does **not** call Graph.

**Route** — `backend/src/routes/adminRoutes.js`

```javascript
router.get('/planner-ids',          plannerIdsController.getPlannerIdsAdmin);
router.post('/planner-ids',         plannerIdsController.addPlannerIdAdmin);
router.put('/planner-ids/:plan_id', plannerIdsController.updatePlannerIdAdmin);
```

**Frontend** — `frontend/src/api/plannerApi.js`

```javascript
async function getPlannerIdsAdmin() {
  const res = await apiFetch('/api/admin/planner-ids');
  if (!res.ok) throw new Error('Failed to fetch admin planner ids');
  return res.json();
}

async function addPlannerIdAdmin(payload = {}) {
  const res = await apiFetch('/api/admin/planner-ids', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload),
  });
  if (!res.ok) throw new Error((await res.text().catch(() => null)) || 'Failed to add planner id');
  return res.json();
}

async function editPlannerIdAdmin(originalPlanId, payload = {}) {
  const res = await apiFetch(`/api/admin/planner-ids/${encodeURIComponent(originalPlanId)}`, {
    method: 'PUT',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload),
  });
  if (!res.ok) {
    const data = await res.json().catch(() => null);
    throw new Error((data && data.error) || 'Failed to update planner id');
  }
  return res.json();
}
```

**Controller** — `backend/src/controllers/plannerIdsController.js`

```javascript
async function getPlannerIdsAdmin(req, res) {
  const rows = await plannerIdsService.getPlannerIdsDetailed();
  return res.json({ plannerIds: rows });
}

async function addPlannerIdAdmin(req, res) {
  const { plan_id, plan_name, is_active } = req.body || {};
  if (!plan_id || !String(plan_id).trim()) {
    return res.status(400).json({ error: 'plan_id is required' });
  }
  try {
    const inserted = await plannerIdsService.addPlannerId({ plan_id, plan_name, is_active });
    return res.status(201).json({ message: 'Planner ID added successfully', planner: inserted });
  } catch (err) {
    const isDuplicate = err.message && err.message.includes('already exists');
    return res.status(isDuplicate ? 409 : 500).json({ error: err.message });
  }
}

async function updatePlannerIdAdmin(req, res) {
  const { plan_id: originalPlanId } = req.params;
  const { plan_id, plan_name, is_active } = req.body || {};
  try {
    const updated = await plannerIdsService.updatePlannerId(originalPlanId, { plan_id, plan_name, is_active });
    return res.json({ message: 'Planner ID updated successfully', planner: updated });
  } catch (err) {
    const notFound  = err.message && err.message.includes('not found');
    const duplicate = err.message && err.message.includes('already exists');
    const status = notFound ? 404 : duplicate ? 409 : 500;
    return res.status(status).json({ error: err.message });
  }
}
```

**GET 200**

```json
{
  "plannerIds": [
    {
      "plan_id": "xxxxxxxxxxxxxxxxxxxxxxx",
      "plan_name": "NPD Phase",
      "is_active": true,
      "created_at": "2026-01-10T08:00:00.000Z"
    }
  ]
}
```

**POST body**

```json
{ "plan_id": "xxxxxxxxxxxxxxxxxxxxxxx", "plan_name": "NPD Phase", "is_active": 1 }
```

**PUT** URL = current `plan_id`. Body can change `plan_id`, `plan_name`, `is_active`.

| Status | Meaning |
|---|---|
| `400` | missing id |
| `409` | duplicate `plan_id` |
| `404` | update target not found |

Table (`SQL/npd_planner_db.sql`):

```sql
CREATE TABLE planner_plan_ids (
    id         INT AUTO_INCREMENT PRIMARY KEY,
    plan_id    VARCHAR(100) NOT NULL UNIQUE,
    plan_name  VARCHAR(255) NULL,
    is_active  BOOLEAN DEFAULT TRUE,
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP
);
```

Plan ID: Planner URL `planId=...` or Graph Explorer.

---

## 6. Auth endpoints

**Env:** `AZURE_CLIENT_ID`, `AZURE_CLIENT_SECRET`, `AZURE_TENANT_ID`, `AZURE_REDIRECT_URI`, `JWT_SECRET`, `FRONTEND_ORIGIN`

**Route** — `backend/src/routes/authRoutes.js`

```javascript
router.get('/login', authController.startLogin);
router.get('/redirect', authController.handleRedirect);
router.get('/me', requireAuth, authController.getMe);
router.post('/logout', authController.logout);
```

**Frontend** — `frontend/src/api/authApi.js`

```javascript
async function getMe() {
  const res = await apiFetch('/api/auth/me', { authRedirect: false });
  if (!res.ok) throw new Error('Not logged in');
  return res.json();
}

function getLoginUrl(returnTo = '/') {
  return `${API_BASE}/api/auth/login?${new URLSearchParams({ returnTo })}`;
}

async function logout() {
  const res = await apiFetch('/api/auth/logout', { method: 'POST', authRedirect: false });
  if (!res.ok) throw new Error('Failed to logout');
  return res.json();
}
```

### `GET /api/auth/login?returnTo=/`

Redirects to Microsoft. Scopes: `openid profile email User.Read`.

```javascript
async function startLogin(req, res) {
  const url = await authService.getLoginUrl(req.query.returnTo);
  return res.redirect(url);
}
```

```javascript
async function getLoginUrl(returnTo) {
  const state = createOAuthState(returnTo);
  return getCca().getAuthCodeUrl({
    scopes: AZURE_SCOPES,
    redirectUri: REDIRECT_URI,
    prompt: 'select_account',
    state,
  });
}
```

### `GET /api/auth/redirect?code=&state=`

Azure callback. Exchanges `code`, sets httpOnly cookie `session` (JWT, 7 days), redirects to `FRONTEND_ORIGIN` + `returnTo`.

```javascript
async function handleRedirect(req, res) {
  const { code, state, error, error_description: errorDescription } = req.query;
  if (error) return redirectToLogin(res, errorDescription || error);
  if (!code) return redirectToLogin(res, 'missing_auth_code');
  const returnTo = authService.resolveReturnTo(state);
  if (!returnTo) return redirectToLogin(res, 'invalid_oauth_state');

  const user = await authService.exchangeCodeForUser(code);
  const token = authService.signSession(user);
  res.cookie('session', token, getSessionCookieOptions(authService.SESSION_MAX_AGE_MS));
  return res.redirect(`${FRONTEND_URL}${returnTo}`);
}
```

### `GET /api/auth/me`

```json
{ "ok": true, "user": { "email": "you@company.com", "name": "Name" } }
```

### `POST /api/auth/logout`

Clears `session` cookie. `{ "ok": true }`.

---

## 7. Other planner endpoints (mounted, UI unused)

Route file still registers:

```javascript
router.get('/product-list', cacheMiddleware, plannerController.getProductList);
router.get('/buckets', cacheMiddleware, plannerController.getBucketsList);
router.get('/teams', cacheMiddleware, plannerController.getTeamsList);
router.get('/total-products', cacheMiddleware, plannerController.getTotalProducts);
router.get('/visual-summary', cacheMiddleware, plannerController.getVisualSummary);
```

| Method | Path | Response |
|---|---|---|
| `GET` | `/api/planner/product-list` | `{ products: string[] }` |
| `GET` | `/api/planner/buckets` | `{ buckets: string[] }` |
| `GET` | `/api/planner/teams` | `{ teams: string[] }` |
| `GET` | `/api/planner/total-products?product=&buckets=&teams=` | `{ totalProducts, data }` |
| `GET` | `/api/planner/visual-summary?product=&buckets=&teams=&groupBy=team\|bucket\|status` | chart aggregates |

`buckets` / `teams` query = comma-separated names. Same Graph cache as dashboard.

```javascript
async function getProductList(req, res) {
  const opts = await plannerService.getPlannerOptions();
  if (opts.hasErrors) res.setHeader('X-Cache-Skip', 'true');
  res.json({ products: opts.products });
}

async function getTotalProducts(req, res) {
  const { product, buckets, teams } = req.query;
  const { totalProducts, data, hasErrors } = await plannerService.getTotalProductsData({
    product,
    buckets: parseListParam(buckets),
    teams: parseListParam(teams),
  });
  if (hasErrors) res.setHeader('X-Cache-Skip', 'true');
  res.json({ totalProducts, data });
}
```

---

## 8. Health

`GET /api/health` → `{ "status": "ok" }` — no auth, no Graph.

---

## 9. Notes

- Do not mix `CLIENT_*` (Graph) with `AZURE_*` (login).
- Dashboard filters run in the browser on `data`; they do not call Graph again.
- After Admin add/edit, use `?refresh=true` to poll new plan IDs.
- Empty dashboard: no active rows in `planner_plan_ids`, or Graph `403` on `Tasks.Read.All`.
- `.env` stays local — not in git.
