// Shared usage limit and input clean-up for the AI endpoints.
//
// Limits (change them in Vercel > Settings > Environment Variables):
//   DAILY_LIMIT_PER_USER  generations per visitor (IP address) per day, default 15
//   DAILY_LIMIT_TOTAL     generations for the whole site per day, default 200
//
// Counts live in a Redis database when KV_REST_API_URL and KV_REST_API_TOKEN
// (or the UPSTASH_REDIS_REST_* names) are set. Without one, each server
// instance keeps its own count, which resets often: a speed bump, not a hard cap.

const DAY = 24 * 60 * 60;
const memory = new Map();

function setting(name, fallback) {
  const n = Number.parseInt(process.env[name], 10);
  return Number.isFinite(n) && n >= 0 ? n : fallback;
}

function countInMemory(key) {
  const today = key.split(':')[1];
  for (const k of memory.keys()) if (k.split(':')[1] !== today) memory.delete(k);
  const n = (memory.get(key) || 0) + 1;
  memory.set(key, n);
  return n;
}

async function count(key) {
  const url = process.env.KV_REST_API_URL || process.env.UPSTASH_REDIS_REST_URL;
  const token = process.env.KV_REST_API_TOKEN || process.env.UPSTASH_REDIS_REST_TOKEN;
  if (!url || !token) return countInMemory(key);
  try {
    const r = await fetch(`${url.replace(/\/$/, '')}/pipeline`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
      body: JSON.stringify([['INCR', key], ['EXPIRE', key, DAY]])
    });
    const n = r.ok ? Number((await r.json())[0]?.result) : NaN;
    if (Number.isFinite(n)) return n;
    console.error('Usage store error:', r.status);
  } catch (err) {
    console.error('Usage store unreachable:', err);
  }
  return countInMemory(key);
}

function visitor(req) {
  const h = req.headers || {};
  const raw = h['x-real-ip'] || h['x-forwarded-for'] || 'unknown';
  return String(raw).split(',')[0].trim();
}

// Returns true if the request may go on. Otherwise it has already sent a 429.
export async function allowRequest(req, res) {
  const today = new Date().toISOString().slice(0, 10);
  const mine = await count(`use:${today}:ip:${visitor(req)}`);
  if (mine > setting('DAILY_LIMIT_PER_USER', 15)) {
    res.status(429).json({ error: 'You have reached the free limit for today. Please come back tomorrow' });
    return false;
  }
  const total = await count(`use:${today}:all`);
  if (total > setting('DAILY_LIMIT_TOTAL', 200)) {
    res.status(429).json({ error: 'The copilot has reached its limit for today. Please come back tomorrow' });
    return false;
  }
  return true;
}

// Trims every text field, so that nobody can send a huge (expensive) prompt.
export function cleanBody(body) {
  const out = {};
  for (const [k, v] of Object.entries(body || {})) {
    if (typeof v !== 'string' && typeof v !== 'number') continue;
    const max = k === 'prior' || k === 'resources' ? 1000 : k === 'topic' || k === 'learners' ? 300 : 100;
    out[k] = String(v).trim().slice(0, max);
  }
  return out;
}
