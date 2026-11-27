// Membuat database + 16 koleksi Alfuluz Pro di Appwrite secara otomatis.
// Jalankan SEKALI dari komputer Anda (API key tidak boleh masuk repo).
//   cd scripts && npm install
//   APPWRITE_ENDPOINT=... APPWRITE_PROJECT_ID=... APPWRITE_API_KEY=... APPWRITE_TEAM_ID=... node setup-appwrite.mjs
import { Client, Databases, Permission, Role } from 'node-appwrite';

const { APPWRITE_ENDPOINT: EP, APPWRITE_PROJECT_ID: PID, APPWRITE_API_KEY: KEY, APPWRITE_TEAM_ID: TEAM } = process.env;
const DB = process.env.APPWRITE_DATABASE_ID || 'alfuluz';
if (!EP || !PID || !KEY || !TEAM) { console.error('Isi APPWRITE_ENDPOINT, APPWRITE_PROJECT_ID, APPWRITE_API_KEY, APPWRITE_TEAM_ID.'); process.exit(1); }

const db = new Databases(new Client().setEndpoint(EP).setProject(PID).setKey(KEY));
const sleep = ms => new Promise(r => setTimeout(r, ms));
const exists = async fn => { try { await fn(); return true; } catch (e) { if (e.code === 404) return false; throw e; } };

const SHARED = ['transactions', 'accounts', 'categories', 'goals', 'bills', 'investments', 'debts', 'recurring_incomes',
  'assets', 'watchlist', 'budgets', 'household_settings', 'health_history', 'networth_history', 'props'];

if (!(await exists(() => db.get(DB)))) { await db.create(DB, 'Alfuluz'); console.log('Database dibuat:', DB); }

async function ensure(id, perms, docSecurity) {
  if (!(await exists(() => db.getCollection(DB, id)))) {
    await db.createCollection(DB, id, id, perms, docSecurity);
    await db.createIntegerAttribute(DB, id, 'pos', false, 0, 2000000000);
    await db.createStringAttribute(DB, id, 'data', 100000, false);
    await db.createStringAttribute(DB, id, 'createdBy', 36, false);
    for (let i = 0; i < 60; i++) {   // tunggu atribut siap sebelum membuat indeks
      const a = await db.listAttributes(DB, id);
      if (a.attributes.every(x => x.status === 'available')) break;
      await sleep(1000);
    }
    await db.createIndex(DB, id, 'idx_pos', 'key', ['pos'], ['ASC']);
    console.log('Koleksi dibuat:', id);
  } else console.log('Sudah ada, dilewati:', id);
}

const shared = [Permission.read(Role.team(TEAM)),
  Permission.create(Role.team(TEAM, 'pengelola')), Permission.update(Role.team(TEAM, 'pengelola')), Permission.delete(Role.team(TEAM, 'pengelola'))];
for (const c of SHARED) await ensure(c, shared, false);
// Pengaturan pribadi: tiap dokumen hanya terbaca pemiliknya (izin dokumen diberikan oleh aplikasi saat menulis).
await ensure('user_props', [Permission.create(Role.users())], true);
console.log('\nSelesai. Lanjutkan ke langkah isi config.js.');
