// Isi dua nilai ini setelah proyek Supabase dibuat (lihat SETUP_SUPABASE.md).
// Keduanya AMAN dipublikasikan (kunci "publishable"/"anon" memang dirancang untuk dipakai di browser;
// akses data dijaga oleh Row Level Security). JANGAN pernah menaruh kunci "service_role"/"secret" di berkas ini.
window.ALF_CONFIG = {
  supabaseUrl:     'https://nyqtxvkkvyqeinqgqsyl.supabase.co',   // Project Settings > API > Project URL
  supabaseAnonKey: '<sb_publishable_kSI8pAn_YOowEeIychH0lg_tV2yG5d3>',         // Project Settings > API Keys > publishable (atau anon) key
  marketProxy: 'https://harga-alfuluz.jonijones516.workers.dev/?url='
};
