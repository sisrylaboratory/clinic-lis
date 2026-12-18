// =====================================================================
//  ตั้งค่าการเชื่อมต่อ Supabase
//  Supabase Dashboard → Project Settings → API (หรือ Data API)
//   - Project URL           → SUPABASE_URL
//   - anon / publishable key → SUPABASE_ANON_KEY
//  (anon key เปิดเผยได้ ข้อมูลถูกป้องกันด้วยการเข้าสู่ระบบ + Row Level Security)
//  ห้ามใส่ service_role key ในไฟล์นี้เด็ดขาด
// =====================================================================
window.CLINIC_CONFIG = {
  SUPABASE_URL: 'https://YOUR-PROJECT-REF.supabase.co',
  SUPABASE_ANON_KEY: 'YOUR-ANON-KEY'
};
