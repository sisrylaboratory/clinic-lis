-- =====================================================================
--  ระบบคลินิก (ย้ายจาก Google Apps Script) — โครงสร้างฐานข้อมูล Supabase
--  วิธีใช้: Supabase Dashboard → SQL Editor → New query → วางไฟล์นี้ทั้งหมด → Run
--  (รันซ้ำได้ ไม่ลบข้อมูลเดิม)
-- =====================================================================

create extension if not exists pgcrypto with schema extensions;

-- ---------------------------------------------------------------------
-- 1) ตารางเก็บข้อมูลทุก "ชีต" ของระบบเดิม
--    1 แถว = 1 แถวในชีต, data = ค่าแต่ละคอลัมน์ตามลำดับหัวตารางเดิม (JSON array)
--    วันที่เก็บเป็น {"$d": "ISO-8601"}
-- ---------------------------------------------------------------------
create table if not exists public.sheet_rows (
  id          bigserial primary key,
  sheet       text        not null,
  data        jsonb       not null default '[]'::jsonb,
  created_at  timestamptz not null default now(),
  updated_at  timestamptz not null default now(),
  constraint sheet_rows_data_is_array check (jsonb_typeof(data) = 'array')
);
create index if not exists sheet_rows_sheet_id_idx on public.sheet_rows (sheet, id);
create index if not exists sheet_rows_key_idx on public.sheet_rows (sheet, (data->>0));
create index if not exists sheet_rows_case_idx on public.sheet_rows (sheet, (data->>1));

-- ---------------------------------------------------------------------
-- 2) ตัวช่วยตรวจสิทธิ์ (อ่านจากชีต Users: [0]=User_ID(auth uid) [1]=Username [4]=Role [7]=Status)
-- ---------------------------------------------------------------------
create or replace function public.current_staff_role()
returns text language sql stable security definer set search_path = public as $$
  select data->>4 from public.sheet_rows
  where sheet = 'Users' and data->>0 = auth.uid()::text and data->>7 = 'Active'
  limit 1;
$$;

create or replace function public.is_staff()
returns boolean language sql stable as $$
  select public.current_staff_role() is not null;
$$;

create or replace function public.is_admin()
returns boolean language sql stable as $$
  select coalesce(public.current_staff_role() in ('Admin', 'System Administrator'), false);
$$;

create or replace function public.can_write()
returns boolean language sql stable as $$
  select coalesce(public.current_staff_role() <> 'Viewer', false);
$$;

-- ---------------------------------------------------------------------
-- 3) Row Level Security
--    - ต้องเข้าสู่ระบบ และสถานะผู้ใช้ = Active จึงเห็นข้อมูล
--    - Viewer อ่านได้อย่างเดียว
--    - ชีต Users แก้ได้ผ่านฟังก์ชันด้านล่างเท่านั้น
--    - AuditLogs / Deleted เพิ่มได้อย่างเดียว ห้ามแก้/ลบ
-- ---------------------------------------------------------------------
alter table public.sheet_rows enable row level security;

drop policy if exists staff_select on public.sheet_rows;
create policy staff_select on public.sheet_rows for select to authenticated
  using ((select public.is_staff()));

drop policy if exists staff_insert on public.sheet_rows;
create policy staff_insert on public.sheet_rows for insert to authenticated
  with check ((select public.can_write()) and sheet <> 'Users');

drop policy if exists staff_update on public.sheet_rows;
create policy staff_update on public.sheet_rows for update to authenticated
  using ((select public.can_write()) and sheet not in ('Users', 'AuditLogs', 'Deleted'))
  with check ((select public.can_write()) and sheet not in ('Users', 'AuditLogs', 'Deleted'));

drop policy if exists staff_delete on public.sheet_rows;
create policy staff_delete on public.sheet_rows for delete to authenticated
  using ((select public.can_write()) and sheet not in ('Users', 'AuditLogs', 'Deleted'));

revoke all on public.sheet_rows from anon;
grant select, insert, update, delete on public.sheet_rows to authenticated;
grant usage, select on sequence public.sheet_rows_id_seq to authenticated;

-- ---------------------------------------------------------------------
-- 4) apply_ops: บันทึกการเปลี่ยนแปลงทั้งหมดของ 1 คำสั่งในทรานแซกชันเดียว
--    ops = [{t:'i', s:sheet, k:tmpKey, d:[...]}, {t:'u', id|k, c:colIndex(0-based), v:value}, {t:'d', id}]
-- ---------------------------------------------------------------------
create or replace function public.apply_ops(ops jsonb)
returns jsonb language plpgsql security invoker set search_path = public as $$
declare
  op jsonb;
  tmpmap jsonb := '{}'::jsonb;
  rid bigint;
  d jsonb;
  idx int;
  n int;
begin
  if not public.can_write() then
    raise exception 'ไม่มีสิทธิ์บันทึกข้อมูล (สิทธิ์อ่านอย่างเดียว หรือบัญชีถูกระงับ)';
  end if;

  for op in select value from jsonb_array_elements(ops) loop
    if op->>'t' = 'i' then
      insert into public.sheet_rows (sheet, data) values (op->>'s', op->'d') returning id into rid;
      tmpmap := tmpmap || jsonb_build_object(op->>'k', rid);

    elsif op->>'t' = 'u' then
      rid := coalesce((op->>'id')::bigint, (tmpmap->>(op->>'k'))::bigint);
      idx := (op->>'c')::int;
      select data into d from public.sheet_rows where id = rid for update;
      if d is null then continue; end if;
      n := jsonb_array_length(d);
      while n <= idx loop
        d := d || '[""]'::jsonb;
        n := n + 1;
      end loop;
      d := jsonb_set(d, array[idx::text], coalesce(op->'v', '""'::jsonb));
      update public.sheet_rows set data = d, updated_at = now() where id = rid;

    elsif op->>'t' = 'd' then
      rid := coalesce((op->>'id')::bigint, (tmpmap->>(op->>'k'))::bigint);
      delete from public.sheet_rows where id = rid;
    end if;
  end loop;
  return tmpmap;
end $$;
grant execute on function public.apply_ops(jsonb) to authenticated;

-- ---------------------------------------------------------------------
-- 5) ระบบผู้ใช้งาน (Supabase Auth + แถวในชีต Users)
--    เข้าสู่ระบบด้วย username → อีเมลภายใน <username>@clinic.local
-- ---------------------------------------------------------------------
create or replace function public.login_email(p_username text)
returns text language sql immutable as $$
  select lower(trim(p_username)) || '@clinic.local';
$$;

-- สร้างบัญชีใน auth.users (ใช้ภายในเท่านั้น)
create or replace function public._create_auth_user(p_username text, p_password text)
returns uuid language plpgsql security definer set search_path = public, auth, extensions as $$
declare
  uid uuid := gen_random_uuid();
  em text := public.login_email(p_username);
begin
  if exists (select 1 from auth.users where email = em) then
    raise exception 'ชื่อผู้ใช้ % มีอยู่แล้ว', p_username;
  end if;
  insert into auth.users (
    instance_id, id, aud, role, email, encrypted_password, email_confirmed_at,
    raw_app_meta_data, raw_user_meta_data, created_at, updated_at,
    confirmation_token, recovery_token, email_change_token_new, email_change
  ) values (
    '00000000-0000-0000-0000-000000000000', uid, 'authenticated', 'authenticated', em,
    crypt(p_password, gen_salt('bf')), now(),
    '{"provider":"email","providers":["email"]}'::jsonb, jsonb_build_object('username', p_username),
    now(), now(), '', '', '', ''
  );
  insert into auth.identities (id, user_id, provider_id, identity_data, provider, last_sign_in_at, created_at, updated_at)
  values (gen_random_uuid(), uid, uid::text, jsonb_build_object('sub', uid::text, 'email', em), 'email', now(), now(), now());
  return uid;
end $$;
revoke all on function public._create_auth_user(text, text) from public, anon, authenticated;

-- สร้างผู้ดูแลระบบคนแรก (รันครั้งเดียวจาก SQL Editor)
create or replace function public.create_first_admin(p_username text, p_password text, p_fullname text default 'System Administrator')
returns text language plpgsql security definer set search_path = public as $$
declare uid uuid;
begin
  if exists (select 1 from public.sheet_rows where sheet = 'Users') then
    raise exception 'มีผู้ใช้งานในระบบแล้ว ใช้หน้า "ตั้งค่าระบบ" เพื่อเพิ่มผู้ใช้แทน';
  end if;
  if length(coalesce(p_password, '')) < 8 then
    raise exception 'รหัสผ่านต้องยาวอย่างน้อย 8 ตัวอักษร';
  end if;
  uid := public._create_auth_user(p_username, p_password);
  insert into public.sheet_rows (sheet, data) values ('Users', jsonb_build_array(
    uid::text, p_username, '', p_fullname, 'Admin', '-', '-', 'Active', 'FALSE',
    jsonb_build_object('$d', to_char(now() at time zone 'utc', 'YYYY-MM-DD"T"HH24:MI:SS"Z"')), '', ''));
  return 'สร้างผู้ดูแลระบบ ' || p_username || ' สำเร็จ';
end $$;
revoke all on function public.create_first_admin(text, text, text) from public, anon, authenticated;

-- ข้อมูลผู้ใช้ปัจจุบัน + บันทึกเวลาเข้าสู่ระบบ
create or replace function public.my_profile()
returns jsonb language plpgsql security definer set search_path = public as $$
declare r public.sheet_rows;
begin
  select * into r from public.sheet_rows where sheet = 'Users' and data->>0 = auth.uid()::text limit 1;
  if r.id is null then return null; end if;
  update public.sheet_rows
     set data = jsonb_set(data, '{10}', jsonb_build_object('$d', to_char(now() at time zone 'utc', 'YYYY-MM-DD"T"HH24:MI:SS"Z"'))),
         updated_at = now()
   where id = r.id;
  return r.data;
end $$;
grant execute on function public.my_profile() to authenticated;

-- ผู้ใช้แก้ไขโปรไฟล์ตนเอง (ชื่อ อีเมล เบอร์โทร)
create or replace function public.update_my_profile(p_fullname text, p_email text, p_phone text)
returns void language plpgsql security definer set search_path = public as $$
begin
  update public.sheet_rows
     set data = jsonb_set(jsonb_set(jsonb_set(data, '{3}', to_jsonb(coalesce(p_fullname, ''))),
                 '{5}', to_jsonb(coalesce(p_email, '-'))), '{6}', to_jsonb(coalesce(p_phone, '-'))),
         updated_at = now()
   where sheet = 'Users' and data->>0 = auth.uid()::text;
end $$;
grant execute on function public.update_my_profile(text, text, text) to authenticated;

-- ปลดธงบังคับเปลี่ยนรหัสผ่าน (หลังผู้ใช้เปลี่ยนรหัสผ่านเองผ่าน Supabase Auth)
create or replace function public.clear_force_change()
returns void language plpgsql security definer set search_path = public as $$
begin
  update public.sheet_rows set data = jsonb_set(data, '{8}', '"FALSE"'), updated_at = now()
   where sheet = 'Users' and data->>0 = auth.uid()::text;
end $$;
grant execute on function public.clear_force_change() to authenticated;

-- ผู้ดูแล: เพิ่ม/แก้ไขผู้ใช้
create or replace function public.admin_save_user(p_user_id text, p_username text, p_fullname text, p_role text, p_email text, p_phone text, p_default_password text default '123456')
returns text language plpgsql security definer set search_path = public, auth, extensions as $$
declare uid uuid; r public.sheet_rows;
begin
  if not public.is_admin() then raise exception 'เฉพาะผู้ดูแลระบบเท่านั้น'; end if;
  if p_role not in ('Admin', 'System Administrator', 'MRO', 'Counselor', 'Lab', 'Viewer') then
    raise exception 'สิทธิ์การใช้งานไม่ถูกต้อง: %', p_role;
  end if;

  if coalesce(p_user_id, '') = '' then
    uid := public._create_auth_user(p_username, p_default_password);
    insert into public.sheet_rows (sheet, data) values ('Users', jsonb_build_array(
      uid::text, p_username, '', p_fullname, p_role, coalesce(nullif(p_email, ''), '-'), coalesce(nullif(p_phone, ''), '-'),
      'Active', 'TRUE', jsonb_build_object('$d', to_char(now() at time zone 'utc', 'YYYY-MM-DD"T"HH24:MI:SS"Z"')), '', ''));
    return uid::text;
  end if;

  select * into r from public.sheet_rows where sheet = 'Users' and data->>0 = p_user_id limit 1;
  if r.id is null then raise exception 'ไม่พบผู้ใช้งาน'; end if;
  if lower(r.data->>1) <> lower(p_username) then
    if exists (select 1 from auth.users where email = public.login_email(p_username)) then
      raise exception 'ชื่อผู้ใช้ % มีอยู่แล้ว', p_username;
    end if;
    update auth.users set email = public.login_email(p_username), updated_at = now() where id = p_user_id::uuid;
    update auth.identities set identity_data = jsonb_set(identity_data, '{email}', to_jsonb(public.login_email(p_username)))
     where user_id = p_user_id::uuid and provider = 'email';
  end if;
  update public.sheet_rows
     set data = jsonb_set(jsonb_set(jsonb_set(jsonb_set(jsonb_set(data,
                 '{1}', to_jsonb(p_username)), '{3}', to_jsonb(p_fullname)), '{4}', to_jsonb(p_role)),
                 '{5}', to_jsonb(coalesce(nullif(p_email, ''), '-'))), '{6}', to_jsonb(coalesce(nullif(p_phone, ''), '-'))),
         updated_at = now()
   where id = r.id;
  return p_user_id;
end $$;
grant execute on function public.admin_save_user(text, text, text, text, text, text, text) to authenticated;

-- ผู้ดูแล: เปิด/ระงับผู้ใช้
create or replace function public.admin_set_user_status(p_user_id text, p_status text)
returns void language plpgsql security definer set search_path = public as $$
begin
  if not public.is_admin() then raise exception 'เฉพาะผู้ดูแลระบบเท่านั้น'; end if;
  if p_user_id = auth.uid()::text then raise exception 'ไม่สามารถระงับบัญชีของตนเองได้'; end if;
  update public.sheet_rows set data = jsonb_set(data, '{7}', to_jsonb(p_status)), updated_at = now()
   where sheet = 'Users' and data->>0 = p_user_id;
end $$;
grant execute on function public.admin_set_user_status(text, text) to authenticated;

-- ผู้ดูแล: รีเซ็ตรหัสผ่านเป็นค่าเริ่มต้น และบังคับเปลี่ยนเมื่อเข้าสู่ระบบ
create or replace function public.admin_reset_password(p_user_id text, p_password text default '123456')
returns void language plpgsql security definer set search_path = public, auth, extensions as $$
begin
  if not public.is_admin() then raise exception 'เฉพาะผู้ดูแลระบบเท่านั้น'; end if;
  update auth.users set encrypted_password = crypt(p_password, gen_salt('bf')), updated_at = now()
   where id = p_user_id::uuid;
  update public.sheet_rows set data = jsonb_set(data, '{8}', '"TRUE"'), updated_at = now()
   where sheet = 'Users' and data->>0 = p_user_id;
end $$;
grant execute on function public.admin_reset_password(text, text) to authenticated;

-- ผู้ที่ยังไม่เข้าสู่ระบบ (anon) เรียกฟังก์ชันใดๆ ไม่ได้
revoke execute on function public.apply_ops(jsonb), public.my_profile(), public.update_my_profile(text, text, text),
  public.clear_force_change(), public.admin_save_user(text, text, text, text, text, text, text),
  public.admin_set_user_status(text, text), public.admin_reset_password(text, text),
  public.current_staff_role(), public.is_staff(), public.is_admin(), public.can_write(), public.login_email(text)
  from public, anon;
grant execute on function public.current_staff_role(), public.is_staff(), public.is_admin(), public.can_write(), public.login_email(text) to authenticated;

-- =====================================================================
--  ขั้นตอนสุดท้าย: สร้างผู้ดูแลระบบคนแรก
--  แก้รหัสผ่านด้านล่างเป็นของคุณเอง (อย่างน้อย 8 ตัวอักษร) แล้วรันบรรทัดนี้ "ครั้งเดียว"
-- =====================================================================
-- select public.create_first_admin('admin', 'ใส่รหัสผ่านที่ปลอดภัยตรงนี้');
