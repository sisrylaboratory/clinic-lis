-- =====================================================================
--  002: เข้าสู่ระบบด้วยอีเมล, รูปโปรไฟล์ผู้ใช้, โลโก้องค์กร/ไอคอนแอป
--  รันต่อจาก schema.sql (รันซ้ำได้)
-- =====================================================================

-- ---------------------------------------------------------------------
-- 1) ชื่อเข้าสู่ระบบ = อีเมลจริง (ยังรองรับชื่อผู้ใช้แบบเดิม เช่น admin → admin@clinic.local)
-- ---------------------------------------------------------------------
create or replace function public.login_email(p_username text)
returns text language sql immutable as $$
  select case when position('@' in trim(p_username)) > 0
              then lower(trim(p_username))
              else lower(trim(p_username)) || '@clinic.local' end;
$$;

create or replace function public.is_valid_email(p text)
returns boolean language sql immutable as $$
  select coalesce(trim(p) ~* '^[^@\s]+@[^@\s]+\.[^@\s]+$', false);
$$;

-- ผู้ดูแล: เพิ่ม/แก้ไขผู้ใช้ (p_username = อีเมลที่ใช้เข้าสู่ระบบ)
create or replace function public.admin_save_user(p_user_id text, p_username text, p_fullname text, p_role text, p_email text, p_phone text, p_default_password text default '123456')
returns text language plpgsql security definer set search_path = public, auth, extensions as $$
declare uid uuid; r public.sheet_rows; em text := lower(trim(coalesce(p_username, '')));
begin
  if not public.is_admin() then raise exception 'เฉพาะผู้ดูแลระบบเท่านั้น'; end if;
  if not public.is_valid_email(em) then raise exception 'กรุณาระบุอีเมลให้ถูกต้อง'; end if;
  if coalesce(trim(p_fullname), '') = '' then raise exception 'กรุณาระบุชื่อ-นามสกุล'; end if;
  if p_role not in ('Admin', 'System Administrator', 'MRO', 'Counselor', 'Lab', 'Viewer') then
    raise exception 'สิทธิ์การใช้งานไม่ถูกต้อง: %', p_role;
  end if;

  if coalesce(p_user_id, '') = '' then
    uid := public._create_auth_user(em, p_default_password);
    insert into public.sheet_rows (sheet, data) values ('Users', jsonb_build_array(
      uid::text, em, '', p_fullname, p_role, em, coalesce(nullif(p_phone, ''), '-'),
      'Active', 'TRUE', jsonb_build_object('$d', to_char(now() at time zone 'utc', 'YYYY-MM-DD"T"HH24:MI:SS"Z"')), '', ''));
    return uid::text;
  end if;

  select * into r from public.sheet_rows where sheet = 'Users' and data->>0 = p_user_id limit 1;
  if r.id is null then raise exception 'ไม่พบผู้ใช้งาน'; end if;
  if public.login_email(r.data->>1) <> em then
    if exists (select 1 from auth.users where email = em) then
      raise exception 'อีเมล % มีผู้ใช้งานแล้ว', em;
    end if;
    update auth.users set email = em, updated_at = now() where id = p_user_id::uuid;
    update auth.identities set identity_data = jsonb_set(identity_data, '{email}', to_jsonb(em))
     where user_id = p_user_id::uuid and provider = 'email';
  end if;
  update public.sheet_rows
     set data = jsonb_set(jsonb_set(jsonb_set(jsonb_set(jsonb_set(data,
                 '{1}', to_jsonb(em)), '{3}', to_jsonb(p_fullname)), '{4}', to_jsonb(p_role)),
                 '{5}', to_jsonb(em)), '{6}', to_jsonb(coalesce(nullif(p_phone, ''), '-'))),
         updated_at = now()
   where id = r.id;
  return p_user_id;
end $$;

-- ---------------------------------------------------------------------
-- 2) โปรไฟล์ของตนเอง: ชื่อ เบอร์โทร รูปโปรไฟล์ (อีเมลเข้าสู่ระบบเปลี่ยนได้โดย Admin เท่านั้น)
--    p_profile_pic: null = ไม่เปลี่ยน, '' = ลบรูป, 'data:image/...' = รูปใหม่ (ไม่เกิน ~300KB)
-- ---------------------------------------------------------------------
drop function if exists public.update_my_profile(text, text, text);
create or replace function public.update_my_profile(p_fullname text, p_email text default null, p_phone text default null, p_profile_pic text default null)
returns void language plpgsql security definer set search_path = public as $$
begin
  if coalesce(trim(p_fullname), '') = '' then raise exception 'กรุณาระบุชื่อ-นามสกุล'; end if;
  if p_profile_pic is not null and p_profile_pic <> '' then
    if p_profile_pic !~ '^data:image/(png|jpeg|webp);base64,' then raise exception 'รูปแบบรูปภาพไม่ถูกต้อง'; end if;
    if length(p_profile_pic) > 300000 then raise exception 'รูปภาพใหญ่เกินไป'; end if;
  end if;
  update public.sheet_rows
     set data = jsonb_set(jsonb_set(data, '{3}', to_jsonb(trim(p_fullname))), '{6}', to_jsonb(coalesce(nullif(p_phone, ''), '-'))),
         updated_at = now()
   where sheet = 'Users' and data->>0 = auth.uid()::text;
  if p_profile_pic is not null then
    update public.sheet_rows
       set data = (case when jsonb_array_length(data) < 12
                        then data || (select jsonb_agg('""'::jsonb) from generate_series(1, 12 - jsonb_array_length(data)))
                        else data end)
     where sheet = 'Users' and data->>0 = auth.uid()::text;
    update public.sheet_rows set data = jsonb_set(data, '{11}', to_jsonb(p_profile_pic)), updated_at = now()
     where sheet = 'Users' and data->>0 = auth.uid()::text;
  end if;
end $$;
revoke execute on function public.update_my_profile(text, text, text, text) from public, anon;
grant execute on function public.update_my_profile(text, text, text, text) to authenticated;
revoke execute on function public.is_valid_email(text) from public, anon;

-- ---------------------------------------------------------------------
-- 3) โลโก้องค์กร + ไอคอนแอป: เก็บใน Storage bucket "branding" (ทุกคนเปิดดูได้, Admin เท่านั้นที่อัปโหลดได้)
-- ---------------------------------------------------------------------
insert into storage.buckets (id, name, public, file_size_limit, allowed_mime_types)
values ('branding', 'branding', true, 2097152, array['image/png', 'image/jpeg', 'image/webp'])
on conflict (id) do update set public = true, file_size_limit = 2097152,
  allowed_mime_types = array['image/png', 'image/jpeg', 'image/webp'];

drop policy if exists branding_admin_select on storage.objects;
create policy branding_admin_select on storage.objects for select to authenticated
  using (bucket_id = 'branding' and (select public.is_admin()));
drop policy if exists branding_admin_insert on storage.objects;
create policy branding_admin_insert on storage.objects for insert to authenticated
  with check (bucket_id = 'branding' and (select public.is_admin()));
drop policy if exists branding_admin_update on storage.objects;
create policy branding_admin_update on storage.objects for update to authenticated
  using (bucket_id = 'branding' and (select public.is_admin()))
  with check (bucket_id = 'branding' and (select public.is_admin()));
drop policy if exists branding_admin_delete on storage.objects;
create policy branding_admin_delete on storage.objects for delete to authenticated
  using (bucket_id = 'branding' and (select public.is_admin()));
