-- Alfuluz Pro: skema Supabase. Jalankan SEKALI di Supabase -> SQL Editor -> New query -> Run.
-- Aman dijalankan ulang (memakai IF NOT EXISTS / OR REPLACE / DROP POLICY IF EXISTS).

-- =====================================================================
-- 1. Anggota rumah tangga dan peran
-- =====================================================================
create table if not exists public.members (
  user_id    uuid primary key references auth.users (id) on delete cascade,
  email      text not null default '',
  name       text not null default '',
  role       text not null default 'pemantau' check (role in ('pengelola', 'pemantau')),
  created_at timestamptz not null default now()
);

-- Fungsi bantu peran. security definer supaya kebijakan RLS tidak berputar ke tabelnya sendiri.
create or replace function public.is_member() returns boolean
language sql stable security definer set search_path = '' as $$
  select exists (select 1 from public.members where user_id = (select auth.uid()));
$$;

create or replace function public.is_manager() returns boolean
language sql stable security definer set search_path = '' as $$
  select exists (select 1 from public.members where user_id = (select auth.uid()) and role = 'pengelola');
$$;

-- Akun baru otomatis jadi anggota. Akun PERTAMA menjadi Pengelola, berikutnya Pemantau.
create or replace function public.handle_new_user() returns trigger
language plpgsql security definer set search_path = '' as $$
begin
  insert into public.members (user_id, email, name, role)
  values (
    new.id,
    coalesce(new.email, ''),
    coalesce(new.raw_user_meta_data ->> 'name', split_part(coalesce(new.email, ''), '@', 1)),
    case when exists (select 1 from public.members) then 'pemantau' else 'pengelola' end
  )
  on conflict (user_id) do nothing;
  return new;
end;
$$;

drop trigger if exists on_auth_user_created on auth.users;
create trigger on_auth_user_created after insert on auth.users
  for each row execute function public.handle_new_user();

-- Harus selalu ada minimal satu Pengelola (berlaku juga untuk penghapusan akun).
create or replace function public.keep_one_manager() returns trigger
language plpgsql security definer set search_path = '' as $$
begin
  if old.role = 'pengelola' and (tg_op = 'DELETE' or new.role <> 'pengelola') then
    if not exists (select 1 from public.members where role = 'pengelola' and user_id <> old.user_id) then
      raise exception 'Harus ada minimal satu Pengelola.';
    end if;
  end if;
  return case when tg_op = 'DELETE' then old else new end;
end;
$$;

drop trigger if exists members_keep_one_manager on public.members;
create trigger members_keep_one_manager before update or delete on public.members
  for each row execute function public.keep_one_manager();

alter table public.members enable row level security;

drop policy if exists members_select on public.members;
create policy members_select on public.members for select to authenticated
  using (public.is_member());

-- Hanya Pengelola yang boleh mengubah peran; kolom lain dikunci oleh pembatasan GRANT di bawah.
drop policy if exists members_update on public.members;
create policy members_update on public.members for update to authenticated
  using (public.is_manager()) with check (public.is_manager());

revoke all on public.members from anon, authenticated;
grant select on public.members to authenticated;
grant update (role) on public.members to authenticated;

-- =====================================================================
-- 2. Data aplikasi: satu tabel untuk semua "koleksi" (baris = JSON teks, urut lewat pos)
-- =====================================================================
create table if not exists public.app_rows (
  id         uuid primary key default gen_random_uuid(),
  coll       text not null check (coll in (
    'transactions', 'accounts', 'categories', 'goals', 'bills', 'investments', 'debts', 'recurring_incomes',
    'assets', 'watchlist', 'budgets', 'household_settings', 'health_history', 'networth_history', 'props', 'user_props')),
  pos        integer not null default 0,
  data       text not null default '[]',
  -- set null (bukan cascade): menghapus sebuah akun tidak boleh ikut menghapus data keuangan bersama.
  -- Baris user_props milik akun yang dihapus menjadi yatim dan tak terbaca siapa pun.
  created_by uuid default auth.uid() references auth.users (id) on delete set null,
  updated_at timestamptz not null default now()
);
create index if not exists app_rows_coll_pos_idx on public.app_rows (coll, pos);
create index if not exists app_rows_owner_idx on public.app_rows (created_by);

alter table public.app_rows enable row level security;

-- Data bersama: semua anggota boleh membaca, hanya Pengelola yang boleh menulis.
-- user_props (bahasa, tema, nama, kunci AI, riwayat chat): hanya pemiliknya, anggota mana pun boleh menulis miliknya.
drop policy if exists app_rows_select on public.app_rows;
create policy app_rows_select on public.app_rows for select to authenticated
  using ((coll <> 'user_props' and public.is_member())
      or (coll = 'user_props' and created_by = (select auth.uid())));

drop policy if exists app_rows_insert on public.app_rows;
create policy app_rows_insert on public.app_rows for insert to authenticated
  with check ((coll <> 'user_props' and public.is_manager())
           or (coll = 'user_props' and public.is_member() and created_by = (select auth.uid())));

drop policy if exists app_rows_update on public.app_rows;
create policy app_rows_update on public.app_rows for update to authenticated
  using ((coll <> 'user_props' and public.is_manager())
      or (coll = 'user_props' and created_by = (select auth.uid())))
  with check ((coll <> 'user_props' and public.is_manager())
           or (coll = 'user_props' and created_by = (select auth.uid())));

drop policy if exists app_rows_delete on public.app_rows;
create policy app_rows_delete on public.app_rows for delete to authenticated
  using ((coll <> 'user_props' and public.is_manager())
      or (coll = 'user_props' and created_by = (select auth.uid())));

revoke all on public.app_rows from anon, authenticated;
grant select, insert, update, delete on public.app_rows to authenticated;

create or replace function public.touch_updated_at() returns trigger
language plpgsql set search_path = '' as $$
begin new.updated_at = now(); return new; end;
$$;
drop trigger if exists app_rows_touch on public.app_rows;
create trigger app_rows_touch before update on public.app_rows
  for each row execute function public.touch_updated_at();

-- =====================================================================
-- 3. Keep-alive: dipanggil berkala oleh GitHub Actions agar project Free tidak dijeda.
--    Menyentuh tabel sungguhan (aktivitas database), tidak membocorkan isi apa pun.
-- =====================================================================
create or replace function public.ping() returns timestamptz
language plpgsql security definer set search_path = '' as $$
begin
  perform 1 from public.app_rows limit 1;
  perform 1 from public.members limit 1;
  return now();
end;
$$;
revoke all on function public.ping() from public;
grant execute on function public.ping() to anon, authenticated;

-- =====================================================================
-- 4. Isi anggota untuk akun yang SUDAH ada sebelum skema ini dijalankan (aman diulang).
--    Akun tertua menjadi Pengelola bila belum ada anggota sama sekali; sisanya Pemantau.
-- =====================================================================
insert into public.members (user_id, email, name, role)
select u.id, coalesce(u.email, ''), split_part(coalesce(u.email, ''), '@', 1),
       case when row_number() over (order by u.created_at) = 1 and not exists (select 1 from public.members)
            then 'pengelola' else 'pemantau' end
from auth.users u
where not exists (select 1 from public.members m where m.user_id = u.id);
