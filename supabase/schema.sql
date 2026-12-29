-- Jalankan sekali di Supabase: SQL Editor > New query > Run.
create table if not exists public.pdte_store (
  user_id uuid primary key references auth.users(id) on delete cascade,
  data jsonb not null default '{}'::jsonb,
  updated_at timestamptz not null default now()
);

alter table public.pdte_store enable row level security;

drop policy if exists "dosen membaca data sendiri" on public.pdte_store;
drop policy if exists "dosen menambah data sendiri" on public.pdte_store;
drop policy if exists "dosen mengubah data sendiri" on public.pdte_store;
drop policy if exists "dosen menghapus data sendiri" on public.pdte_store;

create policy "dosen membaca data sendiri" on public.pdte_store
  for select to authenticated using (auth.uid() = user_id);
create policy "dosen menambah data sendiri" on public.pdte_store
  for insert to authenticated with check (auth.uid() = user_id);
create policy "dosen mengubah data sendiri" on public.pdte_store
  for update to authenticated using (auth.uid() = user_id) with check (auth.uid() = user_id);
create policy "dosen menghapus data sendiri" on public.pdte_store
  for delete to authenticated using (auth.uid() = user_id);
