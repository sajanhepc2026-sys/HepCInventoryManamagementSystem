-- ============================================================================
-- HCV Program - Inventory & Asset Management System
-- Supabase / PostgreSQL schema
--
-- HOW TO USE:
--   1. Open your Supabase project -> SQL Editor -> New query
--   2. Paste this entire file and click "Run"
--   3. Tables, indexes, views, RLS policies, and seed data will all be created
--
-- This mirrors every module already built in the app:
--   Categories, Units, Designations, Departments, Sources (Admin Settings)
--   Hospitals & Warehouses
--   Inventory Items + per-warehouse Stock Levels + Stock Transactions
--   Tablet Assets + custody History (Takeover / Handover / Replace)
--   Staff
--   Handover Letters & Replacement Letters (so past letters can be reprinted)
-- ============================================================================

create extension if not exists pgcrypto;   -- for gen_random_uuid()

-- ============================================================================
-- 1. ADMIN SETTINGS / CONFIGURABLE LOOKUP TABLES
--    (Everything here is editable from the app's Admin Settings screen -
--     nothing about the business logic depends on hard-coded values.)
-- ============================================================================

create table public.categories (
  id          uuid primary key default gen_random_uuid(),
  name        text not null,
  group_name  text,                       -- e.g. "Medical Supplies" / "Equipment"
  created_at  timestamptz not null default now(),
  unique (name)
);

create table public.units (
  id    uuid primary key default gen_random_uuid(),
  name  text not null unique              -- e.g. "Piece", "Box", "Kit"
);

create table public.designations (
  id    uuid primary key default gen_random_uuid(),
  name  text not null unique              -- e.g. "Medical Officer", "Lab Technician"
);

create table public.departments (
  id    uuid primary key default gen_random_uuid(),
  name  text not null unique              -- e.g. "Hepatitis Clinic", "Laboratory"
);

create table public.sources (
  id    uuid primary key default gen_random_uuid(),
  name  text not null unique              -- e.g. "DHO Office G9", "Program HQ Islamabad"
);

-- ============================================================================
-- 2. HOSPITALS & WAREHOUSES (Central / Regional / Hospital hierarchy)
-- ============================================================================

create table public.hospitals (
  id          uuid primary key default gen_random_uuid(),
  name        text not null,
  type        text not null check (type in ('Central Warehouse', 'Regional Warehouse', 'Hospital Warehouse')),
  location    text,
  created_at  timestamptz not null default now()
);

-- ============================================================================
-- 3. STAFF
-- ============================================================================

create table public.staff (
  id            uuid primary key default gen_random_uuid(),
  employee_id   text,
  name          text not null,
  cnic          text,
  designation   text,                     -- free text, sourced from designations list in the UI
  department    text,                     -- free text, sourced from departments list in the UI
  hospital_id   uuid references public.hospitals(id) on delete set null,
  created_at    timestamptz not null default now()
);

create index idx_staff_hospital on public.staff(hospital_id);

-- ============================================================================
-- 4. INVENTORY ITEMS (general stock/supplies catalog)
-- ============================================================================

create table public.items (
  id              uuid primary key default gen_random_uuid(),
  sku             text not null,
  item_code       text not null,
  name            text not null,
  category_id     uuid references public.categories(id) on delete set null,
  unit            text not null,
  serial_number   text,
  min_threshold   integer not null default 0,
  image           text,
  created_at      timestamptz not null default now()
);

create index idx_items_category on public.items(category_id);

-- Stock quantity per item, per warehouse/hospital
create table public.stock_levels (
  id            uuid primary key default gen_random_uuid(),
  item_id       uuid not null references public.items(id) on delete cascade,
  hospital_id   uuid not null references public.hospitals(id) on delete cascade,
  quantity      integer not null default 0,
  updated_at    timestamptz not null default now(),
  unique (item_id, hospital_id)
);

create index idx_stock_levels_item on public.stock_levels(item_id);
create index idx_stock_levels_hospital on public.stock_levels(hospital_id);

-- Full audit trail of every stock movement
create table public.stock_transactions (
  id                uuid primary key default gen_random_uuid(),
  item_id           uuid references public.items(id) on delete set null,
  item_name         text not null,        -- snapshot, survives item deletion
  type              text not null check (type in ('RECEIVE','ISSUE','TRANSFER','ADJUST','RETURN','DAMAGED','LOST','DISPOSED')),
  qty               integer not null,
  from_hospital_id  uuid references public.hospitals(id) on delete set null,
  to_hospital_id    uuid references public.hospitals(id) on delete set null,
  txn_date          date not null default current_date,
  remarks           text,
  created_at        timestamptz not null default now()
);

create index idx_stock_txn_item on public.stock_transactions(item_id);
create index idx_stock_txn_date on public.stock_transactions(txn_date);

-- ============================================================================
-- 5. TABLET ASSETS (individually tracked devices with IMEI/serial number)
-- ============================================================================

create table public.tablets (
  id                  uuid primary key default gen_random_uuid(),
  serial_number       text not null unique,        -- IMEI
  model               text default 'IVAS Tablet',
  current_hospital_id uuid references public.hospitals(id) on delete set null,
  assigned_staff_id   uuid references public.staff(id) on delete set null,
  assigned_staff_name text,                         -- fallback when recipient isn't in staff table
  nadra_installed     boolean not null default false,
  battery_health      integer,
  status              text not null default 'In Stock'
                        check (status in ('In Stock','Assigned','Under Repair','Damaged','Lost','Disposed')),
  remarks             text,
  custom_fields       jsonb not null default '{}'::jsonb,  -- extra columns from Excel imports, preserved as-is
  created_at          timestamptz not null default now(),
  updated_at          timestamptz not null default now()
);

create index idx_tablets_hospital on public.tablets(current_hospital_id);
create index idx_tablets_staff on public.tablets(assigned_staff_id);
create index idx_tablets_status on public.tablets(status);

-- Full chain-of-custody log per device: Takeover (from source) / Handover / Takeover (from hospital) / Replaced / Added / Edited
create table public.tablet_history (
  id          uuid primary key default gen_random_uuid(),
  tablet_id   uuid not null references public.tablets(id) on delete cascade,
  event_date  date not null default current_date,
  event_type  text not null check (event_type in
                ('TAKEOVER_SOURCE','HANDOVER','TAKEOVER_HOSPITAL','REPLACED_OUT','REPLACED_IN','ADDED','EDITED')),
  detail      text,
  created_at  timestamptz not null default now()
);

create index idx_tablet_history_tablet on public.tablet_history(tablet_id);
create index idx_tablet_history_date on public.tablet_history(event_date);

-- ============================================================================
-- 6. HANDOVER LETTERS  (so a generated letter can always be reprinted later)
-- ============================================================================

create table public.handover_letters (
  id                        uuid primary key default gen_random_uuid(),
  ref_no                    text,
  letter_date               date not null default current_date,
  hospital_id               uuid references public.hospitals(id) on delete set null,
  handing_over_name         text not null,
  handing_over_designation  text,
  taken_over_staff_id       uuid references public.staff(id) on delete set null,
  taken_over_name           text not null,
  taken_over_designation    text,
  taken_over_contact        text,
  focal_person              text,
  created_at                timestamptz not null default now()
);

create table public.handover_letter_devices (
  id          uuid primary key default gen_random_uuid(),
  letter_id   uuid not null references public.handover_letters(id) on delete cascade,
  tablet_id   uuid references public.tablets(id) on delete set null,
  counter     text,
  handover_date date not null default current_date,
  status      text
);

create index idx_handover_letter_devices_letter on public.handover_letter_devices(letter_id);

-- ============================================================================
-- 7. REPLACEMENT LETTERS (old device swapped for a new device)
-- ============================================================================

create table public.replacement_letters (
  id                        uuid primary key default gen_random_uuid(),
  ref_no                    text,
  letter_date               date not null default current_date,
  hospital_id               uuid references public.hospitals(id) on delete set null,
  handing_over_name         text not null,
  handing_over_designation  text,
  taken_over_staff_id       uuid references public.staff(id) on delete set null,
  taken_over_name           text not null,
  taken_over_designation    text,
  taken_over_contact        text,
  created_at                timestamptz not null default now()
);

create table public.replacement_letter_devices (
  id                uuid primary key default gen_random_uuid(),
  letter_id         uuid not null references public.replacement_letters(id) on delete cascade,
  old_tablet_id     uuid references public.tablets(id) on delete set null,
  new_tablet_id     uuid references public.tablets(id) on delete set null,
  reason            text,
  counter           text,
  replacement_date  date not null default current_date,
  status            text,
  old_status        text
);

create index idx_replacement_letter_devices_letter on public.replacement_letter_devices(letter_id);

-- ============================================================================
-- 8. HANDY VIEWS
-- ============================================================================

-- Total quantity per item across all warehouses, with low-stock flag
create view public.item_stock_totals as
select
  i.id,
  i.name,
  i.sku,
  i.item_code,
  i.category_id,
  i.unit,
  i.min_threshold,
  coalesce(sum(sl.quantity), 0) as total_qty,
  coalesce(sum(sl.quantity), 0) < i.min_threshold as is_low_stock
from public.items i
left join public.stock_levels sl on sl.item_id = i.id
group by i.id;

-- Quick "who has what" view for tablets
create view public.tablet_directory as
select
  t.id,
  t.serial_number,
  t.model,
  t.status,
  h.name as hospital_name,
  coalesce(s.name, t.assigned_staff_name) as assigned_to,
  t.nadra_installed,
  t.battery_health
from public.tablets t
left join public.hospitals h on h.id = t.current_hospital_id
left join public.staff s on s.id = t.assigned_staff_id;

-- ============================================================================
-- 9. updated_at AUTO-TOUCH TRIGGER (stock_levels, tablets)
-- ============================================================================

create or replace function public.set_updated_at()
returns trigger language plpgsql as $$
begin
  new.updated_at = now();
  return new;
end;
$$;

create trigger trg_stock_levels_updated
  before update on public.stock_levels
  for each row execute function public.set_updated_at();

create trigger trg_tablets_updated
  before update on public.tablets
  for each row execute function public.set_updated_at();

-- ============================================================================
-- 10. ROW LEVEL SECURITY
--     Starting point: any authenticated (logged-in) user of your Supabase
--     project can read/write everything - suitable for an internal staff
--     tool where access is controlled by who has a login. Tighten these
--     policies later (e.g. by role or hospital) if you add user accounts
--     with different permission levels.
-- ============================================================================

alter table public.categories enable row level security;
alter table public.units enable row level security;
alter table public.designations enable row level security;
alter table public.departments enable row level security;
alter table public.sources enable row level security;
alter table public.hospitals enable row level security;
alter table public.staff enable row level security;
alter table public.items enable row level security;
alter table public.stock_levels enable row level security;
alter table public.stock_transactions enable row level security;
alter table public.tablets enable row level security;
alter table public.tablet_history enable row level security;
alter table public.handover_letters enable row level security;
alter table public.handover_letter_devices enable row level security;
alter table public.replacement_letters enable row level security;
alter table public.replacement_letter_devices enable row level security;

do $$
declare
  t text;
begin
  for t in
    select unnest(array[
      'categories','units','designations','departments','sources','hospitals',
      'staff','items','stock_levels','stock_transactions','tablets','tablet_history',
      'handover_letters','handover_letter_devices','replacement_letters','replacement_letter_devices'
    ])
  loop
    execute format(
      'create policy "Authenticated users full access" on public.%I for all to authenticated using (true) with check (true);',
      t
    );
  end loop;
end $$;

-- ============================================================================
-- 11. SEED DATA (matches the app's built-in defaults - safe to edit/remove)
-- ============================================================================

insert into public.categories (name, group_name) values
  ('RDT Kits', 'Medical Supplies'),
  ('Tablets', 'Equipment'),
  ('Blood Testing Devices', 'Equipment'),
  ('Printers', 'Equipment'),
  ('Barcode Scanners', 'Equipment');

insert into public.units (name) values
  ('Piece'), ('Box'), ('Pack'), ('Kit'), ('Unit'), ('Carton');

insert into public.designations (name) values
  ('Medical Officer'), ('Lab Technician'), ('Data Encoder'), ('Program Coordinator'), ('IT Support');

insert into public.departments (name) values
  ('Hepatitis Clinic'), ('Laboratory'), ('IT'), ('Administration'), ('Pharmacy');

insert into public.sources (name) values
  ('DHO Office G9'), ('Program HQ Islamabad'), ('PITB');

insert into public.hospitals (name, type, location) values
  ('Central Warehouse - Islamabad', 'Central Warehouse', 'Islamabad'),
  ('Regional Warehouse - Punjab', 'Regional Warehouse', 'Lahore'),
  ('DHQ Hospital Rawalpindi', 'Hospital Warehouse', 'Rawalpindi');

-- ============================================================================
-- Done. Next step: connect the app to Supabase using the project URL and
-- anon/public API key (Project Settings -> API), and swap the app's
-- window.storage calls for supabase-js queries against these tables.
-- ============================================================================
