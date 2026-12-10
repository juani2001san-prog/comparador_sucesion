-- ===========================================================================
-- Balance RT 54 — tablas en Supabase
-- ---------------------------------------------------------------------------
-- Pegá TODO esto en Supabase: panel del proyecto -> SQL Editor -> New query
-- -> pegar -> Run. Crea las 2 tablas que usa la sección "Balance RT 54".
-- Si no existen, la sección igual funciona bajando y subiendo el mapeo como
-- archivo.
-- ===========================================================================

-- Ficha fija de cada sociedad (+ cuadro de bienes de uso del último ejercicio)
create table if not exists public.balance_sociedades (
    id              bigint generated always as identity primary key,
    razon_social    text not null,
    cuit            text unique,
    domicilio       text,
    actividad       text,
    inscripcion     text,                 -- DPPJ / Registro Público
    fecha_cierre    text,                 -- 'dd/mm' del cierre de ejercicio
    capital         text,
    tamano          text,                 -- 'pequeña' | 'mediana' (Interpretación 18)
    extra           jsonb not null default '{}'::jsonb,   -- vencimiento, firmante, etc.
    cuadro_bu       jsonb,                -- {"cierre": "dd/mm/aaaa", "filas": [...]}
    creado_en       timestamptz not null default now(),
    actualizado_en  timestamptz not null default now()
);

create index if not exists idx_balance_sociedades_razon on public.balance_sociedades (lower(razon_social));

-- Mapeo de cuentas a rubros de cada sociedad (una fila por sociedad)
create table if not exists public.balance_mapeos (
    id               bigint generated always as identity primary key,
    sociedad_id      bigint not null unique references public.balance_sociedades(id) on delete cascade,
    filas            jsonb not null default '[]'::jsonb,
        -- [{"desde":..., "hasta":..., "rubro":..., "rubro_si_contrario":..., "funcion":...,
        --   "detalle":..., "nombre_nota":...}, ...]
    actualizado_en   timestamptz not null default now(),
    actualizado_por  text
);
