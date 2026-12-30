-- ===========================================================================
-- Mis tareas — tabla en Supabase
-- ---------------------------------------------------------------------------
-- Pegá TODO esto en Supabase: panel del proyecto -> SQL Editor -> New query
-- -> pegar -> Run. Se puede correr más de una vez: no borra nada.
-- ===========================================================================

create table if not exists public.mis_tareas (
    lista           text not null,        -- sale de la clave personal
    ruta            text not null,        -- 'tareas/<id>' | 'hechos/<AAAA-MM>'
    datos           jsonb not null default '{}'::jsonb,
    actualizado_en  timestamptz not null default now(),
    primary key (lista, ruta)
);

-- Solo la app (con la clave service_role) puede leer y escribir.
alter table public.mis_tareas enable row level security;
