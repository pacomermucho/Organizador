-- =====================================================================
-- Organizador · Gestión Comercial
-- Esquema inicial de la base de datos para Supabase.
-- Ejecutar una sola vez en un proyecto nuevo: SQL Editor > pegar todo > Run.
-- =====================================================================

-- ---------------------------------------------------------------------
-- 1. Tablas
-- ---------------------------------------------------------------------

-- Subgerencias de la Gerencia de Gestión Comercial
create table public.subgerencias (
  sigla  text primary key,
  nombre text not null
);

-- Lista de correos autorizados y su rol. Al crear un usuario en
-- Authentication con uno de estos correos, recibe este rol solo.
create table public.usuarios_iniciales (
  email        text primary key,
  nombre       text not null,
  rol          text not null check (rol in ('gerente', 'subgerente')),
  subgerencia  text references public.subgerencias (sigla),
  check (rol = 'gerente' or subgerencia is not null)
);

-- Perfil de cada usuario con cuenta (uno por usuario de Authentication)
create table public.perfiles (
  id           uuid primary key references auth.users (id) on delete cascade,
  email        text not null unique,
  nombre       text not null,
  rol          text not null default 'subgerente' check (rol in ('gerente', 'subgerente')),
  subgerencia  text references public.subgerencias (sigla),
  creado       timestamptz not null default now()
);

-- Lo que Gerencia permite hacer a los subgerentes (una sola fila)
create table public.permisos (
  id          boolean primary key default true check (id),
  crear       boolean not null default true,   -- crear tareas propias
  editar      boolean not null default true,   -- modificar tareas creadas por su subgerencia
  importar    boolean not null default true,   -- importar su propio Excel
  avance_ger  boolean not null default true    -- registrar avances en tareas asignadas por Gerencia
);

-- Tableros: grupos de tareas (cada hoja de un Excel importado es un tablero)
create table public.tableros (
  id               uuid primary key default gen_random_uuid(),
  nombre           text not null,
  subgerencia      text references public.subgerencias (sigla),
  hoja             text,                 -- nombre de la hoja de Excel de origen
  fila_encabezado  int,
  columnas         jsonb not null default '{}'::jsonb,
  columnas_extra   jsonb not null default '[]'::jsonb,
  estados          text[] not null default array['Pendiente', 'En Proceso', 'En Revisión', 'Realizada'],
  prioridades      text[] not null default array['Alta', 'Media', 'Baja'],
  responsables     text[] not null default '{}',
  oculto           boolean not null default false,
  creado_por       uuid references public.perfiles (id) on delete set null default auth.uid(),
  creado           timestamptz not null default now()
);

-- Reuniones del calendario
create table public.reuniones (
  id          uuid primary key default gen_random_uuid(),
  titulo      text not null,
  fecha       date not null,
  hora        text not null default '09:00' check (hora ~ '^\d{2}:\d{2}$'),
  modalidad   text not null default 'Presencial' check (modalidad in ('Presencial', 'Virtual')),
  enlace      text not null default '',
  agenda      text not null default '',
  estado      text not null default 'Programada' check (estado in ('Programada', 'En curso', 'Finalizada', 'Cancelada')),
  convocadas  text[] not null default '{}',
  creado_por  uuid references public.perfiles (id) on delete set null default auth.uid(),
  creado      timestamptz not null default now()
);

-- Tareas
create table public.tareas (
  id           uuid primary key default gen_random_uuid(),
  tablero      uuid not null references public.tableros (id) on delete cascade,
  titulo       text not null,
  estado       text not null default 'Pendiente',
  prioridad    text not null default '',
  responsable  text not null default '',
  subgerencia  text not null references public.subgerencias (sigla),
  inicio       date,
  vence        date,
  avance       int not null default 0 check (avance between 0 and 100),
  detalle      text not null default '',
  comentario   text not null default '',
  extra        jsonb not null default '{}'::jsonb,   -- columnas propias del Excel
  reunion      uuid references public.reuniones (id) on delete set null,
  cierre       date,                                  -- fecha de cierre real
  transversal  boolean not null default false,        -- la ven todas las subgerencias
  origen       text not null default 'sub' check (origen in ('ger', 'sub')),  -- ger = asignada por Gerencia
  fila_excel   int,                                   -- fila de origen en el Excel importado
  clave_excel  text,                                  -- para reconocerla al reimportar
  cambios      jsonb not null default '{}'::jsonb,    -- campos cambiados desde la importación
  creado_por   uuid references public.perfiles (id) on delete set null default auth.uid(),
  creado       timestamptz not null default now(),
  actualizado  timestamptz not null default now(),
  check (vence is null or inicio is null or vence >= inicio)
);
create index tareas_subgerencia_idx on public.tareas (subgerencia);
create index tareas_tablero_idx on public.tareas (tablero);
create index tareas_vence_idx on public.tareas (vence);

-- Historial de avances de cada tarea
create table public.avances (
  id                 uuid primary key default gen_random_uuid(),
  tarea              uuid not null references public.tareas (id) on delete cascade,
  fecha              date,
  porcentaje         int check (porcentaje between 0 and 100),
  texto              text not null default '',
  autor              text not null default '',
  autor_id           uuid references public.perfiles (id) on delete set null default auth.uid(),
  reunion            uuid references public.reuniones (id) on delete set null,
  evidencia_ruta     text,      -- ruta del archivo en el almacenamiento "evidencias"
  evidencia_nombre   text,
  creado             timestamptz not null default now()
);
create index avances_tarea_idx on public.avances (tarea);

-- Anuncios de Gerencia
create table public.anuncios (
  id                  uuid primary key default gen_random_uuid(),
  titulo              text not null,
  texto               text not null,
  fecha               date not null default current_date,
  para                text[] not null default '{}',
  pedir_confirmacion  boolean not null default true,
  creado_por          uuid references public.perfiles (id) on delete set null default auth.uid(),
  creado              timestamptz not null default now()
);

-- Respuestas de las subgerencias a los anuncios
create table public.respuestas (
  id           uuid primary key default gen_random_uuid(),
  anuncio      uuid not null references public.anuncios (id) on delete cascade,
  subgerencia  text not null references public.subgerencias (sigla),
  tipo         text not null check (tipo in ('confirmacion', 'licencia', 'mensaje')),
  texto        text not null default '',
  fecha        date not null default current_date,
  autor_id     uuid references public.perfiles (id) on delete set null default auth.uid(),
  unique (anuncio, subgerencia)
);

-- Preferencias de cada usuario (tipo de gráfico, canales, tamaño de letra, bloques)
create table public.preferencias (
  usuario  uuid primary key references public.perfiles (id) on delete cascade default auth.uid(),
  datos    jsonb not null default '{}'::jsonb
);

-- ---------------------------------------------------------------------
-- 2. Funciones de apoyo
-- ---------------------------------------------------------------------

create or replace function public.es_gerente() returns boolean
language sql stable security definer set search_path = public as $$
  select exists (select 1 from perfiles where id = auth.uid() and rol = 'gerente');
$$;

create or replace function public.mi_subgerencia() returns text
language sql stable security definer set search_path = public as $$
  select subgerencia from perfiles where id = auth.uid();
$$;

create or replace function public.permiso(nombre text) returns boolean
language sql stable security definer set search_path = public as $$
  select case nombre
    when 'crear' then crear when 'editar' then editar
    when 'importar' then importar when 'avance_ger' then avance_ger
    else false end
  from permisos where id;
$$;

create or replace function public.puede_ver_tarea(t uuid) returns boolean
language sql stable security definer set search_path = public as $$
  select exists (
    select 1 from tareas x
    where x.id = t and (public.es_gerente() or x.subgerencia = public.mi_subgerencia() or x.transversal)
  );
$$;

create or replace function public.puede_avanzar_tarea(t uuid) returns boolean
language sql stable security definer set search_path = public as $$
  select public.es_gerente() or exists (
    select 1 from tareas x
    where x.id = t and x.subgerencia = public.mi_subgerencia()
      and (x.origen = 'sub' or public.permiso('avance_ger'))
  );
$$;

-- Crea el perfil al crear un usuario en Authentication,
-- con el rol que figura en usuarios_iniciales para ese correo.
create or replace function public.crear_perfil() returns trigger
language plpgsql security definer set search_path = public as $$
declare u usuarios_iniciales%rowtype;
begin
  select * into u from usuarios_iniciales where lower(email) = lower(new.email);
  insert into perfiles (id, email, nombre, rol, subgerencia)
  values (new.id, new.email, coalesce(u.nombre, split_part(new.email, '@', 1)),
          coalesce(u.rol, 'subgerente'), u.subgerencia);
  return new;
end $$;

create trigger al_crear_usuario
  after insert on auth.users
  for each row execute function public.crear_perfil();

-- Jerarquía: un subgerente no puede cambiar los datos de una tarea
-- asignada por Gerencia; solo su avance, estado, comentario y cierre.
create or replace function public.proteger_tareas() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  new.actualizado := now();
  if public.es_gerente() then return new; end if;
  if tg_op = 'INSERT' then
    new.origen := 'sub';
    return new;
  end if;
  if old.origen = 'ger' then
    if not public.permiso('avance_ger') then
      raise exception 'Esta tarea fue asignada por Gerencia y solo Gerencia puede cambiarla.';
    end if;
    if new.titulo is distinct from old.titulo or new.prioridad is distinct from old.prioridad
       or new.responsable is distinct from old.responsable or new.inicio is distinct from old.inicio
       or new.vence is distinct from old.vence or new.subgerencia is distinct from old.subgerencia
       or new.tablero is distinct from old.tablero or new.reunion is distinct from old.reunion
       or new.transversal is distinct from old.transversal or new.origen is distinct from old.origen then
      raise exception 'Esta tarea fue asignada por Gerencia: solo puedes registrar avances.';
    end if;
  else
    if new.origen is distinct from old.origen or new.transversal is distinct from old.transversal then
      raise exception 'Solo Gerencia puede cambiar el origen o hacer transversal una tarea.';
    end if;
  end if;
  return new;
end $$;

create trigger proteger_tareas
  before insert or update on public.tareas
  for each row execute function public.proteger_tareas();

-- Un usuario no puede cambiarse su propio rol ni su subgerencia
create or replace function public.proteger_perfiles() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  if not public.es_gerente() and (new.rol is distinct from old.rol or new.subgerencia is distinct from old.subgerencia or new.email is distinct from old.email) then
    raise exception 'Solo Gerencia puede cambiar roles y subgerencias.';
  end if;
  if old.rol = 'gerente' and new.rol <> 'gerente'
     and (select count(*) from perfiles where rol = 'gerente') = 1 then
    raise exception 'Debe quedar al menos un gerente.';
  end if;
  return new;
end $$;

create trigger proteger_perfiles
  before update on public.perfiles
  for each row execute function public.proteger_perfiles();

-- ---------------------------------------------------------------------
-- 3. Seguridad por fila (quién ve y cambia qué)
-- ---------------------------------------------------------------------

alter table public.subgerencias       enable row level security;
alter table public.usuarios_iniciales enable row level security;
alter table public.perfiles           enable row level security;
alter table public.permisos           enable row level security;
alter table public.tableros           enable row level security;
alter table public.reuniones          enable row level security;
alter table public.tareas             enable row level security;
alter table public.avances            enable row level security;
alter table public.anuncios           enable row level security;
alter table public.respuestas         enable row level security;
alter table public.preferencias       enable row level security;

-- Subgerencias: todos las leen, Gerencia las edita
create policy "leer subgerencias" on public.subgerencias for select to authenticated using (true);
create policy "gerencia edita subgerencias" on public.subgerencias for all to authenticated
  using (public.es_gerente()) with check (public.es_gerente());

-- Correos autorizados: solo Gerencia
create policy "gerencia maneja usuarios iniciales" on public.usuarios_iniciales for all to authenticated
  using (public.es_gerente()) with check (public.es_gerente());

-- Perfiles: todos leen nombres; cada uno edita su nombre; Gerencia edita todo
create policy "leer perfiles" on public.perfiles for select to authenticated using (true);
create policy "editar mi perfil" on public.perfiles for update to authenticated
  using (id = auth.uid() or public.es_gerente()) with check (id = auth.uid() or public.es_gerente());

-- Permisos: todos los leen, Gerencia los cambia
create policy "leer permisos" on public.permisos for select to authenticated using (true);
create policy "gerencia cambia permisos" on public.permisos for update to authenticated
  using (public.es_gerente()) with check (public.es_gerente());

-- Tableros
create policy "ver tableros" on public.tableros for select to authenticated
  using (public.es_gerente() or subgerencia is null or subgerencia = public.mi_subgerencia()
         or exists (select 1 from public.tareas t where t.tablero = tableros.id and t.transversal));
create policy "crear tableros" on public.tableros for insert to authenticated
  with check (public.es_gerente()
              or (subgerencia = public.mi_subgerencia() and (public.permiso('crear') or public.permiso('importar'))));
create policy "editar tableros" on public.tableros for update to authenticated
  using (public.es_gerente() or (subgerencia = public.mi_subgerencia() and public.permiso('importar')))
  with check (public.es_gerente() or subgerencia = public.mi_subgerencia());
create policy "borrar tableros" on public.tableros for delete to authenticated
  using (public.es_gerente() or (subgerencia = public.mi_subgerencia() and public.permiso('importar')
         and not exists (select 1 from public.tareas t where t.tablero = tableros.id and t.origen = 'ger')));

-- Reuniones: cada subgerencia ve las que la convocan; Gerencia las maneja
create policy "ver reuniones" on public.reuniones for select to authenticated
  using (public.es_gerente() or public.mi_subgerencia() = any (convocadas));
create policy "gerencia maneja reuniones" on public.reuniones for all to authenticated
  using (public.es_gerente()) with check (public.es_gerente());

-- Tareas
create policy "ver tareas" on public.tareas for select to authenticated
  using (public.es_gerente() or subgerencia = public.mi_subgerencia() or transversal);
create policy "crear tareas" on public.tareas for insert to authenticated
  with check (public.es_gerente()
              or (subgerencia = public.mi_subgerencia() and (public.permiso('crear') or public.permiso('importar'))));
create policy "actualizar tareas" on public.tareas for update to authenticated
  using (public.es_gerente()
         or (subgerencia = public.mi_subgerencia() and (origen = 'ger' or public.permiso('editar') or public.permiso('importar'))))
  with check (public.es_gerente() or subgerencia = public.mi_subgerencia());
create policy "borrar tareas" on public.tareas for delete to authenticated
  using (public.es_gerente() or (subgerencia = public.mi_subgerencia() and origen = 'sub' and public.permiso('editar')));

-- Avances
create policy "ver avances" on public.avances for select to authenticated
  using (public.puede_ver_tarea(tarea));
create policy "registrar avances" on public.avances for insert to authenticated
  with check (public.puede_avanzar_tarea(tarea));
create policy "gerencia corrige avances" on public.avances for update to authenticated
  using (public.es_gerente()) with check (public.es_gerente());
create policy "gerencia borra avances" on public.avances for delete to authenticated
  using (public.es_gerente());

-- Anuncios
create policy "ver anuncios" on public.anuncios for select to authenticated
  using (public.es_gerente() or public.mi_subgerencia() = any (para));
create policy "gerencia maneja anuncios" on public.anuncios for all to authenticated
  using (public.es_gerente()) with check (public.es_gerente());

-- Respuestas: cada subgerencia responde por sí misma
create policy "ver respuestas" on public.respuestas for select to authenticated
  using (public.es_gerente() or subgerencia = public.mi_subgerencia());
create policy "responder anuncio" on public.respuestas for insert to authenticated
  with check (subgerencia = public.mi_subgerencia()
              and exists (select 1 from public.anuncios a where a.id = anuncio and public.mi_subgerencia() = any (a.para)));
create policy "cambiar mi respuesta" on public.respuestas for update to authenticated
  using (subgerencia = public.mi_subgerencia()) with check (subgerencia = public.mi_subgerencia());

-- Preferencias: cada uno las suyas
create policy "mis preferencias" on public.preferencias for all to authenticated
  using (usuario = auth.uid()) with check (usuario = auth.uid());

-- ---------------------------------------------------------------------
-- 4. Almacenamiento de evidencias (archivos de hasta 1 MB)
--    Ruta de cada archivo: <id de la tarea>/<nombre del archivo>
-- ---------------------------------------------------------------------

insert into storage.buckets (id, name, public, file_size_limit)
values ('evidencias', 'evidencias', false, 1048576)
on conflict (id) do nothing;

create or replace function public.tarea_de_ruta(ruta text) returns uuid
language plpgsql immutable as $$
begin
  return split_part(ruta, '/', 1)::uuid;
exception when others then
  return null;
end $$;

create policy "ver evidencias" on storage.objects for select to authenticated
  using (bucket_id = 'evidencias' and public.puede_ver_tarea(public.tarea_de_ruta(name)));
create policy "subir evidencias" on storage.objects for insert to authenticated
  with check (bucket_id = 'evidencias' and public.puede_avanzar_tarea(public.tarea_de_ruta(name)));

-- ---------------------------------------------------------------------
-- 5. Actualización en vivo entre usuarios
-- ---------------------------------------------------------------------

alter publication supabase_realtime add table
  public.tareas, public.avances, public.tableros, public.reuniones,
  public.anuncios, public.respuestas, public.permisos, public.perfiles;

-- ---------------------------------------------------------------------
-- 6. Datos iniciales
-- ---------------------------------------------------------------------

insert into public.subgerencias (sigla, nombre) values
  ('GCS', 'Servicios Comerciales Gracos'),
  ('GCA', 'Atención al Consumidor'),
  ('GCN', 'Atención al Consumidor Norte'),
  ('GCR', 'Atención al Consumidor Sistemas Regionales'),
  ('GCC', 'Cobranzas'),
  ('GCT', 'Gestión y Aplicación de Tarifas');

insert into public.permisos (id) values (true);

-- Correos de prueba. El script 3 los borra cuando se crea la primera cuenta.
insert into public.usuarios_iniciales (email, nombre, rol, subgerencia) values
  ('gc@organizador.test',  'Gerencia GC',                   'gerente',    null),
  ('gcs@organizador.test', 'Subgerencia GCS',               'subgerente', 'GCS'),
  ('gca@organizador.test', 'Subgerencia GCA',                'subgerente', 'GCA'),
  ('gcn@organizador.test', 'Subgerencia GCN',                   'subgerente', 'GCN'),
  ('gcr@organizador.test', 'Subgerencia GCR',               'subgerente', 'GCR'),
  ('gcc@organizador.test', 'Subgerencia GCC',               'subgerente', 'GCC'),
  ('gct@organizador.test', 'Subgerencia GCT',               'subgerente', 'GCT');
