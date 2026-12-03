-- =====================================================================
-- Organizador · Solicitar acceso
-- - La primera cuenta que se crea queda como gerente.
-- - Cualquiera puede crear su cuenta con su propio correo; queda en
--   espera y no ve ningún dato hasta que Gerencia la aprueba.
-- - Si Gerencia ya autorizó el correo, la persona entra directo.
-- Ejecutar después de los dos scripts anteriores.
-- =====================================================================

alter table public.perfiles add column if not exists estado text not null default 'activo';
alter table public.perfiles drop constraint if exists perfiles_estado_check;
alter table public.perfiles add constraint perfiles_estado_check check (estado in ('activo', 'pendiente'));

-- Ayudas de seguridad: una cuenta en espera no cuenta como gerente ni subgerente
create or replace function public.activo() returns boolean
language sql stable security definer set search_path = public as $$
  select exists (select 1 from perfiles where id = auth.uid() and estado = 'activo');
$$;
create or replace function public.es_gerente() returns boolean
language sql stable security definer set search_path = public as $$
  select exists (select 1 from perfiles where id = auth.uid() and rol = 'gerente' and estado = 'activo');
$$;
create or replace function public.mi_subgerencia() returns text
language sql stable security definer set search_path = public as $$
  select subgerencia from perfiles where id = auth.uid() and estado = 'activo';
$$;
create or replace function public.puede_ver_tarea(t uuid) returns boolean
language sql stable security definer set search_path = public as $$
  select public.activo() and exists (
    select 1 from tareas x
    where x.id = t and (public.es_gerente() or x.subgerencia = public.mi_subgerencia() or x.transversal)
  );
$$;

-- Lo que antes veía cualquier cuenta ahora exige estar aprobado
drop policy if exists "leer perfiles" on public.perfiles;
create policy "leer perfiles" on public.perfiles for select to authenticated
  using (id = auth.uid() or public.activo());
drop policy if exists "ver tableros" on public.tableros;
create policy "ver tableros" on public.tableros for select to authenticated
  using (public.activo() and (public.es_gerente() or subgerencia is null or subgerencia = public.mi_subgerencia()
         or exists (select 1 from public.tareas t where t.tablero = tableros.id and t.transversal)));
drop policy if exists "ver tareas" on public.tareas;
create policy "ver tareas" on public.tareas for select to authenticated
  using (public.activo() and (public.es_gerente() or subgerencia = public.mi_subgerencia() or transversal));

-- Nadie se aprueba ni se cambia el rol a sí mismo
create or replace function public.proteger_perfiles() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  if not public.es_gerente() and (new.rol is distinct from old.rol or new.subgerencia is distinct from old.subgerencia
     or new.email is distinct from old.email or new.estado is distinct from old.estado) then
    raise exception 'Solo Gerencia puede cambiar roles y subgerencias.';
  end if;
  if old.rol = 'gerente' and new.rol <> 'gerente'
     and (select count(*) from perfiles where rol = 'gerente') = 1 then
    raise exception 'Debe quedar al menos un gerente.';
  end if;
  return new;
end $$;

-- Al crear una cuenta
create or replace function public.crear_perfil() returns trigger
language plpgsql security definer set search_path = public as $$
declare u usuarios_iniciales%rowtype; n text; s text;
begin
  lock table perfiles in share row exclusive mode;
  n := coalesce(nullif(trim(new.raw_user_meta_data ->> 'nombre'), ''), split_part(new.email, '@', 1));
  -- 1) Primera cuenta: gerente. Se borran los correos de prueba.
  if not exists (select 1 from perfiles where rol = 'gerente') then
    delete from usuarios_iniciales where email like '%@organizador.test';
    insert into usuarios_iniciales (email, nombre, rol, subgerencia) values (lower(new.email), n, 'gerente', null)
      on conflict (email) do update set nombre = excluded.nombre, rol = 'gerente', subgerencia = null;
    insert into perfiles (id, email, nombre, rol, subgerencia, estado) values (new.id, new.email, n, 'gerente', null, 'activo');
    return new;
  end if;
  -- 2) Correo ya autorizado por Gerencia: entra directo
  select * into u from usuarios_iniciales where lower(email) = lower(new.email);
  if found then
    insert into perfiles (id, email, nombre, rol, subgerencia, estado) values (new.id, new.email, coalesce(nullif(u.nombre, ''), n), u.rol, u.subgerencia, 'activo');
    return new;
  end if;
  -- 3) Cualquier otro correo: queda en espera con la subgerencia que eligió
  s := new.raw_user_meta_data ->> 'subgerencia';
  if s is null or not exists (select 1 from subgerencias where sigla = s) then s := null; end if;
  insert into perfiles (id, email, nombre, rol, subgerencia, estado) values (new.id, new.email, n, 'subgerente', s, 'pendiente');
  return new;
end $$;

-- Autorizar un correo (o aprobar una solicitud) activa a la persona
create or replace function public.sincronizar_perfil() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  update perfiles set nombre = new.nombre, rol = new.rol, subgerencia = new.subgerencia, estado = 'activo'
  where lower(email) = lower(new.email);
  return new;
end $$;
drop trigger if exists al_autorizar on public.usuarios_iniciales;
create trigger al_autorizar after insert on public.usuarios_iniciales
  for each row execute function public.sincronizar_perfil();

-- Rechazar una solicitud: la cuenta queda sin acceso
create or replace function public.rechazar_solicitud(p uuid) returns void
language plpgsql security definer set search_path = public as $$
begin
  if not public.es_gerente() then raise exception 'Solo Gerencia puede rechazar solicitudes.'; end if;
  delete from perfiles where id = p and estado = 'pendiente';
end $$;
revoke all on function public.rechazar_solicitud(uuid) from public;
grant execute on function public.rechazar_solicitud(uuid) to authenticated;
