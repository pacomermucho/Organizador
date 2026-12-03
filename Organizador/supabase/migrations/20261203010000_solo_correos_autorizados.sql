-- =====================================================================
-- Organizador · Gestión Comercial
-- Solo pueden crear cuenta los correos que Gerencia autorizó en
-- la tabla usuarios_iniciales. Ejecutar después del esquema inicial.
-- =====================================================================

create or replace function public.crear_perfil() returns trigger
language plpgsql security definer set search_path = public as $$
declare u usuarios_iniciales%rowtype;
begin
  select * into u from usuarios_iniciales where lower(email) = lower(new.email);
  if not found then
    raise exception 'Correo no autorizado: pide a Gerencia que lo agregue.';
  end if;
  insert into perfiles (id, email, nombre, rol, subgerencia)
  values (new.id, new.email, u.nombre, u.rol, u.subgerencia);
  return new;
end $$;

-- Si Gerencia cambia el rol o la subgerencia de un correo autorizado,
-- se actualiza también el perfil de esa persona.
create or replace function public.sincronizar_perfil() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  update perfiles set nombre = new.nombre, rol = new.rol, subgerencia = new.subgerencia
  where lower(email) = lower(new.email);
  return new;
end $$;

drop trigger if exists al_cambiar_autorizado on public.usuarios_iniciales;
create trigger al_cambiar_autorizado
  after update on public.usuarios_iniciales
  for each row execute function public.sincronizar_perfil();

-- Al quitar un correo autorizado, la persona pierde el acceso
-- (se borra su perfil; su cuenta queda sin permisos).
create or replace function public.quitar_perfil() returns trigger language plpgsql security definer set search_path = public as $$
begin
  if exists (select 1 from perfiles where lower(email) = lower(old.email) and rol = 'gerente')
     and (select count(*) from perfiles where rol = 'gerente') = 1 then
    raise exception 'Debe quedar al menos un gerente.';
  end if;
  delete from perfiles where lower(email) = lower(old.email);
  return old;
end $$;
drop trigger if exists al_quitar_autorizado on public.usuarios_iniciales;
create trigger al_quitar_autorizado after delete on public.usuarios_iniciales for each row execute function public.quitar_perfil();

-- Si un correo se vuelve a autorizar y la persona ya tenía cuenta,
-- la aplicación le recrea el perfil al entrar.
create or replace function public.recuperar_perfil() returns boolean language plpgsql security definer set search_path = public as $$
declare u usuarios_iniciales%rowtype; e text;
begin
  if auth.uid() is null then return false; end if;
  if exists (select 1 from perfiles where id = auth.uid()) then return true; end if;
  select email into e from auth.users where id = auth.uid();
  select * into u from usuarios_iniciales where lower(email) = lower(e);
  if not found then return false; end if;
  insert into perfiles (id, email, nombre, rol, subgerencia) values (auth.uid(), e, u.nombre, u.rol, u.subgerencia);
  return true;
end $$;
revoke all on function public.recuperar_perfil() from public;
grant execute on function public.recuperar_perfil() to authenticated;

-- Datos que la aplicación necesita para mantener el orden
alter table public.tableros add column if not exists auto boolean not null default false;
alter table public.avances  add column if not exists orden int not null default 0;
