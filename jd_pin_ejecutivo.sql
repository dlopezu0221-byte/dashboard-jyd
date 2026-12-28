-- =====================================================================
--  GRUPO J&D · Restablecer PIN de un estudio o modelo por su Ejecutivo Comercial
--  Ejecutar UNA vez en Supabase → SQL Editor → New query → Run.
--  Es seguro volver a ejecutarlo. No borra ni modifica datos existentes.
--
--  Qué hace: crea las funciones que usa la sección "Acceso al portal" (formulario de
--  edición y pestaña del perfil) de un estudio o de un modelo:
--    1) jd_ejecutivo_portal_estudio / jd_ejecutivo_portal_modelo: devuelven el usuario del
--       portal de ese estudio o modelo (nombre, correo, cédula, estado).
--    2) jd_ejecutivo_reset_pin(p_user, p_pin): asigna un PIN temporal nuevo a ese usuario
--       del portal y lo marca como "debe crear su PIN propio".
--    3) jd_es_ejecutivo_de_estudio / jd_es_ejecutivo_de_modelo: verifican que el estudio o
--       modelo esté asignado al ejecutivo.
--  El Ejecutivo Comercial NO puede crear ni activar portales: solo restablecer el PIN.
--  Este script también elimina la función jd_ejecutivo_crear_portal_estudio si existía.
--  Regla de seguridad: un Ejecutivo Comercial SOLO puede usarlas sobre usuarios
--  de portal de estudios y modelos que tiene asignados. La asignación se reconoce si el estudio
--  guarda como ejecutivo su usuario o su ficha de empleado (por usuario_id o por correo), o si él mismo registró el estudio. Para el Ejecutivo Líder Grupo J&D incluye además los estudios sin ejecutivo o asignados a "Grupo J&D" (igual que su Mi Base de Datos).
--  Nunca sobre cuentas de administración, gerencia ni otros ejecutivos.
--  Super Admin y Gerencia pueden usarlas sobre cualquier estudio.
--
--  Reversión:
--    drop function public.jd_ejecutivo_reset_pin(uuid, text);
--    drop function public.jd_ejecutivo_portal_modelo(text);
--    drop function public.jd_es_ejecutivo_de_modelo(text);
--    drop function public.jd_es_ejecutivo_de_estudio(text);
--    drop function public.jd_ejecutivo_portal_estudio(text);
-- =====================================================================

create or replace function public.jd_es_ejecutivo_de_estudio(p_estudio text)
returns boolean
language plpgsql
stable
security definer
set search_path = public, auth, extensions
as $$
declare
  v_uid   text := auth.uid()::text;
  v_yo    text[];
  v_mis   text[];
  v_ids   text[];
  v_noms  text[];
  v_lider boolean;
  e       public.estudios%rowtype;
  n       text;
begin
  select * into e from public.estudios where id::text = p_estudio;
  if not found then return false; end if;

  -- identificadores del que llama: su usuario y su(s) ficha(s) de empleado (por usuario_id o por correo)
  select coalesce(array_agg(distinct k), array[]::text[]) into v_yo from (
    select v_uid as k
    union
    select emp.id::text from public.jd_empleados emp where emp.usuario_id::text = v_uid
    union
    select emp.id::text from public.jd_empleados emp
     where emp.email is not null and lower(emp.email) in (
       select lower(u.email) from public.jd_usuarios u where u.id = auth.uid() and u.email is not null)
  ) t;

  -- identificadores de ejecutivo guardados en el estudio
  v_ids := array(
    select trim(x) from unnest(array[
      e.ejecutivo_id::text, e.datos_extra->>'ejecutivo_id',
      e.datos_extra->>'ejecutivoGEId', e.datos_extra->>'ejecutivoComercialId']) x
     where x is not null and trim(x) <> '');

  -- 1) asignación directa por identificador
  if v_ids && v_yo then return true; end if;

  -- 2) el ejecutivo que registró el estudio (su solicitud de inscripción)
  if exists (
    select 1 from public.jd_solicitudes_exec so
     where so.ejecutivo_id::text = v_uid
       and so.tipo = 'onboarding_estudio'
       and (so.datos_extra->>'entidad_id' = p_estudio
            or position(p_estudio in coalesce(so.descripcion, '') || ' ' || coalesce(so.notas, '')) > 0)
  ) then return true; end if;

  -- 3) registros antiguos sin identificador: se reconoce por el nombre del ejecutivo
  --    (misma regla que "Mi Base de Datos" en pantalla)
  if cardinality(v_ids) = 0 then
    v_noms := array(
      select lower(trim(x)) from unnest(array[
        e.datos_extra->>'ejecutivoComercial', e.datos_extra->>'ejecutivoComercialGE',
        e.datos_extra->>'ejecutivo']) x
       where x is not null and trim(x) <> '');

    v_lider := 'mtu-grupojyd' = any(v_yo);   -- Ejecutivo Líder Grupo J&D

    if v_lider then
      if cardinality(v_noms) = 0 then return true; end if;     -- estudio sin ejecutivo asignado
      foreach n in array v_noms loop
        if n like 'grupo j%' or n in ('j y u', 'jyu', 'grupo empresarial j&d') then return true; end if;
      end loop;
    end if;

    select coalesce(array_agg(lower(trim(x))), array[]::text[]) into v_mis from (
      select emp.nombre as x from public.jd_empleados emp where emp.id::text = any(v_yo)
      union
      select u.nombre from public.jd_usuarios u where u.id = auth.uid()
    ) q where x is not null;
    foreach n in array v_noms loop
      if n = any(v_mis) then return true; end if;
    end loop;
  end if;

  return false;
end $$;

create or replace function public.jd_ejecutivo_portal_estudio(p_estudio text)
returns table(id uuid, nombre text, email text, estado text, rol text, documento text)
language plpgsql
security definer
set search_path = public, auth, extensions
as $$
begin
  if not exists (
    select 1 from public.jd_usuarios c
     where c.id = auth.uid() and c.estado = 'activo' and c.rol in ('ejecutivo', 'super_admin', 'gerencia')
  ) then
    raise exception 'NO_AUTORIZADO (rol o estado del usuario que llama)';
  end if;

  if not exists (
    select 1 from public.jd_usuarios c
     where c.id = auth.uid() and c.rol in ('super_admin', 'gerencia')
  ) and not public.jd_es_ejecutivo_de_estudio(p_estudio) then
    raise exception 'NO_AUTORIZADO (estudio no asignado al ejecutivo)';
  end if;

  return query
    select u.id::uuid, u.nombre::text, u.email::text, u.estado::text, u.rol::text,
           (u.permisos->>'documento')::text
      from public.jd_usuarios u
     where u.rol not in ('super_admin', 'gerencia', 'admin', 'ejecutivo')
       and (u.permisos->>'entidad_id' = p_estudio
         or u.permisos->>'ref_id' = p_estudio
         or u.permisos->>'perfil_ref' = p_estudio);
end $$;

create or replace function public.jd_es_ejecutivo_de_modelo(p_modelo text)
returns boolean
language plpgsql
stable
security definer
set search_path = public, auth, extensions
as $$
declare
  v_uid   text := auth.uid()::text;
  v_yo    text[];
  v_mis   text[];
  v_ids   text[];
  v_noms  text[];
  v_lider boolean;
  e       public.modelos%rowtype;
  n       text;
begin
  select * into e from public.modelos where id::text = p_modelo;
  if not found then return false; end if;

  -- identificadores del que llama: su usuario y su(s) ficha(s) de empleado (por usuario_id o por correo)
  select coalesce(array_agg(distinct k), array[]::text[]) into v_yo from (
    select v_uid as k
    union
    select emp.id::text from public.jd_empleados emp where emp.usuario_id::text = v_uid
    union
    select emp.id::text from public.jd_empleados emp
     where emp.email is not null and lower(emp.email) in (
       select lower(u.email) from public.jd_usuarios u where u.id = auth.uid() and u.email is not null)
  ) t;

  -- identificadores de ejecutivo guardados en el modelo
  v_ids := array(
    select trim(x) from unnest(array[
      e.ejecutivo_id::text, e.datos_extra->>'ejecutivo_id',
      e.datos_extra->>'ejecutivoGEId', e.datos_extra->>'ejecutivoComercialId']) x
     where x is not null and trim(x) <> '');

  -- 1) asignación directa por identificador
  if v_ids && v_yo then return true; end if;

  -- 2) el ejecutivo que registró el modelo (su solicitud de inscripción)
  if exists (
    select 1 from public.jd_solicitudes_exec so
     where so.ejecutivo_id::text = v_uid
       and so.tipo like 'onboarding%'
       and (so.datos_extra->>'entidad_id' = p_modelo
            or position(p_modelo in coalesce(so.descripcion, '') || ' ' || coalesce(so.notas, '')) > 0)
  ) then return true; end if;

  -- 3) registros antiguos sin identificador: se reconoce por el nombre del ejecutivo
  --    (misma regla que "Mi Base de Datos" en pantalla)
  if cardinality(v_ids) = 0 then
    v_noms := array(
      select lower(trim(x)) from unnest(array[
        e.datos_extra->>'ejecutivoComercial', e.datos_extra->>'ejecutivoComercialGE',
        e.datos_extra->>'ejecutivo']) x
       where x is not null and trim(x) <> '');

    v_lider := 'mtu-grupojyd' = any(v_yo);   -- Ejecutivo Líder Grupo J&D

    if v_lider then
      if cardinality(v_noms) = 0 then return true; end if;     -- estudio sin ejecutivo asignado
      foreach n in array v_noms loop
        if n like 'grupo j%' or n in ('j y u', 'jyu', 'grupo empresarial j&d') then return true; end if;
      end loop;
    end if;

    select coalesce(array_agg(lower(trim(x))), array[]::text[]) into v_mis from (
      select emp.nombre as x from public.jd_empleados emp where emp.id::text = any(v_yo)
      union
      select u.nombre from public.jd_usuarios u where u.id = auth.uid()
    ) q where x is not null;
    foreach n in array v_noms loop
      if n = any(v_mis) then return true; end if;
    end loop;
  end if;

  return false;
end $$;

create or replace function public.jd_ejecutivo_portal_modelo(p_modelo text)
returns table(id uuid, nombre text, email text, estado text, rol text, documento text)
language plpgsql
security definer
set search_path = public, auth, extensions
as $$
begin
  if not exists (
    select 1 from public.jd_usuarios c
     where c.id = auth.uid() and c.estado = 'activo' and c.rol in ('ejecutivo', 'super_admin', 'gerencia')
  ) then
    raise exception 'NO_AUTORIZADO (rol o estado del usuario que llama)';
  end if;

  if not exists (
    select 1 from public.jd_usuarios c
     where c.id = auth.uid() and c.rol in ('super_admin', 'gerencia')
  ) and not public.jd_es_ejecutivo_de_modelo(p_modelo) then
    raise exception 'NO_AUTORIZADO (modelo no asignado al ejecutivo)';
  end if;

  return query
    select u.id::uuid, u.nombre::text, u.email::text, u.estado::text, u.rol::text,
           (u.permisos->>'documento')::text
      from public.jd_usuarios u
     where u.rol not in ('super_admin', 'gerencia', 'admin', 'ejecutivo')
       and (u.permisos->>'entidad_id' = p_modelo
         or u.permisos->>'ref_id' = p_modelo
         or u.permisos->>'perfil_ref' = p_modelo);
end $$;

create or replace function public.jd_ejecutivo_reset_pin(p_user uuid, p_pin text)
returns void
language plpgsql
security definer
set search_path = public, auth, extensions
as $$
declare
  v_rol  text;
  v_perm jsonb;
  v_ent  text;
begin
  if not exists (
    select 1 from public.jd_usuarios c
     where c.id = auth.uid() and c.estado = 'activo' and c.rol in ('ejecutivo', 'super_admin', 'gerencia')
  ) then
    raise exception 'NO_AUTORIZADO (rol o estado del usuario que llama)';
  end if;

  if p_pin is null or p_pin !~ '^\d{4,6}$' then
    raise exception 'PIN_INVALIDO';
  end if;

  select u.rol, coalesce(u.permisos, '{}'::jsonb) into v_rol, v_perm
    from public.jd_usuarios u where u.id = p_user;
  if not found then
    raise exception 'USUARIO_NO_EXISTE';
  end if;

  if v_rol in ('super_admin', 'gerencia', 'admin', 'ejecutivo') then
    raise exception 'NO_AUTORIZADO (la cuenta destino es de administración)';
  end if;

  v_ent := coalesce(v_perm->>'entidad_id', v_perm->>'ref_id', v_perm->>'perfil_ref');

  if not exists (
    select 1 from public.jd_usuarios c
     where c.id = auth.uid() and c.rol in ('super_admin', 'gerencia')
  ) and not (public.jd_es_ejecutivo_de_estudio(v_ent) or public.jd_es_ejecutivo_de_modelo(v_ent)) then
    raise exception 'NO_AUTORIZADO (perfil no asignado al ejecutivo)';
  end if;

  update auth.users
     set encrypted_password = crypt('jdpin#' || p_pin || '#fx26', gen_salt('bf')),
         updated_at = now()
   where id = p_user;
  if not found then
    raise exception 'USUARIO_NO_EXISTE';
  end if;

  update public.jd_usuarios
     set permisos = v_perm || jsonb_build_object(
           'pin_temporal', true, 'pin_modo', true, 'pin_restablecido_en', now()::text)
   where id = p_user;

  begin
    delete from auth.sessions where user_id = p_user;
  exception when others then
    null;
  end;
end $$;

-- el ejecutivo ya NO puede crear portales: esa función (si existía) se elimina
drop function if exists public.jd_ejecutivo_crear_portal_estudio(uuid, text, text, text, text, boolean);

revoke all on function public.jd_es_ejecutivo_de_estudio(text) from public, anon;
revoke all on function public.jd_es_ejecutivo_de_modelo(text) from public, anon;
revoke all on function public.jd_ejecutivo_portal_estudio(text) from public, anon;
revoke all on function public.jd_ejecutivo_portal_modelo(text) from public, anon;
revoke all on function public.jd_ejecutivo_reset_pin(uuid, text) from public, anon;
grant execute on function public.jd_es_ejecutivo_de_estudio(text) to authenticated;
grant execute on function public.jd_es_ejecutivo_de_modelo(text) to authenticated;
grant execute on function public.jd_ejecutivo_portal_estudio(text) to authenticated;
grant execute on function public.jd_ejecutivo_portal_modelo(text) to authenticated;
grant execute on function public.jd_ejecutivo_reset_pin(uuid, text) to authenticated;

-- verificación: debe devolver cinco filas
select proname from pg_proc where proname in ('jd_es_ejecutivo_de_estudio', 'jd_es_ejecutivo_de_modelo', 'jd_ejecutivo_portal_estudio', 'jd_ejecutivo_portal_modelo', 'jd_ejecutivo_reset_pin');
