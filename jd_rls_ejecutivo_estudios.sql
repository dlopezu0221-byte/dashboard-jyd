-- =====================================================================
--  GRUPO J&D · Permitir que el Ejecutivo Comercial corrija los datos de SUS estudios
--  Ejecutar UNA vez en Supabase → SQL Editor → New query → Run.
--  Requiere haber ejecutado antes jd_pin_ejecutivo.sql (usa jd_es_ejecutivo_de_estudio).
--  Es seguro volver a ejecutarlo. No borra ni modifica datos existentes.
--
--  1) Política de UPDATE: un usuario con rol 'ejecutivo' puede actualizar SOLO los
--     estudios que tiene asignados (o que él mismo registró). Las demás políticas
--     existentes no se tocan.
--  2) Elimina el trigger de protección anterior: el ejecutivo ya puede editar todos
--     los datos de sus estudios (nombre, estado, información corporativa y bancaria).
--     Super Admin y Gerencia no tienen restricción.
--
--  Reversión:
--    drop policy if exists ejecutivo_actualiza_sus_estudios on public.estudios;
-- =====================================================================

drop policy if exists ejecutivo_actualiza_sus_estudios on public.estudios;
create policy ejecutivo_actualiza_sus_estudios
  on public.estudios
  for update
  to authenticated
  using (
    exists (select 1 from public.jd_usuarios c
             where c.id = auth.uid() and c.estado = 'activo' and c.rol = 'ejecutivo')
    and public.jd_es_ejecutivo_de_estudio(id::text)
  )
  with check (
    exists (select 1 from public.jd_usuarios c
             where c.id = auth.uid() and c.estado = 'activo' and c.rol = 'ejecutivo')
    and public.jd_es_ejecutivo_de_estudio(id::text)
  );

-- El ejecutivo puede editar TODA la información de sus estudios: se elimina la protección anterior
drop trigger if exists trg_proteger_estudio_ejecutivo on public.estudios;
drop function if exists public.jd_proteger_estudio_ejecutivo();

-- verificación: debe devolver 1 fila (la política); el trigger ya no existe
select 'politica' as tipo, policyname as nombre from pg_policies
 where tablename = 'estudios' and policyname = 'ejecutivo_actualiza_sus_estudios';
