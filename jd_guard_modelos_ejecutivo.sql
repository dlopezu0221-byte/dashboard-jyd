-- ============================================================================
-- Ejecutivo comercial: SIEMPRE puede editar modelos (incluido inactivar/reactivar).
-- NUNCA puede eliminar. El monitor queda exactamente como está hoy.
--
-- Cómo funciona: no reemplaza el candado; le agrega UNA línea al inicio de
-- public.modelos_guard_staff(): si quien edita es un ejecutivo activo y la
-- operación NO es DELETE, deja pasar. Todo lo demás (monitor, borrado) sigue
-- exactamente igual que antes.
--
-- Ejecutar completo en Supabase > SQL Editor. Es repetible (si ya está aplicado,
-- no hace nada) y se revierte con jd_guard_modelos_ejecutivo_revertir.sql.
-- ============================================================================

do $do$
declare
  d   text;
  pos int;
begin
  d := pg_get_functiondef('public.modelos_guard_staff'::regproc);

  if position('jd: ejecutivo siempre permitido' in d) > 0 then
    raise notice 'Ya estaba aplicado: no se cambió nada.';
    return;
  end if;

  pos := position('begin' in d);
  if pos = 0 or pos < position('declare' in d) then
    raise exception 'No se encontró el inicio del cuerpo de la función. No se cambió nada.';
  end if;

  d := substr(d, 1, pos + 4)
    || E'\n  -- jd: ejecutivo siempre permitido'
    || E'\n  if TG_OP <> ''DELETE'' and exists (select 1 from public.jd_usuarios u where u.id = auth.uid() and u.rol = ''ejecutivo'' and lower(coalesce(u.estado,''activo'')) = ''activo'') then return NEW; end if;'
    || substr(d, pos + 5);

  execute d;
  raise notice 'Aplicado: el ejecutivo ya puede editar modelos (sin eliminar).';
end
$do$;

-- Verificación: debe devolver 2 filas (el comentario y la línea agregada)
select n, linea
from regexp_split_to_table(pg_get_functiondef('public.modelos_guard_staff'::regproc), E'\n') with ordinality as t(linea, n)
where linea like '%jd: ejecutivo siempre permitido%' or linea like '%TG_OP <> ''DELETE''%'
order by n;
