-- ============================================================
-- Crea los dos tipos de solicitud para aprobar registros:
--   onboarding_estudio  -> "Registro de estudio aliado"
--   onboarding_modelo   -> "Registro de modelo"
-- Los copia de la fila "otro" (misma estructura), sin responsables.
-- No modifica ni borra ninguno de los 11 tipos existentes.
-- Es seguro ejecutarlo varias veces: si el tipo ya existe, lo omite.
-- ============================================================
do $$
declare
  v_tabla constant text := 'jd_sol_tipos_config';
  v_name_col text;
  r record;
  c record;
  v_cols text;
  v_vals text;
begin
  select column_name into v_name_col
  from information_schema.columns
  where table_schema = 'public' and table_name = v_tabla
    and column_name in ('tipo_nombre', 'nombre')
  order by (column_name = 'tipo_nombre') desc
  limit 1;

  if v_name_col is null then
    raise exception 'No encontré la columna del nombre del tipo en %', v_tabla;
  end if;
  if not exists (select 1 from public.jd_sol_tipos_config where tipo_key = 'otro') then
    raise exception 'No existe la fila "otro" para usar como plantilla';
  end if;

  for r in
    select * from (values
      ('onboarding_estudio', 'Registro de estudio aliado'),
      ('onboarding_modelo',  'Registro de modelo')
    ) as v(k, n)
  loop
    if exists (select 1 from public.jd_sol_tipos_config where tipo_key = r.k) then
      raise notice 'Ya existe %, se omite', r.k;
      continue;
    end if;

    v_cols := ''; v_vals := '';
    for c in
      select column_name, column_default, is_identity, is_generated
      from information_schema.columns
      where table_schema = 'public' and table_name = v_tabla
      order by ordinal_position
    loop
      if c.column_name = 'tipo_key' then
        v_cols := v_cols || quote_ident(c.column_name) || ',';
        v_vals := v_vals || quote_literal(r.k) || ',';
      elsif c.column_name = v_name_col then
        v_cols := v_cols || quote_ident(c.column_name) || ',';
        v_vals := v_vals || quote_literal(r.n) || ',';
      elsif c.column_name like 'responsable%' then
        v_cols := v_cols || quote_ident(c.column_name) || ',';
        v_vals := v_vals || 'null,';
      elsif c.column_default is not null or c.is_identity = 'YES' or c.is_generated = 'ALWAYS' then
        null; -- lo asigna la base de datos (id, fechas, etc.)
      else
        v_cols := v_cols || quote_ident(c.column_name) || ',';
        v_vals := v_vals || format('(select %I from public.%I where tipo_key = ''otro'')', c.column_name, v_tabla) || ',';
      end if;
    end loop;

    execute format('insert into public.%I (%s) values (%s)',
                   v_tabla, rtrim(v_cols, ','), rtrim(v_vals, ','));
    raise notice 'Creado %', r.k;
  end loop;
end $$;

-- Verificación: debe devolver 2 filas
select tipo_key, tipo_nombre, responsable_nombre
from obtener_tipos_config()
where tipo_key in ('onboarding_estudio', 'onboarding_modelo')
order by tipo_key;
