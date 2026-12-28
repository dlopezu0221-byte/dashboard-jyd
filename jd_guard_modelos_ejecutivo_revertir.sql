-- Revierte jd_guard_modelos_ejecutivo.sql: quita la línea agregada al candado.
do $do$
declare
  d text; a int; p int; tok text := 'return NEW; end if;'; e int;
begin
  d := pg_get_functiondef('public.modelos_guard_staff'::regproc);
  a := position(E'\n  -- jd: ejecutivo siempre permitido' in d);
  if a = 0 then raise notice 'No estaba aplicado: no se cambió nada.'; return; end if;
  p := position(tok in substr(d, a));
  e := a + p - 1 + length(tok) - 1;
  d := substr(d, 1, a - 1) || substr(d, e + 1);
  execute d;
  raise notice 'Revertido.';
end
$do$;
