-- Informes semanales de seguridad (Safety HOC) · proyecto "OPT control"
-- Prefijo inf_: no toca tablas eval_ ni diapo_. Se puede ejecutar más de una vez sin problema.
create table if not exists public.inf_config(
  k text primary key,
  v jsonb not null,
  actualizado timestamptz not null default now()
);
create table if not exists public.inf_informes(
  id uuid primary key default gen_random_uuid(),
  tipo text not null default 'semanal' check (tipo in ('semanal','mensual')),
  anio int not null,
  periodo int not null,
  inicio date not null,
  fin date not null,
  corte date,
  archivos jsonb not null default '{}'::jsonb,
  kpis jsonb not null default '{}'::jsonb,
  resumen jsonb not null default '{}'::jsonb,
  creado timestamptz not null default now(),
  actualizado timestamptz not null default now(),
  unique(tipo,anio,periodo)
);
alter table public.inf_config enable row level security;
alter table public.inf_informes enable row level security;

create or replace function public.inf_check(p_pin text) returns void language plpgsql security definer set search_path to 'public' as $$
begin if not eval_pin_ok(p_pin) then raise exception 'PIN_INCORRECTO'; end if; end $$;

create or replace function public.inf_config_get(p_pin text) returns json language plpgsql security definer set search_path to 'public' as $$
begin perform inf_check(p_pin);
  return coalesce((select json_object_agg(k, v) from inf_config), '{}'::json);
end $$;

create or replace function public.inf_config_set(p_pin text, p_k text, p_v jsonb) returns void language plpgsql security definer set search_path to 'public' as $$
begin perform inf_check(p_pin);
  if p_k not in ('personasArea','empresaAlias','areaAlias','plazos') then raise exception 'CLAVE_NO_VALIDA'; end if;
  insert into inf_config(k,v,actualizado) values (p_k,p_v,now()) on conflict (k) do update set v=excluded.v, actualizado=now();
end $$;

create or replace function public.inf_guardar(p_pin text, p_inf jsonb) returns json language plpgsql security definer set search_path to 'public' as $$
declare r inf_informes;
begin perform inf_check(p_pin);
  insert into inf_informes(tipo,anio,periodo,inicio,fin,corte,archivos,kpis,resumen)
  values (coalesce(p_inf->>'tipo','semanal'),(p_inf->>'anio')::int,(p_inf->>'periodo')::int,(p_inf->>'inicio')::date,(p_inf->>'fin')::date,
          nullif(p_inf->>'corte','')::date,coalesce(p_inf->'archivos','{}'),coalesce(p_inf->'kpis','{}'),coalesce(p_inf->'resumen','{}'))
  on conflict (tipo,anio,periodo) do update set inicio=excluded.inicio, fin=excluded.fin, corte=excluded.corte, archivos=excluded.archivos,
     kpis=excluded.kpis, resumen=excluded.resumen, actualizado=now()
  returning * into r;
  return json_build_object('id',r.id,'actualizado',r.actualizado);
end $$;

create or replace function public.inf_listar(p_pin text, p_tipo text default 'semanal') returns json language plpgsql security definer set search_path to 'public' as $$
begin perform inf_check(p_pin);
  return coalesce((select json_agg(json_build_object('id',id,'tipo',tipo,'anio',anio,'periodo',periodo,'inicio',inicio,'fin',fin,'corte',corte,
     'archivos',archivos,'kpis',kpis,'creado',creado,'actualizado',actualizado) order by anio desc, periodo desc)
     from inf_informes where tipo=p_tipo), '[]'::json);
end $$;

create or replace function public.inf_detalle(p_pin text, p_id uuid) returns json language plpgsql security definer set search_path to 'public' as $$
begin perform inf_check(p_pin);
  return (select row_to_json(i) from inf_informes i where id=p_id);
end $$;

create or replace function public.inf_borrar(p_pin text, p_id uuid) returns void language plpgsql security definer set search_path to 'public' as $$
begin perform inf_check(p_pin); delete from inf_informes where id=p_id; end $$;

revoke all on function public.inf_check(text) from public, anon, authenticated;
revoke all on function public.inf_config_get(text), public.inf_config_set(text,text,jsonb), public.inf_guardar(text,jsonb),
  public.inf_listar(text,text), public.inf_detalle(text,uuid), public.inf_borrar(text,uuid) from public;
grant execute on function public.inf_config_get(text), public.inf_config_set(text,text,jsonb), public.inf_guardar(text,jsonb),
  public.inf_listar(text,text), public.inf_detalle(text,uuid), public.inf_borrar(text,uuid) to anon, authenticated;
