-- Informes de Seguridad · informe MENSUAL (Pallancata / Selene) · proyecto "OPT control"
-- Solo crea u actualiza objetos con prefijo inf_. No toca tablas eval_ ni diapo_. Se puede ejecutar más de una vez.
-- Requiere supabase/informes.sql (inf_config, inf_informes, inf_check).

create table if not exists public.inf_mensual(
  id uuid primary key default gen_random_uuid(),
  unidad text not null check (unidad in ('PALLANCATA','SELENE')),
  anio int not null,
  mes int not null check (mes between 1 and 12),
  datos jsonb not null default '{}'::jsonb,
  creado timestamptz not null default now(),
  actualizado timestamptz not null default now(),
  unique(unidad, anio, mes)
);
alter table public.inf_mensual enable row level security;

-- claves de configuración permitidas (se agregan las del mensual)
create or replace function public.inf_config_set(p_pin text, p_k text, p_v jsonb) returns void language plpgsql security definer set search_path to 'public' as $$
begin perform inf_check(p_pin);
  if p_k not in ('personasArea','empresaAlias','areaAlias','plazos','cortos','mensual') then raise exception 'CLAVE_NO_VALIDA'; end if;
  insert into inf_config(k,v,actualizado) values (p_k,p_v,now()) on conflict (k) do update set v=excluded.v, actualizado=now();
end $$;

create or replace function public.inf_mensual_guardar(p_pin text, p_d jsonb) returns json language plpgsql security definer set search_path to 'public' as $$
declare r inf_mensual;
begin perform inf_check(p_pin);
  insert into inf_mensual(unidad,anio,mes,datos)
  values (p_d->>'unidad',(p_d->>'anio')::int,(p_d->>'mes')::int,coalesce(p_d->'datos','{}'))
  on conflict (unidad,anio,mes) do update set datos=excluded.datos, actualizado=now()
  returning * into r;
  return json_build_object('id',r.id,'actualizado',r.actualizado);
end $$;

create or replace function public.inf_mensual_listar(p_pin text, p_unidad text default null) returns json language plpgsql security definer set search_path to 'public' as $$
begin perform inf_check(p_pin);
  return coalesce((select json_agg(json_build_object('id',id,'unidad',unidad,'anio',anio,'mes',mes,
     'resumen',datos->'resumen','creado',creado,'actualizado',actualizado) order by anio desc, mes desc, unidad)
     from inf_mensual where p_unidad is null or unidad=p_unidad), '[]'::json);
end $$;

create or replace function public.inf_mensual_detalle(p_pin text, p_unidad text, p_anio int, p_mes int) returns json language plpgsql security definer set search_path to 'public' as $$
begin perform inf_check(p_pin);
  return (select row_to_json(m) from inf_mensual m where unidad=p_unidad and anio=p_anio and mes=p_mes);
end $$;

create or replace function public.inf_mensual_borrar(p_pin text, p_id uuid) returns void language plpgsql security definer set search_path to 'public' as $$
begin perform inf_check(p_pin); delete from inf_mensual where id=p_id; end $$;

revoke all on function public.inf_mensual_guardar(text,jsonb), public.inf_mensual_listar(text,text), public.inf_mensual_detalle(text,text,int,int), public.inf_mensual_borrar(text,uuid), public.inf_config_set(text,text,jsonb) from public;
grant execute on function public.inf_mensual_guardar(text,jsonb), public.inf_mensual_listar(text,text), public.inf_mensual_detalle(text,text,int,int), public.inf_mensual_borrar(text,uuid), public.inf_config_set(text,text,jsonb) to anon, authenticated;
