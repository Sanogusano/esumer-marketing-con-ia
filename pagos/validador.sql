-- VALIDADOR DE PAGOS · todo en una sola consulta

-- 1. Fecha y hora de Colombia
create or replace function hoy_col() returns date language sql stable as
$$ select (now() at time zone 'America/Bogota')::date $$;

-- 2. Tablas
create table equipo (
  telefono  text primary key,          -- con 57, solo números: 573001234567
  nombre    text not null
);

create table movimientos_banco (
  id              bigint generated always as identity primary key,
  creado          timestamptz not null default now(),
  fecha           date not null,
  hora            text,
  monto           numeric(14,0) not null check (monto > 0),
  banco           text,
  referencia      text,
  remitente       text,
  texto_original  text,
  usado           boolean not null default false
);

create table comprobantes (
  id             bigint generated always as identity primary key,
  creado         timestamptz not null default now(),
  telefono       text,
  monto          numeric(14,0),
  fecha          date,
  hora           text,
  banco          text,
  referencia     text,
  estado         text not null check (estado in ('Confirmado','Ya usado','Sospechoso','Ilegible','No autorizado')),
  movimiento_id  bigint references movimientos_banco(id),
  detalle        text
);
-- Una referencia solo puede confirmarse una vez
create unique index una_referencia_confirmada on comprobantes (lower(referencia))
  where estado = 'Confirmado' and referencia is not null and referencia <> '';

create table egresos (
  id        bigint generated always as identity primary key,
  creado    timestamptz not null default now(),
  fecha     date not null default hoy_col(),
  telefono  text,
  monto     numeric(14,0) not null check (monto > 0),
  concepto  text
);

-- 3. Ayudantes
create or replace function a_monto(t text) returns numeric language sql immutable as $$
  select nullif(regexp_replace(regexp_replace(trim(coalesce(t,'')), '[.,]\d{2}$', ''), '\D', '', 'g'), '')::numeric
$$;
create or replace function pesos(n numeric) returns text language sql immutable as $$
  select '$' || replace(to_char(coalesce(n,0), 'FM999G999G999G999'), ',', '.')
$$;
create or replace function solo_numeros(t text) returns text language sql immutable as $$
  select regexp_replace(coalesce(t,''), '\D', '', 'g')
$$;

-- 4. Registrar un movimiento del banco (lo llama Make con lo que Gemini leyó del SMS o correo)
create or replace function registrar_movimiento(datos jsonb, texto text default null)
returns jsonb language plpgsql security definer set search_path = public as $$
declare v_monto numeric := a_monto(datos->>'monto'); v_id bigint; v_msg text;
begin
  if v_monto is null or v_monto <= 0 then
    v_msg := 'No encontré un monto en ese mensaje del banco. No se registró nada.';
    return jsonb_build_object('estado','Sin monto','mensaje',v_msg,'mensaje_json',to_jsonb(v_msg)::text);
  end if;
  insert into movimientos_banco(fecha,hora,monto,banco,referencia,remitente,texto_original)
  values (coalesce(nullif(datos->>'fecha','')::date, hoy_col()), nullif(datos->>'hora',''), v_monto,
          nullif(datos->>'banco',''), nullif(trim(datos->>'referencia'),''), nullif(datos->>'remitente',''), texto)
  returning id into v_id;
  v_msg := 'Movimiento registrado: ' || pesos(v_monto) || coalesce(' de ' || nullif(datos->>'remitente',''), '') || '.';
  return jsonb_build_object('estado','Registrado','id',v_id,'mensaje',v_msg,'mensaje_json',to_jsonb(v_msg)::text);
end $$;

-- 5. Validar un comprobante (lo llama Make con lo que Gemini leyó de la foto)
create or replace function validar_comprobante(datos jsonb, telefono text)
returns jsonb language plpgsql security definer set search_path = public as $$
declare
  v_tel   text := solo_numeros(telefono);
  v_monto numeric := a_monto(datos->>'monto');
  v_fecha date;
  v_ref   text := nullif(lower(trim(coalesce(datos->>'referencia',''))), '');
  v_prev  comprobantes%rowtype;
  v_mov   movimientos_banco%rowtype;
  v_estado text; v_msg text;
begin
  begin v_fecha := nullif(datos->>'fecha','')::date; exception when others then v_fecha := null; end;
  v_fecha := coalesce(v_fecha, hoy_col());

  if not exists (select 1 from equipo e where e.telefono = v_tel) then
    v_estado := 'No autorizado';
    v_msg := 'Este número no está autorizado para validar pagos.';
  elsif coalesce(datos->>'es_comprobante','true') = 'false' or v_monto is null then
    v_estado := 'Ilegible';
    v_msg := 'No pude leer un comprobante en esa imagen. Envía una foto clara y completa del comprobante.';
  else
    select * into v_prev from comprobantes c
      where v_ref is not null and lower(c.referencia) = v_ref and c.estado = 'Confirmado'
      order by c.id limit 1;
    if found then
      v_estado := 'Ya usado';
      v_msg := '⚠️ YA USADO. Este comprobante (ref. ' || v_prev.referencia || ') ya se validó el '
            || to_char(v_prev.creado at time zone 'America/Bogota', 'DD/MM "a las" HH12:MI am')
            || coalesce(' desde el número ' || v_prev.telefono, '') || '. No entregues el pedido.';
    else
      select * into v_mov from movimientos_banco m
        where not m.usado and m.monto = v_monto and m.fecha between v_fecha - 1 and v_fecha + 1
        order by (v_ref is not null and m.referencia is not null
                  and (lower(m.referencia) like '%' || right(v_ref,4) || '%' or v_ref like '%' || right(lower(m.referencia),4) || '%')) desc,
                 abs(m.fecha - v_fecha), m.id
        limit 1 for update skip locked;
      if found then
        update movimientos_banco set usado = true where id = v_mov.id;
        v_estado := 'Confirmado';
        v_msg := '✅ CONFIRMADO. Entraron ' || pesos(v_mov.monto) || ' el ' || to_char(v_mov.fecha,'DD/MM')
              || coalesce(' a las ' || v_mov.hora, '') || coalesce(' de ' || v_mov.remitente, '')
              || '. Puedes entregar el pedido.';
      else
        v_estado := 'Sospechoso';
        v_msg := '❌ NO HA ENTRADO. No hay ninguna transferencia de ' || pesos(v_monto) || ' del ' || to_char(v_fecha,'DD/MM')
              || ' en la cuenta. No entregues el pedido. Si el cliente insiste, espera 5 minutos y reenvía la foto.';
      end if;
    end if;
  end if;

  begin
    insert into comprobantes(telefono,monto,fecha,hora,banco,referencia,estado,movimiento_id,detalle)
    values (v_tel, v_monto, v_fecha, nullif(datos->>'hora',''), nullif(datos->>'banco',''),
            nullif(trim(datos->>'referencia'),''), v_estado, v_mov.id, v_msg);
  exception when unique_violation then
    v_estado := 'Ya usado';
    v_msg := '⚠️ YA USADO. Esa referencia acaba de validarse con otra foto. No entregues el pedido.';
    insert into comprobantes(telefono,monto,fecha,referencia,estado,detalle)
    values (v_tel, v_monto, v_fecha, datos->>'referencia', v_estado, v_msg);
  end;
  return jsonb_build_object('estado',v_estado,'mensaje',v_msg,'mensaje_json',to_jsonb(v_msg)::text);
end $$;

-- 6. Cierre de caja del día
create or replace function cierre_caja(p_fecha date default hoy_col())
returns jsonb language plpgsql security definer set search_path = public as $$
declare
  ing numeric; n_ok int; n_sos int; n_usado int; egr numeric; n_egr int; sin_comp numeric; n_sin int; det text; v_msg text;
begin
  select coalesce(sum(monto),0), count(*) into ing, n_ok from comprobantes
    where estado='Confirmado' and (creado at time zone 'America/Bogota')::date = p_fecha;
  select count(*) filter (where estado='Sospechoso'), count(*) filter (where estado='Ya usado') into n_sos, n_usado
    from comprobantes where (creado at time zone 'America/Bogota')::date = p_fecha;
  select coalesce(sum(monto),0), count(*) into egr, n_egr from egresos where fecha = p_fecha;
  select string_agg('• ' || pesos(monto) || ' ' || coalesce(concepto,''), E'\n' order by id) into det from egresos where fecha = p_fecha;
  select coalesce(sum(monto),0), count(*) into sin_comp, n_sin from movimientos_banco where fecha = p_fecha and not usado;
  v_msg := '🧾 CIERRE DE CAJA ' || to_char(p_fecha,'DD/MM/YYYY') || E'\n\n'
        || 'Ingresos validados: ' || pesos(ing) || ' (' || n_ok || ' transferencias)' || E'\n'
        || 'Egresos: ' || pesos(egr) || ' (' || n_egr || ')' || coalesce(E'\n' || det, '') || E'\n'
        || 'Neto: ' || pesos(ing - egr) || E'\n\n'
        || 'Alertas: ' || n_sos || ' sospechosos · ' || n_usado || ' reusados' || E'\n'
        || 'Entró al banco sin comprobante: ' || pesos(sin_comp) || ' (' || n_sin || ')';
  return jsonb_build_object('ingresos',ing,'egresos',egr,'neto',ing-egr,'mensaje',v_msg,'mensaje_json',to_jsonb(v_msg)::text);
end $$;

-- 7. Mensajes de texto del equipo: egresos, cierre o ayuda
create or replace function procesar_texto(texto text, telefono text)
returns jsonb language plpgsql security definer set search_path = public as $$
declare t text := lower(trim(coalesce(texto,''))); v_tel text := solo_numeros(telefono);
        v_monto numeric; v_conc text; v_msg text;
begin
  if not exists (select 1 from equipo e where e.telefono = v_tel) then
    v_msg := 'Este número no está autorizado.';
  elsif t like 'egreso%' then
    v_monto := a_monto(substring(t from '\d[\d.,]*'));
    v_conc := trim(regexp_replace(substring(texto from '(?i)egreso\s*\$?\s*[\d.,]+\s*(.*)$'), '\s+', ' ', 'g'));
    if v_monto is null then
      v_msg := 'Escribe el egreso así: egreso 25000 domicilio';
    else
      insert into egresos(telefono,monto,concepto) values (v_tel, v_monto, nullif(v_conc,''));
      v_msg := 'Egreso registrado: ' || pesos(v_monto) || coalesce(' · ' || nullif(v_conc,''), '') || '.';
    end if;
  elsif t like 'cierre%' then
    return cierre_caja();
  else
    v_msg := E'Hola 👋 Soy el validador de pagos.\n• Envía la FOTO del comprobante para validarlo.\n• Escribe: egreso 25000 domicilio\n• Escribe: cierre';
  end if;
  return jsonb_build_object('mensaje',v_msg,'mensaje_json',to_jsonb(v_msg)::text);
end $$;

-- 8. Seguridad
alter table equipo            enable row level security;
alter table movimientos_banco enable row level security;
alter table comprobantes      enable row level security;
alter table egresos           enable row level security;
create policy "panel" on equipo            for all to authenticated using (true) with check (true);
create policy "panel" on movimientos_banco for all to authenticated using (true) with check (true);
create policy "panel" on comprobantes      for select to authenticated using (true);
create policy "panel" on egresos           for all to authenticated using (true) with check (true);
revoke execute on function registrar_movimiento(jsonb,text), validar_comprobante(jsonb,text),
  cierre_caja(date), procesar_texto(text,text) from public, anon;
grant execute on function cierre_caja(date) to authenticated;
