-- PARTE 2: tu base trabaja sola

-- 1. Cada venta descuenta el stock automáticamente
create or replace function descontar_stock() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  update productos set stock = stock - new.cantidad where sku = new.sku;
  return new;
end $$;

create trigger venta_descuenta_stock
after insert on ventas
for each row execute function descontar_stock();

-- 2. Indicadores de los últimos 30 días
create view v_kpis_30d with (security_invoker = true) as
select
  coalesce(sum(v.total),0)                                        as ventas,
  count(distinct v.pedido)                                        as pedidos,
  round(coalesce(sum(v.total),0) / nullif(count(distinct v.pedido),0)) as ticket_promedio,
  coalesce(sum(v.cantidad),0)                                     as unidades,
  coalesce(sum(v.total - v.cantidad * p.costo),0)                 as margen_bruto,
  round(100.0 * coalesce(sum(v.total - v.cantidad * p.costo),0) / nullif(sum(v.total),0), 1) as margen_pct
from ventas v join productos p on p.sku = v.sku
where v.fecha > current_date - 30;

create view v_ventas_dia with (security_invoker = true) as
select fecha, sum(total) as ventas, count(distinct pedido) as pedidos
from ventas where fecha > current_date - 30
group by fecha order by fecha;

create view v_top_productos with (security_invoker = true) as
select p.nombre, sum(v.cantidad) as unidades, sum(v.total) as ventas
from ventas v join productos p on p.sku = v.sku
where v.fecha > current_date - 30
group by p.nombre order by ventas desc limit 10;

create view v_ventas_canal with (security_invoker = true) as
select canal, sum(total) as ventas, count(distinct pedido) as pedidos
from ventas where fecha > current_date - 30
group by canal order by ventas desc;

-- 3. Alertas de inventario y pedido sugerido para 15 días
create view v_alertas_inventario with (security_invoker = true) as
with rot as (
  select sku, sum(cantidad) / 30.0 as diaria
  from ventas where fecha > current_date - 30 group by sku
)
select p.sku, p.nombre, p.proveedor, p.stock, p.stock_minimo, p.lote, p.vence,
  case
    when p.vence is not null and p.vence < current_date then 'Vencido'
    when p.vence is not null and p.vence <= current_date + 60 then 'Vence pronto'
    when p.stock <= p.stock_minimo then 'Bajo mínimo'
    else 'OK'
  end as alerta,
  greatest(ceil(coalesce(r.diaria,0) * 15) - p.stock, 0)::int as sugerido_15_dias,
  p.stock * p.costo as valor_inventario
from productos p left join rot r on r.sku = p.sku;

-- 4. Facturas de proveedores con su estado del día
create view v_facturas with (security_invoker = true) as
select f.*,
  case
    when f.estado = 'Pagada' then 'Pagada'
    when f.vence_pago < current_date then 'Vencida'
    when f.vence_pago <= current_date + 7 then 'Vence esta semana'
    else 'Al día'
  end as situacion,
  f.vence_pago - current_date as dias_para_vencer
from facturas_proveedor f;

-- 5. Seguridad: solo usuarios con sesión iniciada leen y escriben
alter table productos          enable row level security;
alter table ventas             enable row level security;
alter table facturas_proveedor enable row level security;

create policy "equipo de la droguería" on productos          for all to authenticated using (true) with check (true);
create policy "equipo de la droguería" on ventas             for all to authenticated using (true) with check (true);
create policy "equipo de la droguería" on facturas_proveedor for all to authenticated using (true) with check (true);
