-- PARTE 1: las tablas de tu droguería
create table productos (
  sku           text primary key,
  nombre        text not null,
  categoria     text,
  tipo          text not null check (tipo in ('Fórmula médica','Venta libre','Cosmético','Cuidado personal','Dispositivo médico','Suplemento')),
  precio_venta  numeric(12,0) not null check (precio_venta >= 0),
  costo         numeric(12,0) not null check (costo >= 0),
  stock         integer not null default 0,
  stock_minimo  integer not null default 5,
  lote          text,
  vence         date,
  proveedor     text
);

create table ventas (
  id               bigint generated always as identity primary key,
  fecha            date not null default current_date,
  pedido           text not null,
  sku              text not null references productos(sku),
  cantidad         integer not null check (cantidad > 0),
  precio_unitario  numeric(12,0) not null check (precio_unitario >= 0),
  total            numeric(14,0) generated always as (cantidad * precio_unitario) stored,
  canal            text not null default 'Mostrador' check (canal in ('Mostrador','WhatsApp','Domicilio'))
);

create table facturas_proveedor (
  id          bigint generated always as identity primary key,
  proveedor   text not null,
  numero      text not null,
  fecha       date not null,
  vence_pago  date not null,
  valor       numeric(14,0) not null check (valor > 0),
  estado      text not null default 'Pendiente' check (estado in ('Pendiente','Pagada')),
  pagada_el   date,
  unique (proveedor, numero)
);
