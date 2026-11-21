@extends('layouts.app')
@section('title', 'Orden de compra')
@section('main_class', 'page ancha')
@section('content')
@php($estados = \App\Http\Controllers\Pedidos\OrdenCompraController::ESTADOS)
<h1>Orden de compra {{ $oc->NUMERO }} <span class="info">(Nº interno {{ $oc->{'NRO-INT'} }})</span></h1>

<section class="panel">
    <div class="resumen">
        <div><span>Cliente</span><strong>{{ $oc->CLIENTE_NOMBRE }}</strong></div>
        <div><span>Fecha</span><strong>{{ \Illuminate\Support\Carbon::parse($oc->FECHA)->format('d/m/Y') }}</strong></div>
        <div><span>Entrega</span><strong>{{ $oc->{'FEC-ENT'} ? \Illuminate\Support\Carbon::parse($oc->{'FEC-ENT'})->format('d/m/Y') : '—' }}</strong></div>
        <div><span>Condición de pago</span><strong>{{ $oc->FORMA_PAGO_NOMBRE }}</strong></div>
        <div><span>Importe</span><strong>$ {{ number_format((float) $oc->{'IMP-TOTAL'}, 2, ',', '.') }}</strong></div>
        <div><span>Estado</span><strong>{{ $estados[$oc->ESTADO] ?? $oc->ESTADO }}</strong></div>
        @if ($oc->Nro_Cotizacion)<div><span>Cotización</span><strong>{{ $oc->Nro_Cotizacion }}/{{ $oc->Version_Cotizacion }}</strong></div>@endif
    </div>
</section>

<section class="panel scroll">
    <h2>Artículos</h2>
    <table>
        <thead><tr><th>Artículo</th><th>Destino</th><th>Entrega</th><th class="num">Pedido</th><th class="num">Entregado</th><th class="num">Pendiente</th><th class="num">Precio</th><th class="num">Total</th></tr></thead>
        <tbody>
        @foreach ($renglones as $r)
            <tr><td><strong>{{ $r->IDENTIFICACION }}</strong> <span class="info">{{ $r->DESCRIPCION }}</span></td><td>{{ $r->DESTINO_NOMBRE }}</td>
                <td>{{ $r->{'FEC-VTO'} ? \Illuminate\Support\Carbon::parse($r->{'FEC-VTO'})->format('d/m/Y') : '' }}</td>
                <td class="num">{{ $r->CANTIDAD }}</td><td class="num">{{ $r->{'CANT-ENT'} }}</td>
                <td class="num {{ $r->CANTIDAD - $r->{'CANT-ENT'} > 0 ? 'tag-err' : '' }}">{{ $r->CANTIDAD - $r->{'CANT-ENT'} }}</td>
                <td class="num">{{ number_format((float) $r->{'IMP-UNIT'}, 2, ',', '.') }}</td><td class="num">{{ number_format((float) $r->{'IMP-TOTAL'}, 2, ',', '.') }}</td></tr>
        @endforeach
        </tbody>
    </table>
</section>

<section class="panel scroll">
    <h2>Remitos</h2>
    <table>
        <thead><tr><th>Fecha</th><th class="num">Remito</th><th>Artículo</th><th class="num">Cantidad</th><th class="num">Devuelto</th></tr></thead>
        <tbody>
        @forelse ($remitos as $r)
            <tr><td>{{ \Illuminate\Support\Carbon::parse($r->FECHA)->format('d/m/Y') }}</td><td class="num">{{ $r->NUMERO ?: $r->{'NRO-INT'} }}</td><td>{{ $r->IDENTIFICACION }}</td>
                <td class="num">{{ 0 + $r->CANTIDAD }}</td><td class="num">{{ $r->Cant_devuelta ? 0 + $r->Cant_devuelta : '' }}</td></tr>
        @empty
            <tr><td colspan="5" class="info">Sin entregas.</td></tr>
        @endforelse
        </tbody>
    </table>
</section>
<div class="actions"><a class="btn sec" href="{{ url()->previous() }}">Volver</a></div>
@endsection
