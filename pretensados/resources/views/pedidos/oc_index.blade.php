@extends('layouts.app')
@section('title', 'Órdenes de compra')
@section('main_class', 'page ancha')
@section('content')
@php
    $u = auth()->user();
    $modifica = ! $consulta && $u->puedeModificar('ped-oc');
    $ruta = $consulta ? 'ped-con-oc' : 'ped-oc';
    $estados = \App\Http\Controllers\Pedidos\OrdenCompraController::ESTADOS;
@endphp
<h1>{{ $consulta ? 'Consulta de órdenes de compra' : 'Órdenes de compra de clientes' }}</h1>
@if ($errors->any()) <div class="alert err" role="alert">{{ $errors->first() }}</div> @endif

<section class="panel">
    <form method="GET" class="grid" style="align-items:end">
        <div><label for="q">Nº OC cliente, Nº interno o cotización</label><input id="q" name="q" value="{{ request('q') }}"></div>
        <div><label for="cliente">Cliente</label>
            <select id="cliente" name="cliente"><option value="">Todos</option>
                @foreach ($clientes as $cod => $rs)<option value="{{ $cod }}" @selected(request('cliente') == $cod)>{{ $rs }}</option>@endforeach
            </select></div>
        <div><label for="estado">Estado</label>
            <select id="estado" name="estado"><option value="">Todos</option>
                @foreach ($estados as $k => $e)<option value="{{ $k }}" @selected(request('estado') === $k)>{{ $e }}</option>@endforeach
            </select></div>
        <div><label for="desde">Desde</label><input id="desde" type="date" name="desde" value="{{ request('desde') }}"></div>
        <div><label for="hasta">Hasta</label><input id="hasta" type="date" name="hasta" value="{{ request('hasta') }}"></div>
        <div class="actions">
            <button class="btn">Buscar</button>
            <a class="btn sec" href="{{ route($ruta . '.index') }}">Limpiar</a>
            @if ($modifica)<a class="btn" href="{{ route('ped-oc.create') }}">Nueva OC</a>@endif
        </div>
    </form>
    @if ($modifica)<p class="info" style="margin:.6rem 0 0">Para generar una OC desde una cotización, abrí la cotización y tocá «Generar orden de compra».</p>@endif
</section>

<section class="panel scroll">
    <table>
        <thead><tr><th class="num">Nº int.</th><th>Nº OC cliente</th><th>Fecha</th><th>Cliente</th><th>Entrega</th><th class="num">Importe</th><th>Estado</th><th>Cotización</th><th><span class="sr-only">Acciones</span></th></tr></thead>
        <tbody>
        @forelse ($ocs as $o)
            @php($nro = $o->{'NRO-INT'})
            <tr>
                <td class="num">{{ $nro }}</td>
                <td><strong>{{ $o->NUMERO }}</strong></td>
                <td>{{ $o->FECHA ? \Illuminate\Support\Carbon::parse($o->FECHA)->format('d/m/Y') : '' }}</td>
                <td>{{ $o->CLIENTE_NOMBRE }}</td>
                <td>{{ $o->{'FEC-ENT'} ? \Illuminate\Support\Carbon::parse($o->{'FEC-ENT'})->format('d/m/Y') : '' }}</td>
                <td class="num">{{ number_format((float) $o->{'IMP-TOTAL'}, 2, ',', '.') }}</td>
                <td><span class="badge {{ $o->ESTADO === 'ET' ? 'adm' : ($o->ESTADO === 'EP' ? 'est-ap' : 'est-pd') }}">{{ $estados[$o->ESTADO] ?? $o->ESTADO }}</span></td>
                <td>@if ($o->Nro_Cotizacion)
                        @if ($u->puedeVer('cotizaciones'))<a href="{{ route('cotizaciones.edit', [$o->Nro_Cotizacion, $o->Version_Cotizacion]) }}">{{ $o->Nro_Cotizacion }}/{{ $o->Version_Cotizacion }}</a>
                        @else {{ $o->Nro_Cotizacion }}/{{ $o->Version_Cotizacion }} @endif
                    @endif</td>
                <td class="iconos">
                    @include('layouts._ico-abrir', ['href' => $consulta ? route('ped-con-oc.show', $nro) : route('ped-oc.edit', $nro), 'modifica' => $modifica, 'que' => "OC {$o->NUMERO}"])
                </td>
            </tr>
        @empty
            <tr><td colspan="9" class="info">No hay órdenes de compra para esa búsqueda.</td></tr>
        @endforelse
        </tbody>
    </table>
</section>
{{ $ocs->links('vendor.pagination.brand') }}
@endsection
