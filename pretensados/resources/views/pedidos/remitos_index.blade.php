@extends('layouts.app')
@section('title', 'Remitos')
@section('main_class', 'page ancha')
@section('content')
@php
    $u = auth()->user();
    $titulos = ['remitos' => 'Remitos', 'consulta' => 'Consulta de remitos', 'estado' => 'Remitos – cambio de estado'];
    $rutaLista = ['remitos' => 'ped-remitos.index', 'consulta' => 'ped-con-remitos.index', 'estado' => 'ped-remitos-estado.index'][$modo];
    $modifica = $modo === 'remitos' && $u->puedeModificar('ped-remitos');
    $cambiaEstado = $modo === 'estado' && $u->puedeModificar('ped-remitos-estado');
@endphp
<h1>{{ $titulos[$modo] }}</h1>
@if ($errors->any()) <div class="alert err" role="alert">{{ $errors->first() }}</div> @endif

<section class="panel">
    <form method="GET" class="grid" style="align-items:end">
        <div><label for="nro">Nº de remito o interno</label><input id="nro" type="number" name="nro" value="{{ request('nro') }}"></div>
        <div><label for="cliente">Cliente</label>
            <select id="cliente" name="cliente"><option value="">Todos</option>
                @foreach ($clientes as $cod => $rs)<option value="{{ $cod }}" @selected(request('cliente') == $cod)>{{ $rs }}</option>@endforeach
            </select></div>
        <div><label for="estado">Estado</label>
            <select id="estado" name="estado"><option value="">Todos</option>
                <option value="P" @selected(request('estado') === 'P')>Pendientes de facturar</option>
                <option value="F" @selected(request('estado') === 'F')>Facturados</option>
                <option value="NF" @selected(request('estado') === 'NF')>No facturables</option>
            </select></div>
        <div><label for="desde">Desde</label><input id="desde" type="date" name="desde" value="{{ request('desde') }}"></div>
        <div><label for="hasta">Hasta</label><input id="hasta" type="date" name="hasta" value="{{ request('hasta') }}"></div>
        <div class="actions"><button class="btn">Buscar</button><a class="btn sec" href="{{ route($rutaLista) }}">Limpiar</a>
            @if ($modifica)<a class="btn" href="{{ route('ped-remitos.create') }}">Nuevo remito</a>@endif</div>
    </form>
</section>

<section class="panel scroll">
    <table>
        <thead><tr><th class="num">Nº int.</th><th class="num">Remito</th><th>Fecha</th><th>Cliente</th><th class="num">Importe</th><th>Estado</th><th>{{ $modo === 'estado' ? 'Facturable' : '' }}</th></tr></thead>
        <tbody>
        @forelse ($remitos as $r)
            @php($nro = $r->{'NRO-INT'})
            <tr>
                <td class="num">{{ $nro }}</td>
                <td class="num"><strong>{{ $r->NUMERO ?: '—' }}</strong></td>
                <td>{{ $r->FECHA ? \Illuminate\Support\Carbon::parse($r->FECHA)->format('d/m/Y') : '' }}</td>
                <td>{{ $r->CLIENTE_NOMBRE }}</td>
                <td class="num">{{ number_format((float) $r->{'IMP-TOTAL'}, 2, ',', '.') }}</td>
                <td>@if ($r->ESTADO === 'F')<span class="badge adm">Facturado</span>@elseif ($r->{'NO-FACTURAR'} === 'V')<span class="badge off">No se factura</span>@else<span class="badge est-pd">Pendiente</span>@endif</td>
                <td class="iconos">
                    @if ($modo === 'estado')
                        @if ($cambiaEstado && $r->ESTADO !== 'F')
                            <form method="POST" action="{{ route('ped-remitos-estado.update', $nro) }}">@csrf @method('PUT')
                                <input type="hidden" name="no_facturar" value="{{ $r->{'NO-FACTURAR'} === 'V' ? 'F' : 'V' }}">
                                <button class="btn chico sec">{{ $r->{'NO-FACTURAR'} === 'V' ? 'Marcar facturable' : 'Marcar NO facturable' }}</button></form>
                        @endif
                    @else
                        @include('layouts._ico-abrir', ['href' => $modo === 'consulta' ? route('ped-con-remitos.show', $nro) : route('ped-remitos.edit', $nro), 'modifica' => $modifica && $r->ESTADO !== 'F', 'que' => "remito {$nro}"])
                        @if ($modo === 'remitos')
                            <a class="ico-btn" target="_blank" href="{{ route('ped-remitos.print', $nro) }}" title="Imprimir remito {{ $nro }}" aria-label="Imprimir remito {{ $nro }}">
                                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M6 9V2h12v7"/><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect x="6" y="14" width="12" height="8"/></svg></a>
                        @endif
                    @endif
                </td>
            </tr>
        @empty
            <tr><td colspan="7" class="info">No hay remitos para esa búsqueda.</td></tr>
        @endforelse
        </tbody>
    </table>
</section>
{{ $remitos->links('vendor.pagination.brand') }}
@endsection
