@extends('layouts.app')
@section('title', 'Seguimiento de cotizaciones')
@section('main_class', 'page ancha')
@section('content')
@php($modifica = auth()->user()->puedeModificar('cot-seguimiento'))
<h1>Seguimiento de cotizaciones</h1>
@if ($errors->any()) <div class="alert err" role="alert">{{ $errors->first() }}</div> @endif

<section class="panel">
    <form method="GET" class="grid" style="align-items:end">
        <div><label for="nro">Nº de cotización</label><input id="nro" type="number" name="nro" value="{{ $f['nro'] ?? '' }}"></div>
        <div><label for="cliente">Cliente</label><input id="cliente" name="cliente" value="{{ $f['cliente'] ?? '' }}"></div>
        <div><label for="estado">Estado</label>
            <select id="estado" name="estado"><option value="">Todos</option>
                @foreach ($estados as $e)<option value="{{ $e->idStatus }}" @selected(($f['estado'] ?? '') === $e->idStatus)>{{ $e->estado }}</option>@endforeach
            </select></div>
        <div><label for="desde">Desde</label><input id="desde" type="date" name="desde" value="{{ $f['desde'] ?? '' }}"></div>
        <div class="actions"><button class="btn">Buscar</button><a class="btn sec" href="{{ route('cot-seguimiento.index', ['estado' => '']) }}">Ver todas</a></div>
    </form>
</section>

<section class="panel scroll">
    <table>
        <thead><tr><th>Nº/Ver.</th><th>Fecha</th><th>Cliente</th><th class="num">Total</th><th>Estado actual</th><th>{{ $modifica ? 'Nuevo estado' : '' }}</th></tr></thead>
        <tbody>
        @forelse ($cotizaciones as $c)
            @php($ref = "{$c->Nro_Cotizacion}/{$c->Version}")
            <tr>
                <td>@if (auth()->user()->puedeVer('cotizaciones'))<a href="{{ route('cotizaciones.edit', [$c->Nro_Cotizacion, $c->Version]) }}">{{ $ref }}</a>@else {{ $ref }} @endif</td>
                <td>{{ $c->Fecha?->format('d/m/Y') }}</td>
                <td>{{ $c->cliente?->razon_social }}</td>
                <td class="num">{{ number_format($c->Imp_Total, 2, ',', '.') }}</td>
                <td><span class="badge {{ \App\Models\CotizacionEstado::clase($c->IdStatus) }}">{{ $c->estado?->estado ?? $c->IdStatus }}</span></td>
                <td>@if ($modifica)
                    <form method="POST" action="{{ route('cot-seguimiento.update', [$c->Nro_Cotizacion, $c->Version]) }}" class="actions" style="flex-wrap:nowrap">
                        @csrf @method('PUT')
                        <select name="estado" aria-label="Nuevo estado de {{ $ref }}">
                            @foreach ($estados as $e)<option value="{{ $e->idStatus }}" @selected($c->IdStatus === $e->idStatus)>{{ $e->estado }}</option>@endforeach
                        </select>
                        <button class="btn chico">Cambiar</button>
                    </form>
                @endif</td>
            </tr>
        @empty
            <tr><td colspan="6" class="info">No hay cotizaciones para esa búsqueda.</td></tr>
        @endforelse
        </tbody>
    </table>
</section>
{{ $cotizaciones->links('vendor.pagination.brand') }}
@endsection
