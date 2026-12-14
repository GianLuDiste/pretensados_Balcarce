@extends('layouts.app')
@section('title', 'Ingreso de materia prima')
@section('main_class', 'page ancha')
@section('content')
@php($modifica = auth()->user()->puedeModificar('mat-ingreso'))
<h1>Ingreso de materia prima</h1>
<p class="info">Remitos de proveedores: cada material ingresado suma al stock de materias primas.</p>

<section class="panel">
    <form method="GET" class="grid" style="align-items:end">
        <div><label for="numero">Nº de remito o interno</label><input id="numero" type="number" name="numero" value="{{ request('numero') }}"></div>
        <div><label for="proveedor">Proveedor</label>
            <select id="proveedor" name="proveedor"><option value="">Todos</option>
                @foreach ($proveedores as $cod => $rs)<option value="{{ $cod }}" @selected(request('proveedor') == $cod)>{{ $rs }}</option>@endforeach
            </select></div>
        <div><label for="desde">Desde</label><input id="desde" type="date" name="desde" value="{{ request('desde') }}"></div>
        <div><label for="hasta">Hasta</label><input id="hasta" type="date" name="hasta" value="{{ request('hasta') }}"></div>
        <div class="actions" style="grid-column: 1 / -1">
            <button class="btn">Buscar</button>
            <a class="btn sec" href="{{ route('mat-ingreso.index') }}">Limpiar</a>
            @if ($modifica)<a class="btn" href="{{ route('mat-ingreso.create') }}">Nuevo ingreso</a>@endif
            <a class="btn sec" target="_blank" href="{{ route('mat-ingreso.print', request()->query()) }}">Imprimir informe</a>
        </div>
    </form>
</section>

<section class="panel scroll">
    <table>
        <thead><tr><th class="num">Nº int.</th><th>Fecha</th><th class="num">Nº remito</th><th>Proveedor</th><th class="num">OC</th><th class="num">Bultos</th><th class="num">Importe</th><th><span class="sr-only">Acciones</span></th></tr></thead>
        <tbody>
        @forelse ($remitos as $r)
            <tr>
                <td class="num">{{ $r->{'NRO-INT'} }}</td>
                <td>{{ $r->FECHA ? \Illuminate\Support\Carbon::parse($r->FECHA)->format('d/m/Y') : '' }}</td>
                <td class="num">{{ $r->NUMERO ? sprintf('%08d', $r->NUMERO) : '' }}</td>
                <td><strong>{{ $r->PROVEEDOR_NOMBRE }}</strong></td>
                <td class="num">{{ $r->OC_NRO ? sprintf('%08d', $r->OC_NRO) : '' }}</td>
                <td class="num">{{ $r->BULTOS }}</td>
                <td class="num">{{ number_format((float) $r->{'IMP-TOTAL'}, 2, ',', '.') }}</td>
                <td class="iconos">@include('layouts._ico-abrir', ['href' => route('mat-ingreso.edit', $r->{'NRO-INT'}), 'modifica' => $modifica, 'que' => "remito {$r->{'NRO-INT'}}"])</td>
            </tr>
        @empty
            <tr><td colspan="8" class="info">No hay remitos para esa búsqueda.</td></tr>
        @endforelse
        </tbody>
    </table>
</section>
{{ $remitos->links('vendor.pagination.brand') }}
@endsection
