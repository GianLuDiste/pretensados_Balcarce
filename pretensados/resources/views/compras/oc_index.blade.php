@extends('layouts.app')
@section('title', 'Órdenes de compra a proveedores')
@section('main_class', 'page ancha')
@section('content')
@php
    $modifica = auth()->user()->puedeModificar('cmp-oc');
    $generaIngreso = auth()->user()->puedeModificar('mat-ingreso');   // botón de ingreso: depende del permiso de Materiales
@endphp
<h1>Órdenes de compra a proveedores</h1>
@if ($errors->has('oc'))<div class="alert err" role="alert">{{ $errors->first('oc') }}</div>@endif

<section class="panel">
    <form method="GET" class="grid" style="align-items:end">
        <div><label for="nro">Nº de OC</label><input id="nro" type="number" name="nro" value="{{ request('nro') }}"></div>
        <div><label for="proveedor">Proveedor</label>
            <select id="proveedor" name="proveedor"><option value="">Todos</option>
                @foreach ($proveedores as $cod => $rs)<option value="{{ $cod }}" @selected(request('proveedor') == $cod)>{{ $rs }}</option>@endforeach
            </select></div>
        <div><label for="texto">Detalle contiene</label><input id="texto" name="texto" value="{{ request('texto') }}"></div>
        <div><label for="estado">Estado</label>
            <select id="estado" name="estado"><option value="">Todos</option>
                @foreach (\App\Support\EstadoOc::NOMBRES as $cod => $txt)<option value="{{ $cod }}" @selected(request('estado') !== null && request('estado') !== '' && (int) request('estado') === $cod)>{{ $txt }}</option>@endforeach
            </select></div>
        <div><label for="desde">Desde</label><input id="desde" type="date" name="desde" value="{{ request('desde') }}"></div>
        <div><label for="hasta">Hasta</label><input id="hasta" type="date" name="hasta" value="{{ request('hasta') }}"></div>
        <div class="actions span2">
            <button class="btn">Buscar</button>
            <a class="btn sec" href="{{ route('cmp-oc.index') }}">Limpiar</a>
            @if ($modifica)<a class="btn" href="{{ route('cmp-oc.create') }}">Nueva OC</a>@endif
        </div>
    </form>
</section>

<section class="panel scroll">
    <table>
        <thead><tr><th class="num">Nº OC</th><th>Fecha</th><th>Proveedor</th><th>Detalle</th><th class="num">Total</th><th>Estado</th><th><span class="sr-only">Acciones</span></th></tr></thead>
        <tbody>
        @forelse ($ocs as $o)
            <tr>
                <td class="num"><strong>{{ sprintf('%08d', $o->NroCbte) }}</strong></td>
                <td>{{ \Illuminate\Support\Carbon::parse($o->Fecha)->format('d/m/Y') }}</td>
                <td>{{ $o->PROVEEDOR }}</td>
                <td>{{ \Illuminate\Support\Str::limit($o->DETALLE, 90) }}</td>
                <td class="num">{{ number_format((float) $o->Total_Neto, 2, ',', '.') }}</td>
                <td><span class="badge {{ \App\Support\EstadoOc::clase($o->IdStatus) }}">{{ \App\Support\EstadoOc::nombre($o->IdStatus) }}</span></td>
                <td class="iconos">
                    @include('layouts._ico-abrir', ['href' => route('cmp-oc.edit', $o->IdOC), 'modifica' => $modifica, 'que' => "OC {$o->NroCbte}"])
                    <a class="ico-btn" target="_blank" href="{{ route('cmp-oc.print', $o->IdOC) }}" title="Imprimir OC {{ $o->NroCbte }}" aria-label="Imprimir OC {{ $o->NroCbte }}">
                        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M6 9V2h12v7"/><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect x="6" y="14" width="12" height="8"/></svg></a>
                    @if ($generaIngreso && \App\Support\EstadoOc::recibible($o->IdStatus))
                        {{-- Carrito de Compras (menú) lleno de mercadería --}}
                        <a class="ico-btn" href="{{ route('mat-ingreso.desdeOc', $o->IdOC) }}" title="Generar ingreso de materia prima de la OC {{ $o->NroCbte }}" aria-label="Generar ingreso de materia prima de la OC {{ $o->NroCbte }}">
                            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="9" cy="20" r="1.4"/><circle cx="18" cy="20" r="1.4"/><path d="M2 3h3l2.6 12.4a1.5 1.5 0 0 0 1.5 1.1h8.8a1.5 1.5 0 0 0 1.5-1.1L21 7H6"/><rect x="8" y="2.5" width="5.5" height="4.5" rx=".6"/><rect x="13.5" y="4" width="5" height="3" rx=".6"/><path d="M7.2 11h12.4"/></svg></a>
                    @endif
                </td>
            </tr>
        @empty
            <tr><td colspan="7" class="info">No hay órdenes de compra para esa búsqueda.</td></tr>
        @endforelse
        </tbody>
    </table>
</section>
{{ $ocs->links('vendor.pagination.brand') }}
@endsection
