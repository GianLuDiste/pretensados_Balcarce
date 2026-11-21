@extends('layouts.app')
@section('title', 'Estado de clientes')
@section('main_class', 'page ancha')
@section('content')
@php
    $modifica = auth()->user()->puedeModificar('fac-clientes-estado');
    $estados = \App\Http\Controllers\EstadoClienteController::ESTADOS;
@endphp
<h1>Cambio de estado de clientes</h1>
<section class="panel">
    <form method="GET" class="grid" style="align-items:end">
        <div><label for="q">Código, razón social o CUIT</label><input id="q" name="q" value="{{ request('q') }}"></div>
        <div><label for="estado">Estado</label><select id="estado" name="estado"><option value="">Todos</option>
            @foreach ($estados as $k => $e)<option value="{{ $k }}" @selected(request('estado') === $k)>{{ $e }}</option>@endforeach</select></div>
        <div class="actions"><button class="btn">Buscar</button><a class="btn sec" href="{{ route('fac-clientes-estado.index') }}">Limpiar</a></div>
    </form>
</section>
<section class="panel scroll">
    <table>
        <thead><tr><th class="num">Código</th><th>Razón social</th><th>Teléfono</th><th>Estado</th><th>{{ $modifica ? 'Nuevo estado' : '' }}</th></tr></thead>
        <tbody>
        @forelse ($clientes as $c)
            @php($est = $c->IdStatus ?: 'N')
            <tr><td class="num">{{ $c->CODIGO }}</td><td><strong>{{ $c->{'RAZON-SOCIAL'} }}</strong></td><td>{{ $c->TELEFONO }}</td>
                <td><span class="badge {{ $est === 'N' ? 'est-ap' : ($est === 'M' || $est === 'J' ? 'est-pd' : 'est-na') }}">{{ $estados[$est] ?? $est }}</span></td>
                <td>@if ($modifica)
                    <form method="POST" action="{{ route('fac-clientes-estado.update', $c->CODIGO) }}" class="actions" style="flex-wrap:nowrap">@csrf @method('PUT')
                        <select name="estado" aria-label="Nuevo estado de {{ $c->{'RAZON-SOCIAL'} }}">@foreach ($estados as $k => $e)<option value="{{ $k }}" @selected($est === $k)>{{ $e }}</option>@endforeach</select>
                        <button class="btn chico">Cambiar</button></form>
                @endif</td></tr>
        @empty
            <tr><td colspan="5" class="info">No hay clientes para esa búsqueda.</td></tr>
        @endforelse
        </tbody>
    </table>
</section>
{{ $clientes->links('vendor.pagination.brand') }}
@endsection
