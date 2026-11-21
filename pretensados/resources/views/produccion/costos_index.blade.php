@extends('layouts.app')
@section('title', 'Listas de costos')
@section('content')
@php($modifica = auth()->user()->puedeModificar('pro-costos'))
<h1>Listas de costos de artículos</h1>

<section class="panel">
    <form method="GET" class="grid" style="align-items:end">
        <div><label for="q">Nombre</label><input id="q" name="q" value="{{ request('q') }}"></div>
        <div class="actions">
            <button class="btn">Buscar</button>
            <a class="btn sec" href="{{ route('pro-costos.index') }}">Limpiar</a>
            @if ($modifica)<a class="btn" href="{{ route('pro-costos.create') }}">Nueva lista</a>@endif
        </div>
    </form>
</section>

<section class="panel scroll">
    <table>
        <thead><tr><th class="num">Código</th><th>Nombre</th><th>Fecha</th><th>Estado</th><th><span class="sr-only">Acciones</span></th></tr></thead>
        <tbody>
        @forelse ($listas as $l)
            <tr>
                <td class="num">{{ $l->CODIGO }}</td>
                <td><strong>{{ $l->DESCRIPCION }}</strong></td>
                <td>{{ $l->FECHA ? \Illuminate\Support\Carbon::parse($l->FECHA)->format('d/m/Y') : '' }}</td>
                <td>@if ($l->ACTIVA === 'S')<span class="badge adm">Activa</span>@endif</td>
                <td class="iconos">@include('layouts._ico-abrir', ['href' => route('pro-costos.edit', $l->CODIGO), 'modifica' => $modifica, 'que' => "lista {$l->DESCRIPCION}"])</td>
            </tr>
        @empty
            <tr><td colspan="5" class="info">No hay listas.</td></tr>
        @endforelse
        </tbody>
    </table>
</section>
{{ $listas->links('vendor.pagination.brand') }}
@endsection
