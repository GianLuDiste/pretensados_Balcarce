@extends('layouts.app')
@section('title', 'Materiales e insumos')
@section('content')
@php($modifica = auth()->user()->puedeModificar('cos-materiales'))
<h1>Materiales e insumos</h1>
<p class="info">Precio de costo y fórmulas de cantidad / precio de cada material para el cómputo de costos.</p>
<section class="panel">
    <form method="GET" class="grid" style="align-items:end">
        <div><label for="q">Descripción</label><input id="q" name="q" value="{{ request('q') }}"></div>
        <div class="actions"><button class="btn">Buscar</button><a class="btn sec" href="{{ route('cos-materiales.index') }}">Limpiar</a>
            @if ($modifica)<a class="btn" href="{{ route('cos-materiales.create') }}">Nuevo material</a>@endif</div>
    </form>
</section>
<section class="panel scroll">
    <table>
        <thead><tr><th class="num">Código</th><th>Descripción</th><th>Unidad</th><th class="num">Precio de costo</th><th></th></tr></thead>
        <tbody>
        @forelse ($materiales as $m)
            <tr><td class="num">{{ $m->CODIGO }}</td><td><strong>{{ $m->DESCRIPCION }}</strong></td><td>{{ $m->IdUnidad }}</td>
                <td class="num">{{ number_format((float) $m->Pcio_Costo, 2, ',', '.') }}</td>
                <td class="iconos">@include('layouts._ico-abrir', ['href' => route('cos-materiales.edit', $m->CODIGO), 'modifica' => $modifica, 'que' => $m->DESCRIPCION])</td></tr>
        @empty
            <tr><td colspan="5" class="info">No hay materiales{{ request('q') ? ' con esa descripción' : '' }}.</td></tr>
        @endforelse
        </tbody>
    </table>
</section>
{{ $materiales->links('vendor.pagination.brand') }}
@endsection
