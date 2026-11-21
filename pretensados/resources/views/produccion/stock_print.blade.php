@extends('layouts.print', ['titulo' => 'STOCK DE ARTÍCULOS', 'subtitulo' => 'Al ' . now()->format('d/m/Y') . ' · valorizado con la lista de costos activa', 'volver' => route('pro-ajustes-stock.index')])
@section('content')
@php($total = 0)
<table>
    <thead><tr><th>Tipo</th><th>Código</th><th>Identificación</th><th>Descripción</th><th class="r">Stock inicial</th><th class="r">Stock actual</th><th class="r">Costo</th><th class="r">Valorizado</th></tr></thead>
    <tbody>
    @foreach ($filas->sortBy(['TIPO', 'IDENTIFICACION']) as $f)
        @php($val = (float) $f->COSTO * (float) $f->ACT) @php($total += $val)
        <tr>
            <td>{{ $f->TIPO }}</td><td>{{ $f->CODIGO }}</td><td>{{ $f->IDENTIFICACION }}</td><td>{{ $f->DESCRIPCION }}</td>
            <td class="r">{{ 0 + $f->INI }}</td><td class="r">{{ 0 + $f->ACT }}</td>
            <td class="r">{{ number_format((float) $f->COSTO, 2, ',', '.') }}</td><td class="r">{{ number_format($val, 2, ',', '.') }}</td>
        </tr>
    @endforeach
    <tr class="tot"><td colspan="7">Total valorizado</td><td class="r">{{ number_format($total, 2, ',', '.') }}</td></tr>
    </tbody>
</table>
@endsection
