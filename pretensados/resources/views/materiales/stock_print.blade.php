@extends('layouts.print', ['titulo' => 'STOCK DE MATERIAS PRIMAS', 'subtitulo' => 'Al ' . now()->format('d/m/Y') . ' · valorizado al precio de costo', 'volver' => route('mat-ajustes-stock.index'), 'vertical' => true])
@section('content')
@php($total = 0)
<table>
    <thead><tr><th>Código</th><th>Material</th><th>Unidad</th><th class="r">Cantidad</th><th class="r">Costo</th><th class="r">Valorizado</th></tr></thead>
    <tbody>
    @foreach ($filas as $f)
        @php($v = (float) $f->CANT * (float) $f->COSTO) @php($total += $v)
        <tr><td>{{ $f->CODIGO }}</td><td>{{ $f->DESCRIPCION }}</td><td>{{ $f->IdUnidad }}</td>
            <td class="r">{{ \App\Informes\Resultado::formatear($f->CANT, 'decimal') ?: 0 }}</td>
            <td class="r">{{ number_format((float) $f->COSTO, 2, ',', '.') }}</td><td class="r">{{ number_format($v, 2, ',', '.') }}</td></tr>
    @endforeach
    <tr class="tot"><td colspan="5">Total valorizado</td><td class="r">{{ number_format($total, 2, ',', '.') }}</td></tr>
    </tbody>
</table>
@endsection
