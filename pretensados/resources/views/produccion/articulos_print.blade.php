@extends('layouts.print', ['titulo' => 'ARTÍCULOS', 'subtitulo' => $vigente ? "Costo vigente: lista {$vigente->CODIGO} · {$vigente->DESCRIPCION}" : 'Sin lista de costos vigente', 'volver' => route('pro-articulos.index', session('filtros.pro-articulos', [])), 'vertical' => true])
@section('content')
<table>
    <thead><tr><th class="r">Código</th><th>Identificación</th><th>Descripción</th><th>Tipo</th><th class="r">Costo vigente</th></tr></thead>
    <tbody>
    @foreach ($filas as $a)
        <tr><td class="r">{{ $a->CODIGO }}</td><td>{{ $a->IDENTIFICACION }}</td><td>{{ $a->DESCRIPCION }}</td><td>{{ $a->TIPO_DESC }}</td>
            <td class="r">{{ isset($costos[$a->CODIGO]) ? number_format($costos[$a->CODIGO], 2, ',', '.') : '—' }}</td></tr>
    @endforeach
    </tbody>
</table>
<p class="info">{{ $filas->count() }} artículos.</p>
@endsection
