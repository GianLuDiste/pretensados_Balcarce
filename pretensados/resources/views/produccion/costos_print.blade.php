@extends('layouts.print', ['titulo' => 'LISTA DE COSTOS', 'subtitulo' => $lista->DESCRIPCION . ' · ' . \Illuminate\Support\Carbon::parse($lista->FECHA)->format('d/m/Y') . ($lista->ACTIVA === 'S' ? ' · ACTIVA' : ''), 'volver' => route('pro-articulos.costos.show', $lista->CODIGO), 'vertical' => true])
@section('content')
<table>
    <thead><tr><th>Identificación</th><th>Descripción</th><th class="r">Costo</th></tr></thead>
    <tbody>
    @foreach ($items as $a)
        <tr><td>{{ $a->IDENTIFICACION }}</td><td>{{ $a->DESCRIPCION }}</td><td class="r">{{ number_format($a->COSTO, 2, ',', '.') }}</td></tr>
    @endforeach
    </tbody>
</table>
@endsection
