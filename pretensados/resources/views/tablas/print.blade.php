@extends('layouts.print', ['titulo' => 'LISTADO DE ' . mb_strtoupper($def['titulo']), 'volver' => \App\Http\Controllers\TablaController::urlConsulta($def['codigo'])])
@section('content')
@php
    $listar = collect($def['campos'])->filter(fn ($c) => $c['tipo'] !== 'check' || $c['listar']);
@endphp
<p>{{ $filas->count() }} registros @if (request('q')) · Filtro: {{ request('q') }} @endif</p>
<table>
    <thead><tr>
        <th>Código</th>
        @foreach ($listar as $col => $c)<th class="{{ in_array($c['tipo'], ['entero', 'decimal']) ? 'r' : '' }}">{{ $c['label'] }}</th>@endforeach
    </tr></thead>
    <tbody>
    @foreach ($filas as $f)
        <tr>
            <td>{{ $f->{$def['pk']} }}</td>
            @foreach ($listar as $col => $c)
                @php($v = $f->{$col} ?? null)
                <td class="{{ in_array($c['tipo'], ['entero', 'decimal']) ? 'r' : '' }}">
                    @switch($c['tipo'])
                        @case('select') {{ $textos[$col][$v] ?? $v }} @break
                        @case('check') {{ $v === 'S' ? 'Sí' : '' }} @break
                        @case('decimal') {{ $v === null ? '' : number_format((float) $v, 2, ',', '.') }} @break
                        @default {{ $v }}
                    @endswitch
                </td>
            @endforeach
        </tr>
    @endforeach
    </tbody>
</table>
@endsection
