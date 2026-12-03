@extends('layouts.print', [
    'titulo' => mb_strtoupper($inf->titulo),
    'subtitulo' => $inf->descripcionFiltros($f) ?: ('Fecha: ' . now()->format('d/m/Y')),
    'vertical' => $inf->vertical,
    'volver' => route($inf->codigo . '.index', array_filter($f, fn ($v) => $v !== null && $v !== false) + ['ver' => 1]),
])
@section('acciones')
    <a class="btn sec" href="{{ route($inf->codigo . '.csv', array_filter($f, fn ($v) => $v !== null && $v !== false)) }}">Descargar CSV</a>
@endsection
@section('content')
    @include('informes._tabla', ['res' => $resultado])
    <p class="muted">Emitido el {{ now()->format('d/m/Y H:i') }} por {{ auth()->user()->name }}</p>
@endsection
