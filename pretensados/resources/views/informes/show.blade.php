@extends('layouts.app')
@section('title', $inf->titulo)
@section('main_class', 'page ancha')
@section('content')
@php($params = array_filter($f, fn ($v) => $v !== null && $v !== false) + ['ver' => 1])
<h1>{{ $inf->titulo }}</h1>
@if ($inf->ayuda)<p class="info">{{ $inf->ayuda }}</p>@endif

@if ($errors->any())
    <div class="alert err" role="alert">@foreach ($errors->all() as $e){{ $e }}<br>@endforeach</div>
@endif

@if ($inf->filtros())
<section class="panel">
    <form method="GET" class="grid" style="align-items:end">
        <input type="hidden" name="ver" value="1">
        @include('informes._filtros')
        <div class="actions">
            <button class="btn">Ver</button>
            @if ($resultado)
                <a class="btn sec" target="_blank" href="{{ route($inf->codigo . '.print', $params) }}">Imprimir</a>
                <a class="btn sec" href="{{ route($inf->codigo . '.csv', $params) }}">Exportar a Excel (CSV)</a>
            @endif
        </div>
    </form>
</section>
@elseif ($resultado)
    <div class="actions" style="margin-bottom:1rem">
        <a class="btn sec" target="_blank" href="{{ route($inf->codigo . '.print', $params) }}">Imprimir</a>
        <a class="btn sec" href="{{ route($inf->codigo . '.csv', $params) }}">Exportar a Excel (CSV)</a>
    </div>
@endif

@if ($resultado)
    <section class="panel scroll">
        @include('informes._tabla', ['res' => $resultado])
    </section>
    {{ $paginas->links('vendor.pagination.brand') }}
@else
    <p class="info">Elegí los filtros y tocá <strong>Ver</strong>.</p>
@endif
@endsection
