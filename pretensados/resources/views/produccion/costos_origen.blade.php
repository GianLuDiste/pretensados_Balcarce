@extends('layouts.app')
@section('title', 'Nueva lista de costos')
@section('content')
<h1>Nueva lista de costos</h1>
<section class="panel">
    <p class="info" style="margin-top:0">¿De dónde se toman los costos de la nueva lista? Después se pueden corregir uno por uno antes de grabar.</p>
    <form method="GET" action="{{ route('pro-costos.create') }}">
        <div class="niveles" role="radiogroup" aria-label="Origen de los costos" style="flex-direction:column; align-items:flex-start; gap:.5rem">
            @foreach ($origenes as $k => $txt)
                <label class="check-line"><input type="radio" name="origen" value="{{ $k }}" @checked($loop->first) required> {{ $txt }}</label>
            @endforeach
        </div>
        <div class="actions" style="margin-top:1rem">
            <button class="btn">Continuar</button>
            <a class="btn sec" href="{{ route('pro-costos.index') }}">Cancelar</a>
        </div>
    </form>
</section>
@endsection
