{{-- Actualizar costos, paso 1: de dónde salen los costos de la lista nueva (CostoListaController@create). --}}
@extends('layouts.app')
@section('title', 'Actualizar costos')
@section('content')
<a href="{{ route('pro-articulos.index', session('filtros.pro-articulos', [])) }}">← Artículos</a>
<h1 style="margin-top:.4rem">Actualizar costos</h1>

@if ($errors->any())
    <div class="alert err" role="alert">{{ $errors->first() }}</div>
@endif

<section class="panel" style="max-width:640px">
    <p class="info" style="margin-top:0">Se arma una lista nueva para revisar. Los costos vigentes no cambian hasta que la actives.</p>
    <form method="POST" action="{{ route('pro-articulos.costos.store') }}" autocomplete="off">
        @csrf
        <div style="margin-bottom:1rem"><label for="nombre">Nombre de la lista</label>
            <input id="nombre" name="nombre" maxlength="50" required value="{{ old('nombre', $nombre) }}" style="text-transform:uppercase"></div>

        <fieldset class="origenes">
            <legend>¿De dónde salen los costos?</legend>
            <label class="opcion"><input type="radio" name="origen" value="calcular" @checked(old('origen', 'calcular') === 'calcular')>
                <span><strong>Calcular con el Sistema de Costos</strong><small>Usa los cómputos y los precios actuales de los materiales.</small></span></label>
            @if ($vigente)
                <label class="opcion"><input type="radio" name="origen" value="vigente" @checked(old('origen') === 'vigente')>
                    <span><strong>Copiar la lista vigente ({{ $vigente->DESCRIPCION }})</strong><small>Para corregir a mano solo algunos artículos.</small></span></label>
            @endif
        </fieldset>

        <div class="actions" style="margin-top:1.1rem">
            <button class="btn">Continuar</button>
            <a class="btn sec" href="{{ route('pro-articulos.index', session('filtros.pro-articulos', [])) }}">Cancelar</a>
        </div>
    </form>
</section>

@if ($preparacion->isNotEmpty())
    <section class="panel" style="max-width:640px">
        <h2>O seguí con una lista en preparación</h2>
        <ul class="lista-simple">
            @foreach ($preparacion as $p)
                <li><a href="{{ route('pro-articulos.costos.show', $p->CODIGO) }}">{{ $p->CODIGO }} · {{ $p->DESCRIPCION }}</a>
                    <span class="info">creada el {{ \Illuminate\Support\Carbon::parse($p->FECHA)->format('d/m/Y') }}</span></li>
            @endforeach
        </ul>
    </section>
@endif
@endsection
