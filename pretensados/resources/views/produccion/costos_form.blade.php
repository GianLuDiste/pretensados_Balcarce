@extends('layouts.app')
@section('title', $lista->CODIGO ? 'Lista de costos' : 'Nueva lista de costos')
@section('main_class', 'page ancha')
@section('content')
@php
    $modifica = auth()->user()->puedeModificar('pro-costos');
    $existe = (bool) $lista->CODIGO;
@endphp
<h1>{{ $existe ? "Lista de costos {$lista->CODIGO}" : 'Nueva lista de costos' }}</h1>
@if ($origen)<p class="info">Costos tomados de: <strong>{{ $origen }}</strong>. Revisalos y grabá.</p>@endif

@if ($errors->any())
    <div class="alert err" role="alert"><strong>Revisá estos datos:</strong>
        <ul style="margin:.4rem 0 0 1.1rem; padding:0">@foreach ($errors->all() as $e)<li>{{ $e }}</li>@endforeach</ul></div>
@endif

<form method="POST" action="{{ $existe ? route('pro-costos.update', $lista->CODIGO) : route('pro-costos.store') }}" data-grilla="costos" autocomplete="off">
    @csrf
    @if ($existe) @method('PUT') @endif
    <fieldset class="plano" @disabled(! $modifica)>
    <section class="panel">
        <div class="grid">
            <div class="span2"><label for="descripcion">Nombre</label><input id="descripcion" name="descripcion" maxlength="50" value="{{ old('descripcion', $lista->DESCRIPCION) }}" required></div>
            <div><label for="fecha">Fecha</label><input id="fecha" type="date" name="fecha" value="{{ old('fecha', substr((string) $lista->FECHA, 0, 10)) }}" required></div>
            <div>
                <input type="hidden" name="activa" value="0">
                <label class="check-line" style="margin-top:1.6rem"><input type="checkbox" name="activa" value="1" @checked(old('activa', $lista->ACTIVA === 'S'))> Lista activa</label>
            </div>
        </div>
        <p class="info" style="margin:.6rem 0 0">Al marcarla activa, sus costos pasan a ser el costo de cada artículo (y se usan para valorizar stock y cotizar).</p>
    </section>

    <section class="panel scroll">
        @include('layouts._filtro-grilla', ['tabla' => 'grilla'])
        <table id="grilla">
            <thead><tr><th class="num">#</th><th>Identificación</th><th>Descripción</th><th class="num">Costo</th></tr></thead>
            <tbody>
            @foreach ($items as $a)
                <tr>
                    <td class="num">{{ $loop->iteration }}</td>
                    <td><strong>{{ $a->IDENTIFICACION }}</strong></td>
                    <td>{{ $a->DESCRIPCION }}</td>
                    <td class="num"><input type="number" step="any" min="0" name="costos[{{ $a->CODIGO }}]" value="{{ old("costos.{$a->CODIGO}", $a->COSTO) }}" style="width:9rem"></td>
                </tr>
            @endforeach
            </tbody>
        </table>
    </section>
    </fieldset>

    <div class="actions">
        @if ($modifica)<button class="btn" data-confirmar="¿Confirma la lista como activa?" data-confirmar-si="input[type=checkbox][name=activa]:checked">Guardar</button>@endif
        <a class="btn sec" href="{{ route('pro-costos.index') }}">{{ $modifica ? 'Cancelar' : 'Volver' }}</a>
        @if ($existe)<a class="btn sec" target="_blank" href="{{ route('pro-costos.print', $lista->CODIGO) }}">Imprimir</a>@endif
    </div>
</form>
@endsection
