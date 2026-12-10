@extends('layouts.app')
@section('title', $def['titulo'])

@php
    $id = $existe ? $fila->{$def['pk']} : null;
    $puedeGuardar = auth()->user()->puedeModificar($def['codigo']) && $editable;
    $v = fn ($col) => old($campo($col), $fila->{$col} ?? null);
@endphp

@section('content')
<h1>{{ $existe ? ucfirst($def['singular']) . " {$id}" : $def['txt']['nuevo'] . ' ' . $def['singular'] }}</h1>

@if ($errors->any())
    <div class="alert err" role="alert"><strong>Revisá estos datos:</strong>
        <ul style="margin:.4rem 0 0 1.1rem; padding:0">@foreach ($errors->all() as $e)<li>{{ $e }}</li>@endforeach</ul>
    </div>
@endif
@if ($existe && ! $editable)
    <div class="alert info-ro" role="status">{{ $def['aviso_no_editable'] ?? 'Este registro no se puede modificar.' }}</div>
@endif

<form method="POST" action="{{ $existe ? route($def['codigo'] . '.update', $id) : route($def['codigo'] . '.store') }}" autocomplete="off">
    @csrf
    @if ($existe) @method('PUT') @endif

    <fieldset class="plano" @disabled(! $puedeGuardar)>
    <section class="panel">
        <div class="grid">
            @include('tablas._campos')
        </div>
    </section>

    @isset($def['detalle'])
        @php($det = $def['detalle'])
        @php($filasDet = old('detalle', $detalle->map(fn ($f) => collect($det['campos'])->mapWithKeys(fn ($c, $col) => [$campo($col) => $f->{$col}])->all())->all()))
        <section class="panel scroll">
            <h2>{{ $det['titulo'] }}</h2>
            <table id="detalle" data-items>
                <thead><tr>@foreach ($det['campos'] as $c)<th>{{ $c['label'] }}</th>@endforeach<th><span class="sr-only">Quitar</span></th></tr></thead>
                <tbody>
                @foreach ($filasDet as $n => $f)
                    @include('tablas._detalle_fila', ['n' => $n, 'f' => $f])
                @endforeach
                </tbody>
                <template>@include('tablas._detalle_fila', ['n' => '__i__', 'f' => []])</template>
            </table>
            @if ($puedeGuardar)<button type="button" class="btn sec" data-agregar="#detalle" style="margin-top:.6rem">Agregar</button>@endif
        </section>
    @endisset
    </fieldset>

    <div class="actions">
        @if ($puedeGuardar) <button class="btn">Guardar</button> @endif
        <a class="btn sec" href="{{ $volver }}">{{ $puedeGuardar ? 'Cancelar' : 'Volver' }}</a>
        @if ($existe && $puedeGuardar && ($def['baja'] ?? true))
            <button class="btn danger" form="form-eliminar"
                data-confirmar="¿Confirma el borrado de {{ $def['singular'] }} {{ $id }}?">Eliminar</button>
        @endif
    </div>
</form>

@if ($existe && ($def['baja'] ?? true))
    <form id="form-eliminar" method="POST" action="{{ route($def['codigo'] . '.destroy', $id) }}">@csrf @method('DELETE')</form>
@endif
@endsection
