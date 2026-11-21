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
            @if ($def['pk_manual'])
                <div><label for="pk">{{ $def['pk_label'] ?? 'Código' }}</label>
                    @if ($existe)
                        <input id="pk" value="{{ $id }}" readonly>
                    @else
                        <input id="pk" name="{{ $campo($def['pk']) }}" maxlength="{{ $def['pk_max'] ?? 50 }}" value="{{ old($campo($def['pk'])) }}" style="text-transform:uppercase" required autofocus>
                    @endif
                </div>
            @endif

            @foreach ($def['campos'] as $col => $c)
                @php($n = $campo($col))
                <div class="{{ ($c['max'] ?? 0) >= 100 ? 'span2' : '' }}">
                    @if (! empty($c['solo_lectura']))
                        <label>{{ $c['label'] }}</label>
                        <input value="{{ $c['tipo'] === 'select' ? ($opciones[$col][$v($col)] ?? $v($col)) : ($c['tipo'] === 'fecha' && $v($col) ? \Illuminate\Support\Carbon::parse($v($col))->format('d/m/Y') : $v($col)) }}" readonly>
                    @elseif ($c['tipo'] === 'check')
                        <label class="check-line" style="margin-top:1.6rem"><input type="checkbox" name="{{ $n }}" value="1" @checked($v($col) === 'S' || $v($col) === '1')> {{ $c['label'] }}</label>
                    @else
                        <label for="{{ $n }}">{{ $c['label'] }}</label>
                        @if ($c['tipo'] === 'select')
                            <select id="{{ $n }}" name="{{ $n }}" @required($c['requerido'])>
                                <option value="">Elegí una opción</option>
                                @foreach ($opciones[$col] as $valor => $texto)
                                    <option value="{{ $valor }}" @selected((string) $v($col) === (string) $valor)>{{ $texto }}</option>
                                @endforeach
                            </select>
                        @elseif ($c['tipo'] === 'entero')
                            <input id="{{ $n }}" name="{{ $n }}" type="number" min="0" step="1" value="{{ $v($col) === null ? '' : (int) $v($col) }}" @required($c['requerido'])>
                        @elseif ($c['tipo'] === 'decimal')
                            <input id="{{ $n }}" name="{{ $n }}" type="number" step="any" value="{{ $v($col) }}" @required($c['requerido'])>
                        @elseif ($c['tipo'] === 'fecha')
                            <input id="{{ $n }}" name="{{ $n }}" type="date" value="{{ $v($col) ? substr($v($col), 0, 10) : '' }}" @required($c['requerido'])>
                        @else
                            <input id="{{ $n }}" name="{{ $n }}" @if ($c['max']) maxlength="{{ $c['max'] }}" @endif value="{{ $v($col) }}"
                                   @if ($c['mayus']) style="text-transform:uppercase" @endif @required($c['requerido'])
                                   @if ($loop->first && ! $def['pk_manual']) autofocus @endif>
                        @endif
                    @endif
                    @isset($c['ayuda'])<p class="info" style="margin:.25rem 0 0">{{ $c['ayuda'] }}</p>@endisset
                </div>
            @endforeach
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
                onclick="return confirm('¿Confirma el borrado de {{ $def['singular'] }} {{ addslashes($id) }}?')">Eliminar</button>
        @endif
    </div>
</form>

@if ($existe && ($def['baja'] ?? true))
    <form id="form-eliminar" method="POST" action="{{ route($def['codigo'] . '.destroy', $id) }}">@csrf @method('DELETE')</form>
@endif
<p class="info">Pantalla del sistema anterior: {{ $def['vb'] }}</p>
@endsection
