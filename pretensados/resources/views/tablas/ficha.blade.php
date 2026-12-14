{{-- Tablas simples con 'vista' => 'ficha': lista a la izquierda, ficha de alta / edición a la derecha.
     La fila elegida viaja en ?sel=<id>; el alta en ?nuevo=1 (el resto de la query son los filtros de la lista). --}}
@extends('layouts.app')
@section('title', $def['titulo'])
@section('main_class', 'page ancha')
@section('content')
@php
    $id = $existe ? $fila->{$def['pk']} : null;
    $puedeGuardar = $modifica && $editable;
    $v = fn ($col) => old($campo($col), $fila->{$col} ?? null);
    $listar = collect($def['campos'])->filter(fn ($c) => $c['listar']);
    $filtros = request()->except(['sel', 'nuevo']);
    $urlLista = route($def['codigo'] . '.index', $filtros);
    $valor = function ($fila, $col, $c) use ($textos) {
        $v = $fila->{$col} ?? null;
        return match ($c['tipo']) {
            'select'  => $textos[$col][$v] ?? $v,
            'check'   => $v === 'S' ? 'Sí' : '',
            'decimal' => $v === null ? '' : number_format((float) $v, 2, ',', '.'),
            'fecha'   => $v ? \Illuminate\Support\Carbon::parse($v)->format('d/m/Y') : '',
            default   => $v,
        };
    };
    $totalUsos = array_sum($usoSel);
@endphp
<h1>{{ $def['titulo'] }}</h1>

@if ($errors->any())
    <div class="alert err" role="alert">
        @if ($errors->count() === 1) {{ $errors->first() }}
        @else <strong>Revisá estos datos:</strong>
            <ul style="margin:.4rem 0 0 1.1rem; padding:0">@foreach ($errors->all() as $e)<li>{{ $e }}</li>@endforeach</ul>
        @endif
    </div>
@endif

<div class="lista-ficha">
    <section class="panel lista {{ $listar->count() > 1 ? 'ancha' : '' }}">
        <form method="GET" class="barra-lista" role="search">
            <label for="q" class="sr-only">Buscar</label>
            <input id="q" name="q" value="{{ request('q') }}" placeholder="Buscar por código o {{ mb_strtolower(collect($def['buscar'])->map(fn ($c) => $def['campos'][$c]['label'] ?? 'código')->reject(fn ($l) => $l === 'código')->implode(', ')) }}">
            @foreach ($def['filtros'] ?? [] as $col)
                @php($p = strtolower($col))
                <label for="f-{{ $p }}" class="sr-only">{{ $def['campos'][$col]['label'] }}</label>
                <select id="f-{{ $p }}" name="{{ $p }}" class="filtro" onchange="this.form.submit()">
                    <option value="">{{ $def['campos'][$col]['label'] }}: todos</option>
                    @foreach ($textos[$col] as $ov => $ot)<option value="{{ $ov }}" @selected((string) request($p) === (string) $ov)>{{ $ot }}</option>@endforeach
                    <option value="sin" @selected(request($p) === 'sin')>Sin {{ mb_strtolower($def['campos'][$col]['label']) }}</option>
                </select>
            @endforeach
            <button class="btn sec">Buscar</button>
            @if (collect(['q', ...array_map('strtolower', $def['filtros'] ?? [])])->contains(fn ($k) => request()->filled($k))) <a class="btn sec" href="{{ route($def['codigo'] . '.index') }}">Limpiar</a> @endif
            @if ($modifica && ($def['alta'] ?? true))
                <a class="btn" href="{{ route($def['codigo'] . '.index', $filtros + ['nuevo' => 1]) }}">+ {{ $def['txt']['nuevo'] }}</a>
            @endif
            <a class="ico-btn borde" target="_blank" href="{{ route($def['codigo'] . '.print', request()->only(['q', ...array_map('strtolower', $def['filtros'] ?? [])])) }}" title="Imprimir listado" aria-label="Imprimir listado">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M6 9V3h12v6"/><rect x="4" y="9" width="16" height="8" rx="2"/><path d="M7 14h10v7H7z"/></svg>
            </a>
        </form>
        <div class="scroll">
        <table>
            <thead><tr>
                <th class="{{ $def['pk_manual'] ? '' : 'num' }}" style="width:1%; white-space:nowrap">Código</th>
                @foreach ($listar as $col => $c)<th class="{{ in_array($c['tipo'], ['entero', 'decimal']) ? 'num' : '' }}">{{ $c['label'] }}</th>@endforeach
                <th class="num">{{ $def['uso_label'] ?? 'En uso' }}</th>
            </tr></thead>
            <tbody>
            @forelse ($filas as $f)
                @php($fid = $f->{$def['pk']})
                @php($elegida = $existe && (string) $fid === (string) $id)
                <tr class="{{ $elegida ? 'sel' : '' }}">
                    <td class="{{ $def['pk_manual'] ? '' : 'num' }}">{{ $fid }}</td>
                    @foreach ($listar as $col => $c)
                        <td class="{{ in_array($c['tipo'], ['entero', 'decimal']) ? 'num' : '' }}">
                            @if ($loop->first)
                                <a class="fila" href="{{ route($def['codigo'] . '.index', $filtros + ['sel' => $fid]) }}" @if ($elegida) aria-current="true" @endif>{{ $valor($f, $col, $c) }}</a>
                            @else {{ $valor($f, $col, $c) }} @endif
                        </td>
                    @endforeach
                    <td class="num {{ empty($usos[$fid]) ? 'cero' : '' }}">{{ empty($usos[$fid]) ? '—' : number_format($usos[$fid], 0, ',', '.') }}</td>
                </tr>
            @empty
                <tr><td colspan="{{ $listar->count() + 2 }}" class="info">No hay registros para esa búsqueda.</td></tr>
            @endforelse
            </tbody>
        </table>
        </div>
        <div class="pie-lista">
            @if ($filas->hasPages()) {{ $filas->links('vendor.pagination.brand') }}
            @else {{ $filas->total() }} {{ $filas->total() === 1 ? 'registro' : 'registros' }} @endif
        </div>
    </section>

    <section class="panel ficha {{ $abierta ? 'abierta' : '' }}" aria-label="Ficha">
    @if ($abierta)
        <h2>{{ $existe ? ucfirst($def['singular']) . " {$id}" : $def['txt']['nuevo'] . ' ' . $def['singular'] }}</h2>
        @if ($existe && ! $editable)
            <div class="alert info-ro" role="status">{{ $def['aviso_no_editable'] ?? 'Este registro no se puede modificar.' }}</div>
        @endif

        <form method="POST" action="{{ $existe ? route($def['codigo'] . '.update', $id) : route($def['codigo'] . '.store') }}" autocomplete="off">
            @csrf
            @if ($existe) @method('PUT') @endif
            <fieldset class="plano" @disabled(! $puedeGuardar)>
                <div class="campos">
                    @if ($existe && ! $def['pk_manual'])
                        <div><label for="pk">Código</label><input id="pk" class="corto" value="{{ $id }}" readonly></div>
                    @endif
                    @include('tablas._campos')
                </div>
            </fieldset>

            @if ($existe)
                <p class="info uso">
                    @if ($totalUsos)
                        Lo usan <strong>{{ number_format($totalUsos, 0, ',', '.') }} {{ $totalUsos === 1 ? 'registro' : 'registros' }}</strong>
                        ({{ collect($usoSel)->map(fn ($n, $t) => str_replace('_', ' ', $t) . ': ' . number_format($n, 0, ',', '.'))->implode(', ') }}){{ $puedeGuardar && ($def['baja'] ?? true) ? ', por eso no se puede eliminar' : '' }}.
                    @else
                        No lo usa ningún registro.
                    @endif
                </p>
            @endif

            <div class="actions">
                @if ($puedeGuardar) <button class="btn">Guardar</button> @endif
                <a class="btn sec" href="{{ $urlLista }}">{{ $puedeGuardar ? 'Cancelar' : 'Cerrar' }}</a>
                @if ($existe && $puedeGuardar && ($def['baja'] ?? true))
                    <button class="btn danger" form="form-eliminar" @disabled($totalUsos)
                        data-confirmar="¿Confirma el borrado de {{ $def['singular'] }} {{ $id }}?">Eliminar</button>
                @endif
            </div>
        </form>
        @if ($existe && $puedeGuardar && ($def['baja'] ?? true) && ! $totalUsos)
            <form id="form-eliminar" method="POST" action="{{ route($def['codigo'] . '.destroy', $id) }}">@csrf @method('DELETE')</form>
        @endif
    @else
        <p class="info vacia">
            Elegí un registro de la lista para {{ $modifica ? 'verlo o modificarlo' : 'ver sus datos' }}{{ $modifica && ($def['alta'] ?? true) ? ', o tocá «+ ' . $def['txt']['nuevo'] . '» para agregar otro' : '' }}.
        </p>
    @endif
    </section>
</div>
@endsection
