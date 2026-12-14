@extends('layouts.app')
@section('title', $def['titulo'])
@section('main_class', 'page ancha')
@section('content')
@php
    $u = auth()->user();
    $modifica = $u->puedeModificar($def['codigo']);
    $listar = collect($def['campos'])->filter(fn ($c) => $c['listar']);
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
@endphp
<h1>{{ $def['titulo'] }}</h1>

@if ($errors->any()) <div class="alert err" role="alert">{{ $errors->first() }}</div> @endif

<section class="panel">
    <form method="GET" class="filtros">
        <div class="f-buscar"><label for="q">Buscar</label><input id="q" name="q" value="{{ request('q') }}" placeholder="Código o {{ mb_strtolower(collect($def['buscar'])->map(fn ($c) => $def['campos'][$c]['label'] ?? 'código')->implode(', ')) }}"></div>
        @foreach ($def['filtros'] ?? [] as $col)
            @php($p = strtolower($col))
            <div class="f-estado"><label for="f-{{ $p }}">{{ $def['campos'][$col]['label'] }}</label>
                <select id="f-{{ $p }}" name="{{ $p }}">
                    <option value="">Todos</option>
                    @foreach ($textos[$col] as $v => $t)<option value="{{ $v }}" @selected((string) request($p) === (string) $v)>{{ $t }}</option>@endforeach
                    <option value="sin" @selected(request($p) === 'sin')>Sin {{ mb_strtolower($def['campos'][$col]['label']) }}</option>
                </select></div>
        @endforeach
        <div class="actions" style="flex-wrap:nowrap">
            <button class="btn">Buscar</button>
            <a class="btn sec" href="{{ route($def['codigo'] . '.index') }}">Limpiar</a>
            @if ($modifica && ($def['alta'] ?? true)) <a class="btn" href="{{ route($def['codigo'] . '.create') }}">{{ $def['txt']['nuevo'] }} {{ $def['singular'] }}</a> @endif
            <a class="btn sec" target="_blank" href="{{ route($def['codigo'] . '.print', request()->only(['q', ...array_map('strtolower', $def['filtros'] ?? [])])) }}">Imprimir listado</a>
        </div>
    </form>
</section>

<section class="panel scroll">
    <table>
        <thead><tr>
            <th class="{{ $def['pk_manual'] ? '' : 'num' }}" style="width:1%; white-space:nowrap">Código</th>
            @foreach ($listar as $col => $c)<th class="{{ in_array($c['tipo'], ['entero', 'decimal']) ? 'num' : '' }}">{{ $c['label'] }}</th>@endforeach
            <th><span class="sr-only">Acciones</span></th>
        </tr></thead>
        <tbody>
        @forelse ($filas as $f)
            @php($id = $f->{$def['pk']})
            <tr>
                <td class="{{ $def['pk_manual'] ? '' : 'num' }}">{{ $id }}</td>
                @foreach ($listar as $col => $c)
                    <td class="{{ in_array($c['tipo'], ['entero', 'decimal']) ? 'num' : '' }}">@if ($loop->first)<strong>{{ $valor($f, $col, $c) }}</strong>@else{{ $valor($f, $col, $c) }}@endif</td>
                @endforeach
                <td class="iconos">
                    @include('layouts._ico-abrir', ['href' => route($def['codigo'] . '.edit', $id), 'modifica' => $modifica, 'que' => "{$def['singular']} {$id}"])
                </td>
            </tr>
        @empty
            <tr><td colspan="{{ $listar->count() + 2 }}" class="info">No hay registros para esa búsqueda.</td></tr>
        @endforelse
        </tbody>
    </table>
</section>
{{ $filas->links('vendor.pagination.brand') }}
@endsection
