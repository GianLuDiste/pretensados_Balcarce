{{-- Artículos + costo vigente e historial (ArticuloController). Lista a la izquierda, ficha a la derecha. --}}
@extends('layouts.app')
@section('title', 'Artículos')
@section('main_class', 'page ancha')
@section('content')
@php
    $filtros = request()->except(['sel', 'nuevo', 'historial']);
    $existe = (bool) $sel;
    $abierta = $existe || $nuevo;
    $pesos = fn ($v) => number_format((float) $v, 2, ',', '.');
    $ultimaPrep = $preparacion->first();
    $old = fn ($campo, $valor) => old($campo, $valor);
@endphp
<div class="titulo-acciones">
    <h1>Artículos</h1>
    @if ($modifica)
        <a class="btn sec acento" href="{{ route('pro-articulos.costos.create') }}">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M21 12a9 9 0 1 1-3-6.7L21 8"/><path d="M21 3v5h-5"/></svg>
            Actualizar costos
        </a>
    @endif
</div>

@if ($errors->any())
    <div class="alert err" role="alert">
        @if ($errors->count() === 1) {{ $errors->first() }}
        @else <strong>Revisá estos datos:</strong>
            <ul style="margin:.4rem 0 0 1.1rem; padding:0">@foreach ($errors->all() as $e)<li>{{ $e }}</li>@endforeach</ul>
        @endif
    </div>
@endif

<div class="alert info-ro aviso-costos" role="status">
    @if ($vigente)
        <span>Costos vigentes: lista <strong>{{ $vigente->CODIGO }} · {{ $vigente->DESCRIPCION }}</strong> ({{ \Illuminate\Support\Carbon::parse($vigente->FECHA)->format('d/m/Y') }}).</span>
    @else
        <span><strong>No hay lista de costos vigente.</strong> Los artículos se cotizan con costo 0 hasta que se active una.</span>
    @endif
    @if ($ultimaPrep)
        <span>{{ $preparacion->count() === 1 ? 'Hay una lista en preparación:' : "Hay {$preparacion->count()} listas en preparación; la última es" }}
            <strong>{{ $ultimaPrep->CODIGO }} · {{ $ultimaPrep->DESCRIPCION }}</strong>.</span>
        <a href="{{ route('pro-articulos.costos.show', $ultimaPrep->CODIGO) }}">{{ $modifica ? 'Revisar y activar' : 'Ver' }} →</a>
    @endif
</div>

<div class="lista-ficha">
    <section class="panel lista">
        <form method="GET" class="barra-lista" role="search">
            <label for="q" class="sr-only">Buscar</label>
            <input id="q" name="q" value="{{ request('q') }}" placeholder="Buscar por identificación, descripción o código">
            <label for="tipo" class="sr-only">Tipo de artículo</label>
            <select id="tipo" name="tipo" style="flex:0 1 13rem; width:auto" onchange="this.form.submit()">
                <option value="">Todos los tipos</option>
                @foreach ($tipos as $c => $t)<option value="{{ $c }}" @selected((string) request('tipo') === (string) $c)>{{ $t }}</option>@endforeach
            </select>
            <button class="btn sec">Buscar</button>
            @if (request()->filled('q') || request()->filled('tipo')) <a class="btn sec" href="{{ route('pro-articulos.index') }}">Limpiar</a> @endif
            @if ($modifica) <a class="btn" href="{{ route('pro-articulos.index', $filtros + ['nuevo' => 1]) }}">+ Nuevo</a> @endif
            <a class="ico-btn borde" target="_blank" href="{{ route('pro-articulos.print', request()->only('q', 'tipo')) }}" title="Imprimir listado" aria-label="Imprimir listado">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M6 9V3h12v6"/><rect x="4" y="9" width="16" height="8" rx="2"/><path d="M7 14h10v7H7z"/></svg>
            </a>
        </form>
        <div class="scroll">
        <table>
            <thead><tr><th>Identificación</th><th>Tipo</th><th class="num">Costo vigente</th></tr></thead>
            <tbody>
            @forelse ($filas as $f)
                @php($elegida = $existe && (int) $f->CODIGO === (int) $sel->CODIGO)
                @php($c = $costos[$f->CODIGO] ?? null)
                <tr class="{{ $elegida ? 'sel' : '' }}">
                    <td>
                        <a class="fila" href="{{ route('pro-articulos.index', $filtros + ['sel' => $f->CODIGO]) }}" @if ($elegida) aria-current="true" @endif>{{ $f->IDENTIFICACION }}</a>
                        @if ($f->DESCRIPCION && $f->DESCRIPCION !== $f->IDENTIFICACION)<div class="sub-dato">{{ $f->DESCRIPCION }}</div>@endif
                    </td>
                    <td>{{ $f->TIPO_DESC }}</td>
                    <td class="num">@if ($c > 0) {{ $pesos($c) }} @else <span class="badge est-pd">Sin costo</span> @endif</td>
                </tr>
            @empty
                <tr><td colspan="3" class="info">No hay artículos para esa búsqueda.</td></tr>
            @endforelse
            </tbody>
        </table>
        </div>
        <div class="pie-lista">
            @if ($filas->hasPages()) {{ $filas->links('vendor.pagination.brand') }}
            @else {{ $filas->total() }} {{ $filas->total() === 1 ? 'artículo' : 'artículos' }} @endif
            @if ($sinCosto)
                <div>{{ $sinCosto }} {{ $sinCosto === 1 ? 'artículo sin costo' : 'artículos sin costo' }} en la lista vigente.</div>
            @endif
        </div>
    </section>

    <section class="panel ficha ficha-ancha {{ $abierta ? 'abierta' : '' }}" aria-label="Ficha del artículo">
    @if ($abierta)
        <h2>{{ $existe ? "Artículo {$sel->CODIGO} · {$sel->IDENTIFICACION}" : 'Nuevo artículo' }}</h2>
        <form method="POST" action="{{ $existe ? route('pro-articulos.update', $sel->CODIGO) : route('pro-articulos.store') }}" autocomplete="off">
            @csrf
            @if ($existe) @method('PUT') @endif
            <fieldset class="plano" @disabled(! $modifica)>
                <div class="grid-2">
                    <div><label for="identificacion">Identificación</label>
                        <input id="identificacion" name="identificacion" maxlength="50" required style="text-transform:uppercase"
                               value="{{ $old('identificacion', $sel->IDENTIFICACION ?? '') }}" @if ($nuevo) autofocus @endif></div>
                    <div><label for="tipo-art">Tipo de artículo</label>
                        <select id="tipo-art" name="tipo" required>
                            <option value="">Elegí una opción</option>
                            @foreach ($tipos as $c => $t)<option value="{{ $c }}" @selected((string) $old('tipo', $sel->TIPO ?? '') === (string) $c)>{{ $t }}</option>@endforeach
                        </select></div>
                    <div class="span2"><label for="descripcion">Descripción</label>
                        <input id="descripcion" name="descripcion" maxlength="50" value="{{ $old('descripcion', $sel->DESCRIPCION ?? '') }}"></div>
                    <div>
                        <label for="costo">Costo vigente{{ $vigente ? " (lista {$vigente->CODIGO})" : '' }}</label>
                        <input id="costo" name="costo" type="number" step="0.01" min="0" class="costo"
                               value="{{ $old('costo', $existe ? ($costoSel !== null ? round($costoSel, 2) : '') : '') }}" @disabled(! $vigente)>
                    </div>
                    <p class="info nota-costo">
                        @if (! $vigente) No hay lista vigente: el costo no se puede cargar.
                        @elseif ($existe && $costoSel === null) No está en la lista vigente: al guardar se agrega.
                        @else Se graba en la lista vigente. @endif
                    </p>
                </div>
            </fieldset>

            @if ($existe)
                <p class="info uso">
                    @if ($usos)
                        Está en uso ({{ collect($usos)->map(fn ($n, $t) => str_replace('_', ' ', $t) . ': ' . number_format($n, 0, ',', '.'))->implode(', ') }}){{ $modifica ? ', por eso no se puede eliminar' : '' }}.
                    @else
                        No tiene movimientos.
                    @endif
                </p>
            @endif

            <div class="actions">
                @if ($modifica) <button class="btn">Guardar</button> @endif
                <a class="btn sec" href="{{ route('pro-articulos.index', $filtros) }}">{{ $modifica ? 'Cancelar' : 'Cerrar' }}</a>
                @if ($existe && $modifica)
                    <button class="btn danger" form="form-eliminar" @disabled($usos)
                        data-confirmar="¿Confirma el borrado del artículo {{ $sel->IDENTIFICACION }}? También se borra de las listas de costos.">Eliminar</button>
                @endif
            </div>
        </form>
        @if ($existe && $modifica && ! $usos)
            <form id="form-eliminar" method="POST" action="{{ route('pro-articulos.destroy', $sel->CODIGO) }}">@csrf @method('DELETE')</form>
        @endif

        @if ($existe)
            <h3 class="sub-titulo">Historial de costo</h3>
            @if ($historial->filas->isEmpty())
                <p class="info">No figura en ninguna lista de costos.</p>
            @else
                <table class="historial">
                    <thead><tr><th>Lista</th><th>Fecha</th><th class="num">Costo</th><th class="num">Var.</th></tr></thead>
                    <tbody>
                    @foreach ($historial->filas as $h)
                        <tr class="{{ $h->estado }}">
                            <td><a href="{{ route('pro-articulos.costos.show', $h->CODIGO) }}">{{ $h->CODIGO }} · {{ $h->DESCRIPCION }}</a>
                                @if ($h->estado === 'vigente') <span class="badge adm">vigente</span>
                                @elseif ($h->estado === 'preparacion') <span class="badge est-rp">en preparación</span> @endif</td>
                            <td class="nowrap">{{ $h->FECHA ? \Illuminate\Support\Carbon::parse($h->FECHA)->format('d/m/Y') : '' }}</td>
                            <td class="num">{{ $pesos($h->COSTO) }}</td>
                            <td class="num {{ $h->variacion === null ? '' : ($h->variacion > 0.005 ? 'sube' : ($h->variacion < -0.005 ? 'baja' : 'igual')) }}">
                                {{ $h->variacion === null ? '—' : ($h->variacion > 0 ? '+' : '') . number_format($h->variacion, 2, ',', '.') . ' %' }}</td>
                        </tr>
                    @endforeach
                    </tbody>
                </table>
                <p class="info" style="margin:.4rem 0 0">
                    @if ($historial->todas || $historial->total <= 6) {{ $historial->total }} {{ $historial->total === 1 ? 'lista' : 'listas' }}.
                    @else Últimas 6 de {{ $historial->total }} listas · <a href="{{ route('pro-articulos.index', $filtros + ['sel' => $sel->CODIGO, 'historial' => 'todas']) }}">ver todas</a> @endif
                </p>
            @endif
        @endif
    @else
        <p class="info vacia">Elegí un artículo de la lista para ver sus datos y su historial de costo{{ $modifica ? ', o tocá «+ Nuevo» para agregar otro' : '' }}.</p>
    @endif
    </section>
</div>
@endsection
