{{-- Actualizar costos, paso 2: comparativa vigente vs lista (CostoListaController@show).
     Lista en preparación + permiso M: costos editables, Guardar / Activar. Si no, consulta. --}}
@extends('layouts.app')
@section('title', "Lista de costos {$lista->CODIGO}")
@section('main_class', 'page ancha')
@section('content')
@php
    $pesos = fn ($v) => number_format((float) $v, 2, ',', '.');
    $pct = fn ($v) => $v === null ? '—' : ($v > 0 ? '+' : '') . number_format($v, 2, ',', '.') . ' %';
    $esVigente = $estado === 'vigente';
    $compara = $vigente && ! $esVigente;
    $etiquetas = ['vigente' => ['Vigente', 'adm'], 'preparacion' => ['En preparación', 'est-rp'], 'historica' => ['Histórica', '']];
@endphp
<a href="{{ route('pro-articulos.index', session('filtros.pro-articulos', [])) }}">← Artículos</a>
<h1 style="margin-top:.4rem">{{ $estado === 'preparacion' ? 'Actualizar costos' : 'Lista de costos' }}</h1>

@if ($errors->any())
    <div class="alert err" role="alert">
        @if ($errors->count() === 1) {{ $errors->first() }}
        @else <strong>Revisá estos datos:</strong>
            <ul style="margin:.4rem 0 0 1.1rem; padding:0">@foreach ($errors->all() as $e)<li>{{ $e }}</li>@endforeach</ul>
        @endif
    </div>
@endif

<form method="POST" action="{{ route('pro-articulos.costos.update', $lista->CODIGO) }}" data-grilla="costos" autocomplete="off" id="form-lista">
    @csrf @method('PUT')
    <section class="panel">
        <div class="cab-lista">
            @if ($editable)
                <div class="nombre-lista"><label for="nombre">Lista {{ $lista->CODIGO }}</label>
                    <input id="nombre" name="nombre" maxlength="50" required value="{{ old('nombre', $lista->DESCRIPCION) }}" style="text-transform:uppercase"></div>
            @else
                <strong class="nombre-fijo">Lista {{ $lista->CODIGO }} · {{ $lista->DESCRIPCION }}</strong>
            @endif
            <span class="badge {{ $etiquetas[$estado][1] }}">{{ $etiquetas[$estado][0] }}</span>
            <span class="info">
                Fecha {{ \Illuminate\Support\Carbon::parse($lista->FECHA)->format('d/m/Y') }}
                @if ($compara) · se compara con la vigente, {{ $vigente->CODIGO }} · {{ $vigente->DESCRIPCION }} @endif
            </span>
        </div>
        <div class="resumen">
            <div><span>Artículos</span><strong>{{ $resumen['articulos'] }}</strong></div>
            @if ($compara)
                <div><span>Suben</span><strong>{{ $resumen['suben'] }}</strong></div>
                <div><span>Bajan</span><strong>{{ $resumen['bajan'] }}</strong></div>
                <div><span>Nuevos con costo</span><strong>{{ $resumen['nuevos'] }}</strong></div>
                <div><span>Variación promedio</span><strong>{{ $pct($resumen['promedio']) }}</strong></div>
                <div><span>Mayor suba</span><strong>{{ $pct($resumen['mayor']) }}</strong></div>
            @endif
            <div><span>Sin costo</span><strong class="{{ $resumen['sinCosto'] ? 'tag-err' : '' }}">{{ $resumen['sinCosto'] }}</strong></div>
        </div>
        @if ($resumen['faltan'] && $editable)
            <p class="info" style="margin:.4rem 0 0">{{ $resumen['faltan'] }} {{ $resumen['faltan'] === 1 ? 'artículo se dio de alta' : 'artículos se dieron de alta' }} después de armar esta lista: se propone su costo vigente (marcados «agregado»).</p>
        @endif
    </section>

    <section class="panel lista comparativa">
        <div class="barra-lista">
            <label for="f-texto" class="sr-only">Buscar artículo</label>
            <input id="f-texto" type="search" placeholder="Buscar artículo">
            <label for="f-tipo" class="sr-only">Tipo de artículo</label>
            <select id="f-tipo" style="flex:0 1 13rem; width:auto">
                <option value="">Todos los tipos</option>
                @foreach ($tipos as $c => $t)<option value="{{ $c }}">{{ $t }}</option>@endforeach
            </select>
            @if ($compara)
                <label class="check-line"><input type="checkbox" id="f-umbral-si"> Solo los que cambian más de</label>
                <label for="f-umbral" class="sr-only">Porcentaje</label>
                <input id="f-umbral" type="number" min="0" step="0.5" value="5" style="width:5rem"> <span>%</span>
            @endif
            <label class="check-line"><input type="checkbox" id="f-sin"> Solo sin costo</label>
        </div>
        <div class="scroll">
        <table id="grilla-costos">
            <thead><tr>
                <th>Artículo</th><th>Tipo</th>
                @if ($compara)<th class="num">Vigente ({{ $vigente->CODIGO }})</th>@endif
                <th class="num">{{ $compara ? "Esta lista ({$lista->CODIGO})" : 'Costo' }}</th>
                @if ($compara)<th class="num">Variación</th>@endif
            </tr></thead>
            <tbody>
            @foreach ($filas as $a)
                @php($nuevo = old("costos.{$a->CODIGO}", $a->nuevo))
                <tr data-tipo="{{ $a->TIPO }}" data-actual="{{ $a->actual ?? '' }}" data-nuevo="{{ $a->nuevo ?? '' }}">
                    <td><strong>{{ $a->IDENTIFICACION }}</strong>
                        @if ($a->DESCRIPCION && $a->DESCRIPCION !== $a->IDENTIFICACION)<div class="sub-dato">{{ $a->DESCRIPCION }}</div>@endif</td>
                    <td>{{ $a->TIPO_DESC }}</td>
                    @if ($compara)<td class="num">{!! $a->actual > 0 ? e($pesos($a->actual)) : '<span class="info">sin costo</span>' !!}</td>@endif
                    <td class="num">
                        @if ($editable)
                            <input type="number" step="0.01" min="0" name="costos[{{ $a->CODIGO }}]" value="{{ $nuevo === null ? '' : round((float) $nuevo, 2) }}"
                                   class="costo" aria-label="Costo de {{ $a->IDENTIFICACION }}">
                        @else
                            {{ $nuevo > 0 ? $pesos($nuevo) : '—' }}
                        @endif
                    </td>
                    @if ($compara)
                        <td class="num var">@if ($a->falta)<span class="badge est-rp">agregado</span>@elseif (! ($a->actual > 0) && $a->nuevo > 0)<span class="badge est-pd">nuevo</span>@else{{ $pct($a->variacion) }}@endif</td>
                    @endif
                </tr>
            @endforeach
            </tbody>
        </table>
        </div>
        <div class="pie-lista"><span id="f-cuenta">{{ $filas->count() }} artículos</span></div>
    </section>

    <div class="actions">
        @if ($editable)
            <button class="btn sec" name="accion" value="guardar">Guardar sin activar</button>
            <button class="btn sec" form="form-recalcular" data-confirmar="Se vuelven a calcular todos los costos con el Sistema de Costos y se pierden las correcciones a mano. ¿Continuar?">Recalcular</button>
            <button class="btn danger" form="form-descartar" data-confirmar="¿Descartar la lista {{ $lista->CODIGO }} · {{ $lista->DESCRIPCION }}? Se borra completa.">Descartar lista</button>
            <span class="info" style="margin-left:auto">Al activarla pasa a ser el costo vigente de los {{ $resumen['articulos'] }} artículos.</span>
            <button class="btn" name="accion" value="activar" data-confirmar="¿Activar la lista {{ $lista->CODIGO }}? Sus costos pasan a ser el costo vigente de todos los artículos.">Activar lista {{ $lista->CODIGO }}</button>
        @endif
        <a class="btn sec" target="_blank" href="{{ route('pro-articulos.costos.print', $lista->CODIGO) }}">Imprimir</a>
    </div>
</form>
@if ($editable)
    <form id="form-recalcular" method="POST" action="{{ route('pro-articulos.costos.recalcular', $lista->CODIGO) }}">@csrf</form>
    <form id="form-descartar" method="POST" action="{{ route('pro-articulos.costos.destroy', $lista->CODIGO) }}">@csrf @method('DELETE')</form>
@endif
@endsection

@push('scripts')
<script>
// Filtros de la comparativa (no recargan la página, así no se pierden los costos corregidos) y variación al escribir.
(function () {
    const filas = [...document.querySelectorAll('#grilla-costos tbody tr')];
    const $ = id => document.getElementById(id);
    const texto = $('f-texto'), tipo = $('f-tipo'), umbralSi = $('f-umbral-si'), umbral = $('f-umbral'), sin = $('f-sin'), cuenta = $('f-cuenta');
    const num = v => parseFloat(String(v).replace(',', '.'));
    const costo = tr => { const i = tr.querySelector('input.costo'); return i ? num(i.value) : num(tr.dataset.nuevo); };
    const variacion = tr => { const a = num(tr.dataset.actual), n = costo(tr); return a > 0 && !isNaN(n) ? (n / a - 1) * 100 : null; };

    function filtrar() {
        const t = texto.value.trim().toLowerCase(), tp = tipo.value, u = umbralSi && umbralSi.checked ? num(umbral.value) || 0 : null;
        let n = 0;
        filas.forEach(tr => {
            const v = variacion(tr), c = costo(tr);
            const ok = (!t || tr.cells[0].textContent.toLowerCase().includes(t))
                && (!tp || tr.dataset.tipo === tp)
                && (u === null || v === null || Math.abs(v) > u)
                && (!sin.checked || !(c > 0));
            tr.hidden = !ok; if (ok) n++;
        });
        cuenta.textContent = n === filas.length ? filas.length + ' artículos' : 'Mostrando ' + n + ' de ' + filas.length + ' artículos';
    }
    [texto, umbral].forEach(el => el && el.addEventListener('input', filtrar));
    [tipo, umbralSi, sin].forEach(el => el && el.addEventListener('change', filtrar));
    texto.addEventListener('keydown', e => { if (e.key === 'Enter') e.preventDefault(); });

    // Variación en vivo al corregir un costo
    document.querySelectorAll('#grilla-costos input.costo').forEach(i => i.addEventListener('input', function () {
        const tr = i.closest('tr'), celda = tr.querySelector('td.var'), v = variacion(tr);
        if (!celda || celda.querySelector('.badge')) return;
        celda.textContent = v === null ? '—' : (v > 0 ? '+' : '') + v.toLocaleString('es-AR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + ' %';
    }));
})();
</script>
@endpush
