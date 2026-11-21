@extends('layouts.app')
@section('title', 'Ajustes de stock')
@section('main_class', 'page ancha')
@section('content')
@php($modifica = auth()->user()->puedeModificar('pro-ajustes-stock'))
<h1>Ajustes de stock de artículos</h1>
<p class="info">Cargá en <strong>Stock contado</strong> la cantidad real (estiba). Solo se graban los artículos que cambian; la diferencia queda registrada como ajuste con su observación.</p>

@if ($errors->any())
    <div class="alert err" role="alert"><strong>Revisá estos datos:</strong>
        <ul style="margin:.4rem 0 0 1.1rem; padding:0">@foreach ($errors->all() as $e)<li>{{ $e }}</li>@endforeach</ul></div>
@endif

<form method="POST" action="{{ route('pro-ajustes-stock.store') }}" data-grilla="items">
    @csrf
    <fieldset class="plano" @disabled(! $modifica)>
    <section class="panel">
        <div class="grid">
            <div><label for="fecha">Fecha del ajuste</label><input id="fecha" type="date" name="fecha" value="{{ old('fecha', now()->toDateString()) }}" required></div>
            <div class="span2"><label for="obs_general">Observaciones (para todos los ajustes)</label>
                <input id="obs_general" name="obs_general" maxlength="255" value="{{ old('obs_general') }}" placeholder="Ej.: recuento mensual de playa"></div>
        </div>
    </section>

    <section class="panel scroll">
        @include('layouts._filtro-grilla', ['tabla' => 'grilla'])
        <table id="grilla">
            <thead><tr><th>Artículo</th><th>Tipo</th><th class="num">Stock inicial</th><th class="num">Stock actual</th><th class="num">Stock contado</th><th class="num">Diferencia</th><th>Observación</th></tr></thead>
            <tbody>
            @foreach ($articulos as $a)
                @php($k = "items.{$a->CODIGO}")
                <tr>
                    <td><strong>{{ $a->IDENTIFICACION }}</strong><br><span class="info">{{ $a->DESCRIPCION }}</span></td>
                    <td>{{ $a->TIPO }}</td>
                    <td class="num"><input type="number" step="any" name="items[{{ $a->CODIGO }}][ini]" value="{{ old("$k.ini", 0 + $a->INI) }}" style="width:6.5rem"></td>
                    <td class="num">{{ 0 + $a->ACT }}<input type="hidden" name="items[{{ $a->CODIGO }}][act]" value="{{ 0 + $a->ACT }}"></td>
                    <td class="num"><input type="number" step="any" min="0" class="nuevo" data-act="{{ 0 + $a->ACT }}" name="items[{{ $a->CODIGO }}][nuevo]" value="{{ old("$k.nuevo", 0 + $a->ACT) }}" style="width:6.5rem"></td>
                    <td class="num dif"></td>
                    <td><input name="items[{{ $a->CODIGO }}][obs]" maxlength="255" value="{{ old("$k.obs") }}"></td>
                </tr>
            @endforeach
            </tbody>
        </table>
    </section>
    </fieldset>

    <div class="actions">
        @if ($modifica)<button class="btn" onclick="return confirm('¿Confirma los ajustes de stock?')">Grabar ajustes</button>@endif
        <a class="btn sec" target="_blank" href="{{ route('pro-ajustes-stock.print') }}">Imprimir stock valorizado</a>
    </div>
</form>
@endsection

@push('scripts')
<script>
document.querySelectorAll('#grilla input.nuevo').forEach(function (i) {
    const td = i.closest('tr').querySelector('.dif');
    function calc() {
        const d = (parseFloat(i.value) || 0) - parseFloat(i.dataset.act);
        td.textContent = d === 0 ? '' : (d > 0 ? '+' : '') + d.toLocaleString('es-AR');
        td.className = 'num dif ' + (d < 0 ? 'tag-err' : (d > 0 ? 'tag-ok' : ''));
    }
    i.addEventListener('input', calc); calc();
});
</script>
@endpush
