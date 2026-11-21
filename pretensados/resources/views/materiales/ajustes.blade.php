@extends('layouts.app')
@section('title', 'Ajustes de stock de materias primas')
@section('main_class', 'page ancha')
@section('content')
@php($modifica = auth()->user()->puedeModificar('mat-ajustes-stock'))
<h1>Ajustes de stock de materias primas</h1>
<p class="info">Cargá la cantidad contada de cada material. Solo se graban los que cambian; la diferencia queda como ajuste con su observación.</p>

@if ($errors->any())
    <div class="alert err" role="alert"><strong>Revisá estos datos:</strong>
        <ul style="margin:.4rem 0 0 1.1rem; padding:0">@foreach ($errors->all() as $e)<li>{{ $e }}</li>@endforeach</ul></div>
@endif

<form method="POST" action="{{ route('mat-ajustes-stock.store') }}" data-grilla="items">
    @csrf
    <fieldset class="plano" @disabled(! $modifica)>
    <section class="panel">
        <div class="grid">
            <div><label for="fecha">Fecha del ajuste</label><input id="fecha" type="date" name="fecha" value="{{ old('fecha', now()->toDateString()) }}" required></div>
            <div class="span2"><label for="obs_general">Observaciones (para todos los ajustes)</label><input id="obs_general" name="obs_general" maxlength="255" value="{{ old('obs_general') }}"></div>
        </div>
    </section>
    <section class="panel scroll">
        @include('layouts._filtro-grilla', ['tabla' => 'grilla', 'placeholder' => 'Material o tipo'])
        <table id="grilla">
            <thead><tr><th class="num">Código</th><th>Material</th><th>Tipo</th><th>Unidad</th><th class="num">Stock actual</th><th class="num">Cantidad contada</th><th class="num">Ajuste</th><th>Observación</th></tr></thead>
            <tbody>
            @foreach ($materiales as $m)
                <tr>
                    <td class="num">{{ $m->CODIGO }}</td>
                    <td><strong>{{ $m->DESCRIPCION }}</strong></td>
                    <td>{{ $m->TIPO }}</td>
                    <td>{{ $m->IdUnidad }}</td>
                    <td class="num">{{ \App\Informes\Resultado::formatear($m->CANT, 'decimal') ?: 0 }}</td>
                    <td class="num"><input type="number" step="any" min="0" class="nuevo" data-act="{{ 0 + $m->CANT }}" name="items[{{ $m->CODIGO }}][nuevo]" value="{{ old("items.{$m->CODIGO}.nuevo", 0 + $m->CANT) }}" style="width:8rem"></td>
                    <td class="num dif"></td>
                    <td><input name="items[{{ $m->CODIGO }}][obs]" maxlength="255" value="{{ old("items.{$m->CODIGO}.obs") }}"></td>
                </tr>
            @endforeach
            </tbody>
        </table>
    </section>
    </fieldset>
    <div class="actions">
        @if ($modifica)<button class="btn" onclick="return confirm('¿Confirma los ajustes de stock?')">Grabar ajustes</button>@endif
        <a class="btn sec" target="_blank" href="{{ route('mat-ajustes-stock.print') }}">Imprimir stock valorizado</a>
    </div>
</form>
@endsection

@push('scripts')
<script>
document.querySelectorAll('#grilla input.nuevo').forEach(function (i) {
    const td = i.closest('tr').querySelector('.dif');
    function calc() {
        const d = Math.round(((parseFloat(i.value) || 0) - parseFloat(i.dataset.act)) * 1000) / 1000;
        td.textContent = d === 0 ? '' : (d > 0 ? '+' : '') + d.toLocaleString('es-AR');
        td.className = 'num dif ' + (d < 0 ? 'tag-err' : (d > 0 ? 'tag-ok' : ''));
    }
    i.addEventListener('input', calc); calc();
});
</script>
@endpush
