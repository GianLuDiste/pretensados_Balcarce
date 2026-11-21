@extends('layouts.app')
@section('title', 'Producción diaria')
@section('main_class', 'page ancha')
@section('content')
@php($modifica = auth()->user()->puedeModificar('pro-produccion'))
<h1>Producción diaria</h1>

@if ($errors->any())
    <div class="alert err" role="alert"><strong>Revisá estos datos:</strong>
        <ul style="margin:.4rem 0 0 1.1rem; padding:0">@foreach ($errors->all() as $e)<li>{{ $e }}</li>@endforeach</ul></div>
@endif

<section class="panel">
    <form method="GET" class="grid" style="align-items:end">
        <div><label for="fecha-sel">Fecha</label><input id="fecha-sel" type="date" name="fecha" value="{{ $fecha }}" onchange="this.form.submit()" required></div>
        <div><label>Lote Nº</label><input value="{{ $lote ?? 'nuevo (se asigna al grabar)' }}" readonly></div>
        <div class="actions">
            @if (Route::has('pro-inf-produccion.index'))<a class="btn sec" href="{{ route('pro-inf-produccion.index', ['mes' => substr($fecha, 0, 7), 'ver' => 1]) }}">Producción del mes</a>@endif
        </div>
    </form>
    <p class="info" style="margin:.6rem 0 0">Al grabar: entra al stock lo producido y se descuentan del stock de materias primas los insumos de cada artículo.</p>
</section>

<form method="POST" action="{{ route('pro-produccion.store') }}" data-grilla="items">
    @csrf
    <input type="hidden" name="fecha" value="{{ $fecha }}">
    <fieldset class="plano" @disabled(! $modifica)>
    <section class="panel scroll">
        @include('layouts._filtro-grilla', ['tabla' => 'grilla'])
        <label class="check-line" style="margin-bottom:.6rem"><input type="checkbox" id="solo-cargados"> Ver solo los artículos con producción</label>
        <table id="grilla">
            <thead><tr><th>Artículo</th><th class="num">1º turno</th><th class="num">2º turno</th><th class="num">3º turno</th><th class="num">4º turno</th><th class="num">Total</th></tr></thead>
            <tbody>
            @foreach ($articulos as $a)
                @php($p = $prod[$a->CODIGO] ?? null)
                <tr>
                    <td><strong>{{ $a->IDENTIFICACION }}</strong> <span class="info">{{ $a->DESCRIPCION }}</span></td>
                    @foreach (['t1' => 'CANT-T1', 't2' => 'CANT-T2', 't3' => 'CANT-T3', 't4' => 'CANT-T4'] as $t => $col)
                        <td class="num"><input type="number" min="0" step="1" class="cant" name="items[{{ $a->CODIGO }}][{{ $t }}]"
                            value="{{ old("items.{$a->CODIGO}.{$t}", $p && $p->{$col} ? $p->{$col} : '') }}" style="width:5.5rem"></td>
                    @endforeach
                    <td class="num total"></td>
                </tr>
            @endforeach
            </tbody>
        </table>
    </section>
    </fieldset>
    <div class="actions">
        @if ($modifica)<button class="btn" onclick="return confirm('¿Confirma la producción del día?')">Grabar producción</button>@endif
        <span class="info" id="total-dia"></span>
    </div>
</form>
@endsection

@push('scripts')
<script>
(function () {
    const filas = [...document.querySelectorAll('#grilla tbody tr')];
    function sumar() {
        let dia = 0;
        filas.forEach(tr => {
            const t = [...tr.querySelectorAll('.cant')].reduce((s, i) => s + (parseInt(i.value) || 0), 0);
            tr.querySelector('.total').textContent = t || '';
            tr.dataset.total = t; dia += t;
        });
        document.getElementById('total-dia').textContent = 'Total del día: ' + dia + ' unidades';
    }
    document.getElementById('grilla').addEventListener('input', sumar); sumar();
    document.getElementById('solo-cargados').addEventListener('change', function () {
        filas.forEach(tr => { tr.style.display = this.checked && tr.dataset.total === '0' ? 'none' : ''; });
    });
})();
</script>
@endpush
