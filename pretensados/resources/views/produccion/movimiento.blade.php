@extends('layouts.app')
@section('title', 'Movimientos de stock')
@section('content')
@php($modifica = auth()->user()->puedeModificar('pro-movimientos'))
<h1>Movimientos de stock de artículos</h1>

@if ($errors->any())
    <div class="alert err" role="alert"><strong>Revisá estos datos:</strong>
        <ul style="margin:.4rem 0 0 1.1rem; padding:0">@foreach ($errors->all() as $e)<li>{{ $e }}</li>@endforeach</ul></div>
@endif

<section class="panel">
    <form method="GET" class="grid" style="align-items:end">
        <div class="span2"><label for="articulo-sel">Artículo</label>
            <select id="articulo-sel" name="articulo" onchange="this.form.submit()">
                <option value="">Elegí un artículo</option>
                @foreach ($articulos as $a)<option value="{{ $a->CODIGO }}" @selected($art?->CODIGO == $a->CODIGO)>{{ $a->IDENTIFICACION }} — {{ $a->DESCRIPCION }}</option>@endforeach
            </select></div>
        @if ($art)
            <div><label>Tipo de artículo</label><input value="{{ $tipo }}" readonly></div>
            <div><label>Stock actual</label><input value="{{ 0 + $stock }}" readonly></div>
        @endif
    </form>
</section>

@if ($art)
<form method="POST" action="{{ route('pro-movimientos.store') }}" autocomplete="off">
    @csrf
    <input type="hidden" name="articulo" value="{{ $art->CODIGO }}">
    <fieldset class="plano" @disabled(! $modifica)>
    <section class="panel">
        <h2>Datos del movimiento</h2>
        <div class="grid">
            <div><label for="motivo">Motivo</label>
                <select id="motivo" name="motivo" required>
                    <option value="">Elegí un motivo</option>
                    @foreach ($motivos as $m)<option value="{{ $m->IdMotivo }}" data-sentido="{{ $m->Sentido }}" @selected(old('motivo') == $m->IdMotivo)>{{ $m->Descripcion }}</option>@endforeach
                </select></div>
            <div><label>Ingreso / egreso</label>
                <div class="niveles" role="radiogroup" aria-label="Ingreso o egreso">
                    <label class="check-line"><input type="radio" name="sentido" value="E" @checked(old('sentido') === 'E')> Ingreso</label>
                    <label class="check-line"><input type="radio" name="sentido" value="S" @checked(old('sentido') === 'S')> Egreso</label>
                </div></div>
            <div><label for="cantidad">Cantidad</label><input id="cantidad" type="number" step="any" min="0" name="cantidad" value="{{ old('cantidad') }}" required></div>
            <div><label for="fecha">Fecha del movimiento</label><input id="fecha" type="date" name="fecha" value="{{ old('fecha', now()->toDateString()) }}" required></div>
            <div><label for="turno">Turno (baja por rotura)</label>
                <select id="turno" name="turno">
                    <option value="">—</option>
                    @foreach ($turnos as $t)<option value="{{ $t->CODIGO }}" @selected(old('turno') == $t->CODIGO)>{{ $t->DESCRIPCION }}</option>@endforeach
                </select></div>
            <div><label for="costo">Precio de costo</label><input id="costo" type="number" step="any" name="costo" value="{{ old('costo', $costo) }}"></div>
            <div class="span2"><label for="obs">Observaciones</label><input id="obs" name="obs" maxlength="255" value="{{ old('obs') }}"></div>
        </div>
    </section>
    </fieldset>
    <div class="actions">
        @if ($modifica)<button class="btn" id="btn-grabar-mov" data-confirmar="¿Confirma el egreso?">Grabar movimiento</button>@endif
        <a class="btn sec" href="{{ route('pro-movimientos.index') }}">Cancelar</a>
    </div>
</form>
@endif

<section class="panel scroll">
    <h2>Últimos movimientos manuales</h2>
    <table>
        <thead><tr><th>Fecha</th><th>Artículo</th><th>Motivo</th><th class="num">Cantidad</th><th>Turno</th><th>Observaciones</th></tr></thead>
        <tbody>
        @forelse ($ultimos as $m)
            <tr><td>{{ \Illuminate\Support\Carbon::parse($m->FECHA)->format('d/m/Y') }}</td><td>{{ $m->IDENTIFICACION }}</td><td>{{ $m->MOTIVO ?? $m->TIPO_MOV }}</td>
                <td class="num {{ $m->CANTIDAD < 0 ? 'tag-err' : 'tag-ok' }}">{{ 0 + $m->CANTIDAD }}</td><td>{{ $m->Turno }}</td><td>{{ $m->Observaciones }}</td></tr>
        @empty
            <tr><td colspan="6" class="info">Sin movimientos.</td></tr>
        @endforelse
        </tbody>
    </table>
</section>
@endsection

@push('scripts')
<script>
// La confirmación dice "ingreso" o "egreso" según el sentido elegido
(function () {
    const b = document.getElementById('btn-grabar-mov');
    const act = () => { if (b) b.dataset.confirmar = '¿Confirma el ' + (document.querySelector('[name=sentido]:checked')?.value === 'E' ? 'ingreso' : 'egreso') + '?'; };
    document.addEventListener('change', act);
    act();
})();
// Combo2_KeyPress del VB: el motivo propone el sentido; el turno solo se habilita para "Baja por rotura".
(function () {
    const mot = document.getElementById('motivo'); if (!mot) return;
    const turno = document.getElementById('turno');
    function aplicar() {
        const s = mot.selectedOptions[0]?.dataset.sentido;
        if (s) document.querySelector('[name=sentido][value="' + s + '"]').checked = true;
        turno.disabled = mot.value !== 'B';
        if (turno.disabled) turno.value = '';
    }
    mot.addEventListener('change', aplicar); aplicar();
})();
</script>
@endpush
