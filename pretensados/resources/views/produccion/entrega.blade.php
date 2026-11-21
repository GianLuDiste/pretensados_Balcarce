@extends('layouts.app')
@section('title', 'Entrega de mercadería')
@section('content')
@php($modifica = auth()->user()->puedeModificar('pro-entregas'))
<h1>Entrega de mercadería</h1>
<p class="info">Registra la salida de artículos del stock (motivo «Entrega de mercadería»). Queda el destinatario y la observación en cada movimiento.</p>

@if ($errors->any())
    <div class="alert err" role="alert"><strong>Revisá estos datos:</strong>
        <ul style="margin:.4rem 0 0 1.1rem; padding:0">@foreach ($errors->all() as $e)<li>{{ $e }}</li>@endforeach</ul></div>
@endif

<form method="POST" action="{{ route('pro-entregas.store') }}" autocomplete="off">
    @csrf
    <fieldset class="plano" @disabled(! $modifica)>
    <section class="panel">
        <div class="grid">
            <div><label for="fecha">Fecha</label><input id="fecha" type="date" name="fecha" value="{{ old('fecha', now()->toDateString()) }}" required></div>
            <div class="span2"><label for="destino">Entregado a</label><input id="destino" name="destino" maxlength="150" value="{{ old('destino') }}" required placeholder="Cliente, obra, persona que retira..."></div>
            <div class="span2"><label for="obs">Observaciones</label><input id="obs" name="obs" maxlength="100" value="{{ old('obs') }}"></div>
        </div>
    </section>

    <section class="panel scroll">
        <h2>Artículos</h2>
        <table id="tabla-items">
            <thead><tr><th>Artículo</th><th class="num">Stock</th><th class="num">Cantidad</th><th><span class="sr-only">Quitar</span></th></tr></thead>
            <tbody>
            @foreach (old('items', [['articulo' => '', 'cantidad' => '']]) as $i => $it)
                <tr>
                    <td><select name="items[{{ $i }}][articulo]" class="sel-art" required>
                        <option value="">Elegí un artículo</option>
                        @foreach ($articulos as $a)<option value="{{ $a->CODIGO }}" data-stock="{{ 0 + $a->ACT }}" @selected($it['articulo'] == $a->CODIGO)>{{ $a->IDENTIFICACION }} — {{ $a->DESCRIPCION }}</option>@endforeach
                    </select></td>
                    <td class="num stock"></td>
                    <td class="num"><input type="number" step="any" min="0" name="items[{{ $i }}][cantidad]" value="{{ $it['cantidad'] }}" required style="width:7rem"></td>
                    <td class="iconos"><button type="button" class="ico-btn peligro i-del" title="Quitar renglón" aria-label="Quitar renglón">✕</button></td>
                </tr>
            @endforeach
            </tbody>
        </table>
        @if ($modifica)<button type="button" class="btn sec" id="btn-add" style="margin-top:.6rem">Agregar artículo</button>@endif
    </section>
    </fieldset>
    <div class="actions">
        @if ($modifica)<button class="btn" onclick="return confirm('¿Confirma la entrega? Se descontará del stock.')">Registrar entrega</button>@endif
    </div>
</form>

<section class="panel scroll">
    <h2>Últimas entregas</h2>
    <table>
        <thead><tr><th>Fecha</th><th>Artículo</th><th class="num">Cantidad</th><th>Entregado a / observaciones</th></tr></thead>
        <tbody>
        @forelse ($entregas as $e)
            <tr><td>{{ \Illuminate\Support\Carbon::parse($e->FECHA)->format('d/m/Y') }}</td><td>{{ $e->IDENTIFICACION }}</td><td class="num">{{ 0 - $e->CANTIDAD }}</td><td>{{ $e->Observaciones }}</td></tr>
        @empty
            <tr><td colspan="4" class="info">Todavía no hay entregas registradas.</td></tr>
        @endforelse
        </tbody>
    </table>
</section>
@endsection

@push('scripts')
<script>
(function () {
    const tb = document.querySelector('#tabla-items tbody');
    let n = tb.rows.length;
    function enlazar(tr) {
        const sel = tr.querySelector('.sel-art'), st = tr.querySelector('.stock');
        const ver = () => { st.textContent = sel.selectedOptions[0]?.dataset.stock ?? ''; };
        sel.addEventListener('change', ver); ver();
        tr.querySelector('.i-del').addEventListener('click', () => { if (tb.rows.length > 1) tr.remove(); });
    }
    [...tb.rows].forEach(enlazar);
    document.getElementById('btn-add')?.addEventListener('click', () => {
        const tr = tb.rows[0].cloneNode(true);
        tr.querySelectorAll('[name]').forEach(el => { el.name = el.name.replace(/items\[\d+\]/, 'items[' + n + ']'); el.value = ''; });
        n++; tb.appendChild(tr); enlazar(tr); tr.querySelector('select').focus();
    });
})();
</script>
@endpush
