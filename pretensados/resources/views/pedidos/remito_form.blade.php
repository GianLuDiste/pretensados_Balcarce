@extends('layouts.app')
@section('title', $rem ? 'Remito' : 'Nuevo remito')
@section('main_class', 'page ancha')
@section('content')
@php
    $modifica = auth()->user()->puedeModificar('ped-remitos') && (! $rem || $rem->ESTADO !== 'F');
    $nro = $rem?->{'NRO-INT'};
    $enRemito = $items->whereNotNull('IdItem_OC')->keyBy('IdItem_OC');
    $otros = $items->whereNull('IdItem_OC')->values();
    $f10 = fn ($v) => $v ? substr($v, 0, 10) : '';
    $i = 0;
@endphp
<h1>{{ $rem ? "Remito Nº interno {$nro}" . ($rem->NUMERO ? " · Remito {$rem->NUMERO}" : '') : 'Nuevo remito' }}</h1>
@if ($rem && $rem->ESTADO === 'F')<div class="alert info-ro">El remito ya fue facturado: no se puede modificar ni borrar.</div>@endif
@if ($errors->any())
    <div class="alert err" role="alert"><strong>Revisá estos datos:</strong>
        <ul style="margin:.4rem 0 0 1.1rem; padding:0">@foreach ($errors->all() as $e)<li>{{ $e }}</li>@endforeach</ul></div>
@endif

@if (! $cliente)
    <section class="panel">
        <form method="GET" class="grid" style="align-items:end">
            <div class="span2"><label for="cliente-sel">Cliente</label>
                <select id="cliente-sel" name="cliente" required onchange="this.form.submit()"><option value="">Elegí el cliente</option>
                    @foreach ($clientes as $cod => $rs)<option value="{{ $cod }}">{{ $rs }}</option>@endforeach
                </select></div>
        </form>
        <p class="info" style="margin:.6rem 0 0">Al elegir el cliente se muestran los artículos pendientes de entrega de sus órdenes de compra.</p>
    </section>
@else
<form method="POST" action="{{ $rem ? route('ped-remitos.update', $nro) : route('ped-remitos.store') }}" autocomplete="off">
    @csrf
    @if ($rem) @method('PUT') @endif
    <input type="hidden" name="cliente" value="{{ $cliente }}">
    <fieldset class="plano" @disabled(! $modifica)>
    <section class="panel">
        <h2>Datos del remito · {{ $clientes[$cliente] ?? '' }}</h2>
        <div class="grid">
            <div><label for="fecha">Fecha</label><input id="fecha" type="date" name="fecha" value="{{ old('fecha', $rem ? $f10($rem->FECHA) : now()->toDateString()) }}" required></div>
            <div><label for="bultos">Bultos</label><input id="bultos" type="number" min="0" name="bultos" value="{{ old('bultos', $rem?->BULTOS) }}"></div>
            <div class="span2"><label for="transportista">Transportista</label>
                <select id="transportista" name="transportista"><option value="">—</option>
                    @foreach ($transportistas as $cod => $rs)<option value="{{ $cod }}" @selected(old('transportista', $rem?->TRANSPORTISTA) == $cod)>{{ $rs }}</option>@endforeach
                </select></div>
            <div><label for="chofer">Chofer</label><input id="chofer" name="chofer" maxlength="50" value="{{ old('chofer', $rem?->CHOFER) }}"></div>
            <div><label for="patente">Patente</label><input id="patente" name="patente" maxlength="50" value="{{ old('patente', $rem?->PATENTE) }}"></div>
            <div><label for="acoplado">Patente acoplado</label><input id="acoplado" name="acoplado" maxlength="50" value="{{ old('acoplado', $rem?->PATENTE_ACOPLADO) }}"></div>
            <div><input type="hidden" name="no_facturar" value="0">
                <label class="check-line" style="margin-top:1.6rem"><input type="checkbox" name="no_facturar" value="1" @checked(old('no_facturar', $rem?->{'NO-FACTURAR'} === 'V'))> No facturar</label></div>
        </div>
    </section>

    <section class="panel scroll">
        <h2>Artículos de órdenes de compra</h2>
        <table>
            <thead><tr><th>OC</th><th>Artículo</th><th>Destino</th><th>Entrega</th><th class="num">Pedido</th><th class="num">Pendiente</th><th class="num">Precio</th><th class="num">A entregar</th></tr></thead>
            <tbody>
            @php($ocRows = $pendientes->keyBy('ID'))
            @foreach ($enRemito as $id => $it)
                @if (! isset($ocRows[$id])) @php($ocRows[$id] = (object) ['ID' => $id, 'NRO-OC' => $it->{'NRO-OC'}, 'NUMERO' => $it->OC_NUMERO, 'ARTICULO' => $it->ARTICULO, 'IDENTIFICACION' => $it->IDENTIFICACION, 'Prod_Elaborado' => $it->Prod_Elaborado, 'DESTINO' => '', 'FEC-VTO' => null, 'CANTIDAD' => $it->CANTIDAD, 'PDTE' => 0, 'IMP-UNIT' => $it->{'IMP-UNIT'}]) @endif
            @endforeach
            @forelse ($ocRows as $p)
                @php($ya = (float) ($enRemito[$p->ID]->CANTIDAD ?? 0))
                <tr>
                    <td>{{ $p->NUMERO }}</td><td><strong>{{ $p->IDENTIFICACION }}</strong></td><td>{{ $p->DESTINO }}</td>
                    <td>{{ $p->{'FEC-VTO'} ? \Illuminate\Support\Carbon::parse($p->{'FEC-VTO'})->format('d/m/Y') : '' }}</td>
                    <td class="num">{{ $p->CANTIDAD }}</td><td class="num">{{ 0 + $p->PDTE + $ya }}</td>
                    <td class="num">{{ number_format((float) $p->{'IMP-UNIT'}, 2, ',', '.') }}</td>
                    <td class="num">
                        <input type="hidden" name="items[{{ $i }}][tipo]" value="{{ $p->Prod_Elaborado === 'S' ? 'H' : 'A' }}">
                        <input type="hidden" name="items[{{ $i }}][codigo]" value="{{ $p->ARTICULO }}">
                        <input type="hidden" name="items[{{ $i }}][id_oc]" value="{{ $p->ID }}">
                        <input type="hidden" name="items[{{ $i }}][nro_oc]" value="{{ $p->{'NRO-OC'} }}">
                        <input type="hidden" name="items[{{ $i }}][precio]" value="{{ 0 + $p->{'IMP-UNIT'} }}">
                        <input type="number" min="0" max="{{ 0 + $p->PDTE + $ya }}" step="any" name="items[{{ $i }}][cantidad]" value="{{ old("items.$i.cantidad", $ya ?: '') }}" style="width:6rem" aria-label="Cantidad a entregar de {{ $p->IDENTIFICACION }}">
                    </td>
                </tr>
                @php($i++)
            @empty
                <tr><td colspan="8" class="info">El cliente no tiene artículos pendientes de entrega en órdenes de compra.</td></tr>
            @endforelse
            </tbody>
        </table>
    </section>

    <section class="panel scroll">
        <h2>Otros artículos o materiales (sin OC)</h2>
        <table id="otros" data-items>
            <thead><tr><th>Tipo</th><th>Artículo / material</th><th class="num">Cantidad</th><th class="num">Precio</th><th class="num">Total</th><th></th></tr></thead>
            <tbody>
            @foreach ($otros as $o)
                @include('pedidos._remito_otro', ['n' => $i++, 'o' => ['tipo' => $o->Material ? 'M' : ($o->Prod_Elaborado === 'S' ? 'H' : 'A'), 'codigo' => $o->Material ?: $o->ARTICULO, 'cantidad' => 0 + $o->CANTIDAD, 'precio' => 0 + $o->{'IMP-UNIT'}]])
            @endforeach
            </tbody>
            <template>@include('pedidos._remito_otro', ['n' => '__i__', 'o' => []])</template>
        </table>
        @if ($modifica)<button type="button" class="btn sec" data-agregar="#otros" style="margin-top:.6rem">Agregar renglón</button>@endif
    </section>
    </fieldset>

    <div class="actions">
        @if ($modifica)<button class="btn">Guardar</button>@endif
        <a class="btn sec" href="{{ $volver }}">{{ $modifica ? 'Cancelar' : 'Volver' }}</a>
        @if ($rem)
            <a class="btn sec" target="_blank" href="{{ route('ped-remitos.print', $nro) }}">{{ $rem->NUMERO ? 'Imprimir' : 'Asignar número e imprimir' }}</a>
            @if ($modifica)<button class="btn danger" form="form-eliminar" onclick="return confirm('¿Confirma borrar el remito? Se devolverá el stock y lo entregado de las OC.')">Eliminar</button>@endif
        @endif
    </div>
</form>
@if ($rem)<form id="form-eliminar" method="POST" action="{{ route('ped-remitos.destroy', $nro) }}">@csrf @method('DELETE')</form>@endif
@endif
@endsection

@push('scripts')
<script>
// Renglones sin OC: el combo muestra artículos o materiales según el tipo elegido
document.getElementById('otros')?.addEventListener('change', e => {
    if (!e.target.classList.contains('tipo')) return;
    const tr = e.target.closest('tr'), esMat = e.target.value === 'M';
    tr.querySelector('.sel-art').hidden = esMat; tr.querySelector('.sel-art').disabled = esMat;
    tr.querySelector('.sel-mat').hidden = !esMat; tr.querySelector('.sel-mat').disabled = !esMat;
});
document.querySelectorAll('#otros .tipo').forEach(s => s.dispatchEvent(new Event('change', { bubbles: true })));
</script>
@endpush
