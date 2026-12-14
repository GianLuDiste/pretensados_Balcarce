@extends('layouts.app')
@section('title', $oc && $oc->{'NRO-INT'} ? 'Pedido de cliente' : 'Nuevo pedido de cliente')
@section('main_class', 'page ancha')
@section('content')
@php
    $modifica = auth()->user()->puedeModificar('ped-oc');
    $nro = $oc?->{'NRO-INT'};
    $estados = \App\Http\Controllers\Pedidos\OrdenCompraController::ESTADOS;
    $conRemitos = \App\Models\Acceso::estaHabilitado('ped-remitos');   // sin remitos no se muestra lo entregado
    $v = fn ($campo, $col, $def = null) => old($campo, $oc?->{$col} ?? $def);
    $filas = old('items', $renglones->map(fn ($r) => ['id' => $r->ID, 'articulo' => $r->ARTICULO, 'destino' => $r->DESTINO,
        'fecha' => $r->{'FEC-VTO'} ? substr($r->{'FEC-VTO'}, 0, 10) : ($oc?->{'FEC-ENT'} ? substr($oc->{'FEC-ENT'}, 0, 10) : ''),
        'cantidad' => $r->CANTIDAD, 'precio' => 0 + $r->{'IMP-UNIT'}, 'entregado' => (int) $r->{'CANT-ENT'}])->all());
@endphp
<h1>{{ $nro ? "Pedido de cliente – Nº interno {$nro}" : 'Nuevo pedido de cliente' }}</h1>
@if ($cotizacion)
    <p class="info">Generada desde la cotización
        @if (auth()->user()->puedeVer('cotizaciones'))<a href="{{ route('cotizaciones.edit', [$cotizacion->Nro_Cotizacion, $cotizacion->Version]) }}">{{ $cotizacion->Nro_Cotizacion }}/{{ $cotizacion->Version }}</a>
        @else {{ $cotizacion->Nro_Cotizacion }}/{{ $cotizacion->Version }} @endif
        del {{ $cotizacion->Fecha?->format('d/m/Y') }}.</p>
@endif

@if ($errors->any())
    <div class="alert err" role="alert"><strong>Revisá estos datos:</strong>
        <ul style="margin:.4rem 0 0 1.1rem; padding:0">@foreach ($errors->all() as $e)<li>{{ $e }}</li>@endforeach</ul></div>
@endif

<form method="POST" action="{{ $nro ? route('ped-oc.update', $nro) : route('ped-oc.store') }}" autocomplete="off">
    @csrf
    @if ($nro) @method('PUT') @endif
    <input type="hidden" name="nro_cotizacion" value="{{ $v('nro_cotizacion', 'Nro_Cotizacion') }}">
    <input type="hidden" name="version_cotizacion" value="{{ $v('version_cotizacion', 'Version_Cotizacion') }}">
    <fieldset class="plano" @disabled(! $modifica)>
    <section class="panel">
        <h2>Datos del pedido</h2>
        <div class="grid">
            <div class="span2 min0"><label for="cliente">Cliente</label>
                <select id="cliente" name="cliente" required>
                    <option value="">Elegí un cliente</option>
                    @foreach ($clientes as $c)
                        <option value="{{ $c->CODIGO }}" data-loc="{{ $c->LOCALIDAD }}" data-info="{{ trim($c->DIRECCION . ' · Tel. ' . $c->TELEFONO . ' · ' . $c->IVA . ' · CUIT ' . $c->CUIT, ' ·') }}"
                            @selected($v('cliente', 'CLIENTE') == $c->CODIGO)>{{ $c->{'RAZON-SOCIAL'} }}</option>
                    @endforeach
                </select>
                <p class="info una-linea" id="cli-info" style="margin:.25rem 0 0"></p></div>
            <div><label for="numero">Nº de pedido del cliente</label><input id="numero" name="numero" maxlength="50" value="{{ $v('numero', 'NUMERO') }}" required @if (! $nro) autofocus @endif></div>
            <div><label for="fecha">Fecha del pedido</label><input id="fecha" type="date" name="fecha" value="{{ $v('fecha', 'FECHA') ? substr($v('fecha', 'FECHA'), 0, 10) : now()->toDateString() }}" required></div>
            <div><label for="fecha_entrega">Fecha de entrega</label><input id="fecha_entrega" type="date" name="fecha_entrega" value="{{ $v('fecha_entrega', 'FEC-ENT') ? substr($v('fecha_entrega', 'FEC-ENT'), 0, 10) : '' }}"></div>
            <div><label for="forma_pago">Condición de pago</label>
                <select id="forma_pago" name="forma_pago" required>
                    <option value="">Elegí una condición</option>
                    @foreach ($formas as $cod => $txt)<option value="{{ $cod }}" @selected($v('forma_pago', 'FORMA-PAGO') == $cod)>{{ $txt }}</option>@endforeach
                </select></div>
            @if ($nro)<div><label>Estado</label><input value="{{ $estados[$oc->ESTADO] ?? $oc->ESTADO }}" readonly></div>@endif
            @if (! $nro && $cotizacion)
                <div><input type="hidden" name="adjudicar" value="0">
                    <label class="check-line" style="margin-top:1.6rem"><input type="checkbox" name="adjudicar" value="1" @checked(old('adjudicar', true))> Marcar la cotización como Adjudicada Total</label></div>
            @endif
        </div>
    </section>

    <section class="panel scroll">
        <h2>Artículos solicitados</h2>
        <p class="info" style="margin-top:0">Cada renglón tiene su destino y fecha de entrega.@if ($conRemitos) Lo entregado se actualiza con los remitos.@endif</p>
        <table id="items" class="grilla-oc" data-items>
            <colgroup><col><col class="c-destino"><col class="c-fecha"><col class="c-cant"><col class="c-precio"><col class="c-total">@if ($conRemitos)<col class="c-ent">@endif<col class="c-quitar"></colgroup>
            <thead><tr><th>Artículo</th><th>Destino</th><th>Fecha entrega</th><th>Cantidad</th><th>Precio unit.</th><th>Total</th>@if ($conRemitos)<th>Entregado</th>@endif<th><span class="sr-only">Quitar</span></th></tr></thead>
            <tbody>
            @foreach ($filas as $i => $f)
                @include('pedidos._oc_fila', ['i' => $i, 'f' => $f])
            @endforeach
            </tbody>
            <template>@include('pedidos._oc_fila', ['i' => '__i__', 'f' => []])</template>
        </table>
        @if ($modifica)<button type="button" class="btn sec" data-agregar="#items" style="margin-top:.6rem">Agregar artículo</button>@endif
        <p style="text-align:right; margin:.6rem 0 0"><strong>Total $ <span data-total="#items"></span></strong></p>
    </section>
    </fieldset>

    <div class="actions">
        @if ($modifica)<button class="btn">Guardar</button>@endif
        <a class="btn sec" href="{{ $volver }}">{{ $modifica ? 'Cancelar' : 'Volver' }}</a>
        @if ($nro && $modifica && $oc->ESTADO === 'P')
            <button class="btn danger" form="form-eliminar" data-confirmar="¿Confirma borrar el pedido {{ $oc->NUMERO }}?">Eliminar</button>
        @endif
    </div>
</form>
@if ($nro)<form id="form-eliminar" method="POST" action="{{ route('ped-oc.destroy', $nro) }}">@csrf @method('DELETE')</form>@endif
@endsection

@push('scripts')
<script>
(function () {
    const s = document.getElementById('cliente'), p = document.getElementById('cli-info');
    const ver = () => { p.textContent = p.title = s.selectedOptions[0]?.dataset.info || ''; };
    s.addEventListener('change', ver); ver();
    // Renglones nuevos: proponen la localidad del cliente y la fecha de entrega del pedido
    document.querySelector('[data-agregar="#items"]')?.addEventListener('click', () => setTimeout(() => {
        const tr = document.querySelector('#items tbody tr:last-child');
        const d = tr.querySelector('.destino'), f = tr.querySelector('.fecha');
        if (d && !d.value) d.value = s.selectedOptions[0]?.dataset.loc || '';
        if (f && !f.value) f.value = document.getElementById('fecha_entrega').value;
    }));
    if (!document.querySelector('#items tbody tr')) document.querySelector('[data-agregar="#items"]')?.click();
    // Las fechas de entrega no pueden ser anteriores a la fecha del pedido: el calendario no las ofrece
    const fOc = document.getElementById('fecha');
    const minimo = () => document.querySelectorAll('#fecha_entrega, #items .fecha').forEach(i => { i.min = fOc.value; });
    fOc.addEventListener('change', minimo); minimo();
    document.querySelector('[data-agregar="#items"]')?.addEventListener('click', () => setTimeout(minimo));
    // Cantidad menor a lo entregado: mensaje propio en lugar del genérico del navegador
    const tabla = document.getElementById('items');
    tabla.addEventListener('invalid', e => {
        const c = e.target, ent = +(c.dataset.entregado || 0);
        if (c.matches('[data-cant]') && ent > 0 && c.validity.rangeUnderflow) {
            c.setCustomValidity('No puede ser menor que lo entregado. Ya se entregaron ' + ent + ' unidades, así que tiene que ser ' + ent + ' o más.');
        }
    }, true);
    tabla.addEventListener('input', e => { if (e.target.matches('[data-cant]')) e.target.setCustomValidity(''); });
})();
</script>
@endpush
