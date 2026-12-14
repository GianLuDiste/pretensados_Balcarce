@extends('layouts.app')
@section('title', 'Cotización')

@php
    $items = old('items', $form['items']);
    $v = fn ($k) => old($k, $form[$k]);
    $action = $modo === 'editar' ? route('cotizaciones.update', [$nro, $ver]) : route('cotizaciones.store');
    // Solo consulta: los datos se muestran bloqueados (fieldset disabled por sección; las pestañas siguen funcionando).
    $modifica = auth()->user()->puedeModificar('cotizaciones');
    $noModificable ??= null;   // motivo: tiene pedidos generados o está adjudicada
    $noEliminable ??= null;    // motivo: tiene pedidos generados
    $ro = ! $modifica || $noModificable !== null;
@endphp

@section('content')
<h1>
    @if ($modo === 'editar') Cotización {{ $nro }} / {{ $ver }}
    @elseif ($modo === 'version') Nueva versión de la cotización {{ $nro }} (se guardará como versión {{ $proximaVersion }})
    @else Nueva cotización @endif
</h1>

@if ($modifica && $noModificable)
    <div class="alert info-ro" role="status">{{ $noModificable }}</div>
@endif

@if ($errors->has('cotizacion'))
    <div class="alert err" role="alert">{{ $errors->first('cotizacion') }}</div>
@elseif ($errors->any())
    <div class="alert err"><strong>Revisá estos datos:</strong>
        <ul style="margin:.4rem 0 0 1.1rem; padding:0">@foreach ($errors->all() as $e)<li>{{ $e }}</li>@endforeach</ul>
    </div>
@endif

<form id="form-cotiz" method="POST" action="{{ $action }}" @class(['solo-lectura' => $ro])>
    @csrf
    @if ($modo === 'editar') @method('PUT') @endif
    @if ($modo === 'version') <input type="hidden" name="nro_cotizacion" value="{{ $nro }}"> @endif

    <section class="panel">
        <fieldset class="plano" @disabled($ro)>
        <div class="cabecera-der">
            <div><label for="fecha">Fecha</label><input id="fecha" type="date" name="fecha" value="{{ $v('fecha') }}" required></div>
            <div><label for="porc_recargo">% s/Costo (por defecto en los ítems)</label>
                <input id="porc_recargo" type="number" step="any" min="0" name="porc_recargo" value="{{ $v('porc_recargo') }}"></div>
        </div>
        </fieldset>
    </section>

    @php
        // Si hay errores en las condiciones, se abre esa pestaña para que se vean.
        $camposCond = ['id_plazo_entrega', 'lugar_entrega', 'flete', 'observaciones', 'id_forma_pago', 'obs_fpago', 'id_vigencia'];
        $tabCond = $errors->hasAny($camposCond) && ! $errors->hasAny(['id_cliente', 'contacto']);
    @endphp
    <section class="panel tabs" id="tabs-cotiz">
        <div class="tab-list" role="tablist" aria-label="Datos de la cotización">
            <button type="button" role="tab" id="tab-cliente" aria-controls="pane-cliente" aria-selected="{{ $tabCond ? 'false' : 'true' }}" tabindex="{{ $tabCond ? '-1' : '0' }}">Datos del cliente</button>
            <button type="button" role="tab" id="tab-cond" aria-controls="pane-cond" aria-selected="{{ $tabCond ? 'true' : 'false' }}" tabindex="{{ $tabCond ? '0' : '-1' }}">
                Condiciones generales @if ($errors->hasAny($camposCond))<span class="tab-alerta" title="Hay datos para revisar">!</span>@endif
            </button>
        </div>

        <div class="tab-pane" role="tabpanel" id="pane-cliente" aria-labelledby="tab-cliente" @if ($tabCond) hidden @endif>
        <fieldset class="plano" @disabled($ro)>
        <div class="grid">
            <div class="span2"><label for="id_cliente">Cliente</label>
                <select id="id_cliente" name="id_cliente" required>
                    <option value="">Elegí un cliente</option>
                    @foreach ($clientes as $cl)
                        <option value="{{ $cl->CODIGO }}" @selected($v('id_cliente') == $cl->CODIGO)
                            data-dir="{{ $cl->DIRECCION }}"
                            data-tel="{{ collect([$cl->TELEFONO, $cl->FAX])->map(fn ($t) => trim((string) $t))->filter()->implode(' / ') }}"
                            data-loc="{{ $cl->ciudad?->DESCRIPCION }}"
                            data-mail="{{ $cl->email }}" data-cp="{{ $cl->cod_postal }}"
                            data-cuit="{{ $cl->CUIT }}" data-contacto="{{ $cl->CONTACTO }}">{{ $cl->razon_social }}</option>
                    @endforeach
                </select></div>
            <div><label>Dirección</label><input id="c-dir" readonly></div>
            <div><label>Tel. / Fax</label><input id="c-tel" readonly></div>
            <div><label>Localidad</label><input id="c-loc" readonly></div>
            <div><label>Cód. postal</label><input id="c-cp" readonly></div>
            <div><label>e-Mail</label><input id="c-mail" readonly></div>
            <div><label>CUIT</label><input id="c-cuit" readonly></div>
            <div><label for="contacto">Contacto</label><input id="contacto" name="contacto" maxlength="100" value="{{ $v('contacto') }}"></div>
        </div>
        </fieldset>
        </div>

        <div class="tab-pane" role="tabpanel" id="pane-cond" aria-labelledby="tab-cond" @unless ($tabCond) hidden @endunless>
        <fieldset class="plano" @disabled($ro)>
        <div class="grid">
            <div><label for="id_plazo_entrega">Plazo de entrega</label>
                <select id="id_plazo_entrega" name="id_plazo_entrega" required>
                    <option value="">Elegí un plazo</option>
                    @foreach ($plazos as $p)<option value="{{ $p->IdPlazo }}" @selected($v('id_plazo_entrega') == $p->IdPlazo)>{{ $p->DESCRIPCION }}</option>@endforeach
                </select></div>
            <div><label for="lugar_entrega">Lugar de entrega</label><input id="lugar_entrega" name="lugar_entrega" maxlength="100" value="{{ $v('lugar_entrega') }}"></div>
            <div><label for="flete">Flete</label><input id="flete" name="flete" maxlength="100" value="{{ $v('flete') }}"></div>
            <div><label for="observaciones">Observaciones</label><input id="observaciones" name="observaciones" maxlength="100" value="{{ $v('observaciones') }}"></div>
            <div><label for="id_forma_pago">Forma de pago</label>
                <select id="id_forma_pago" name="id_forma_pago" required>
                    <option value="">Elegí una forma de pago</option>
                    @foreach ($formas as $f)<option value="{{ $f->CODIGO }}" @selected($v('id_forma_pago') == $f->CODIGO)>{{ $f->DESCRIPCION }}</option>@endforeach
                </select></div>
            <div><label for="obs_fpago">Observación de la forma de pago</label><input id="obs_fpago" name="obs_fpago" maxlength="50" value="{{ $v('obs_fpago') }}"></div>
            <div><label for="id_vigencia">Vigencia de la oferta</label>
                <select id="id_vigencia" name="id_vigencia" required>
                    <option value="">Elegí una vigencia</option>
                    @foreach ($vigencias as $vg)<option value="{{ $vg->IdVigencia }}" @selected($v('id_vigencia') == $vg->IdVigencia)>{{ $vg->DESCRIPCION }}</option>@endforeach
                </select></div>
        </div>
        </fieldset>
        </div>
    </section>

    <section class="panel">
        <h2>Ítems</h2>
        <fieldset class="plano" @disabled($ro)>
        <div class="scroll">
        <table id="tabla-items">
            <thead><tr>
                <th>#</th><th style="min-width:240px">Artículo</th><th class="num">Cant.</th><th class="num">% s/costo</th>
                <th class="num">Kgs. unit.</th><th class="num">Kgs. total</th><th class="num">Pcio. unit.</th><th class="num">Pcio. total</th>
                <th><span class="sr-only">Acciones</span></th>
            </tr></thead>
            <tbody id="items-body">
            @foreach ($items as $i => $it)
                @include('cotizaciones._item_row', ['i' => $i, 'it' => $it, 'articulos' => $articulos])
            @endforeach
            </tbody>
        </table>
        </div>
        <p><button type="button" class="btn sec" id="btn-add">Agregar ítem</button></p>
        </fieldset>
    </section>

    <section class="panel totales-panel">
        <div class="totales-info">
            <div class="kgs"><span>Kgs. total</span> <output id="t-kgs">0</output></div>
            @unless ($ro)<p class="info">Los totales se recalculan en el servidor al guardar.</p>@endunless
        </div>
        <fieldset class="plano" @disabled($ro)>
        <table class="totales" aria-label="Totales de la cotización">
            <tbody>
                <tr>
                    <th scope="row">Subtotal</th><td></td>
                    <td class="num"><output id="t-importe">0,00</output></td>
                </tr>
                <tr>
                    <th scope="row"><label for="porc_iva">% IVA</label></th>
                    <td><input id="porc_iva" type="number" step="any" min="0" name="porc_iva" value="{{ $v('porc_iva') }}" class="pct"></td>
                    <td class="num"><output id="t-iva">0,00</output></td>
                </tr>
                <tr>
                    <th scope="row"><label for="porc_iibb">% IIBB</label></th>
                    <td><input id="porc_iibb" type="number" step="any" min="0" name="porc_iibb" value="{{ $v('porc_iibb') }}" class="pct"></td>
                    <td class="num"><output id="t-iibb">0,00</output></td>
                </tr>
                <tr class="total">
                    <th scope="row">TOTAL</th><td></td>
                    <td class="num"><output id="t-total">0,00</output></td>
                </tr>
            </tbody>
        </table>
        </fieldset>
    </section>

    <div class="actions">
        @unless ($ro)
            <button class="btn">Guardar</button>
        @endunless
        <a class="btn sec" href="{{ $volver }}">{{ $ro ? 'Volver' : 'Cancelar' }}</a>
        @if ($modo === 'editar')
            @if ($modifica) <a class="btn sec" href="{{ route('cotizaciones.newVersion', [$nro, $ver]) }}">Nueva versión</a> @endif
            <a class="btn sec" target="_blank" href="{{ route('cotizaciones.print', [$nro, $ver]) }}">Imprimir</a>
            <a class="btn sec" target="_blank" href="{{ route('cotizaciones.print', [$nro, $ver, 'rentab' => 1]) }}">Imprimir con % rentabilidad</a>
            {{-- Relevamiento: las cotizaciones se convierten en pedidos con el Nº de pedido del cliente y quedan marcadas --}}
            @php($ocs = \App\Http\Controllers\Pedidos\OrdenCompraController::deCotizacion($nro, $ver))
            @foreach ($ocs as $oc)
                <a class="btn sec" href="{{ auth()->user()->puedeVer('ped-oc') ? route('ped-oc.edit', $oc->{'NRO-INT'}) : '#' }}"
                   title="Pedido generado desde esta cotización">Pedido {{ $oc->NUMERO }} ({{ \Illuminate\Support\Carbon::parse($oc->FECHA)->format('d/m/Y') }})</a>
            @endforeach
            @if (auth()->user()->puedeModificar('ped-oc'))
                <a class="btn" href="{{ route('ped-oc.desdeCotizacion', [$nro, $ver]) }}">{{ $ocs->isEmpty() ? 'Generar pedido' : 'Generar otro pedido' }}</a>
            @endif
            @if ($modifica && ! $noEliminable)
                <button class="btn danger" form="form-eliminar"
                    data-confirmar="¿Confirma la eliminación de la cotización {{ $nro }}/{{ $ver }}?">Eliminar</button>
            @endif
        @endif
    </div>
</form>

@if ($modo === 'editar')
    <form id="form-eliminar" method="POST" action="{{ route('cotizaciones.destroy', [$nro, $ver]) }}">@csrf @method('DELETE')</form>
@endif

<template id="tpl-item">
    @include('cotizaciones._item_row', ['i' => '__I__', 'it' => ['articulo'=>null,'cantidad'=>1,'porc_recargo'=>null,'kgs_unit'=>null,'pcio_unit'=>null], 'articulos' => $articulos])
</template>
@endsection

@push('scripts')
<script>
const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];
const num = v => { const n = parseFloat(v); return isNaN(n) ? 0 : n; };
let nextIndex = {{ count($items) }};

// --- Datos del cliente (DatosClte) ---
function cargarCliente() {
    const o = $('#id_cliente').selectedOptions[0];
    const d = o ? o.dataset : {};
    $('#c-dir').value = d.dir || ''; $('#c-tel').value = d.tel || ''; $('#c-loc').value = d.loc || '';
    $('#c-cp').value = d.cp || '';   $('#c-mail').value = d.mail || ''; $('#c-cuit').value = d.cuit || '';
    return d;
}
$('#id_cliente').addEventListener('change', () => { $('#contacto').value = cargarCliente().contacto || ''; });
cargarCliente();

// Forma de pago 18 = "40% adelantado para mantener oferta": sin leyenda; el resto lleva la leyenda de variación.
$('#id_forma_pago').addEventListener('change', e => {
    $('#obs_fpago').value = e.target.value === '18' ? '' : 'PRECIO SUJETO A VARIACION';
});

// --- Ítems ---
function recalcFila(row) {
    const cant = num($('.i-cant', row).value);
    $('.i-kgs-total', row).textContent = fmt(cant * num($('.i-kgs', row).value));
    $('.i-pcio-total', row).textContent = fmt(Math.round(cant * num($('.i-pcio', row).value) * 100) / 100);
    recalcTotales();
}

function recalcTotales() {
    let kgs = 0, imp = 0;
    $$('#items-body tr').forEach(r => {
        const cant = num($('.i-cant', r).value);
        kgs += Math.round(cant * num($('.i-kgs', r).value) * 100) / 100;
        imp += Math.round(cant * num($('.i-pcio', r).value) * 100) / 100;
    });
    const iva = Math.round(imp * num($('#porc_iva').value)) / 100;
    const iibb = Math.round(imp * num($('#porc_iibb').value)) / 100;
    $('#t-kgs').value = fmt(kgs);
    $('#t-importe').value = fmt(imp);
    $('#t-iva').value = fmt(iva);
    $('#t-iibb').value = fmt(iibb);
    $('#t-total').value = '$ ' + fmt(imp + iva + iibb);
}
function fmt(n, dec = 2) { return n.toLocaleString('es-AR', { minimumFractionDigits: dec, maximumFractionDigits: dec }); }

// Al entrar a un campo editable se selecciona todo su contenido: lo que se escribe reemplaza el valor.
// (Delegado en el formulario: alcanza también a los ítems que se agregan después.)
(function () {
    const editable = el => el.matches('input:not([type=checkbox]):not([type=radio]):not([type=date]):not([readonly]):not(:disabled), textarea:not([readonly]):not(:disabled)');
    let reciente = null;
    $('#form-cotiz').addEventListener('focusin', e => {
        if (!editable(e.target)) return;
        reciente = e.target;
        setTimeout(() => { try { e.target.select(); } catch (_) {} }, 0);
    });
    // El clic que da el foco no debe deshacer la selección (sí los clics siguientes, para posicionar el cursor).
    $('#form-cotiz').addEventListener('mouseup', e => {
        if (e.target === reciente) { e.preventDefault(); reciente = null; }
    });
})();

// --- Pestañas: Datos del cliente / Condiciones generales ---
(function () {
    const tabs = $$('#tabs-cotiz [role=tab]');
    function activar(tab, foco = false) {
        tabs.forEach(t => {
            const sel = t === tab;
            t.setAttribute('aria-selected', sel); t.tabIndex = sel ? 0 : -1;
            document.getElementById(t.getAttribute('aria-controls')).hidden = !sel;
        });
        if (foco) tab.focus();
    }
    tabs.forEach((t, i) => {
        t.addEventListener('click', () => activar(t));
        t.addEventListener('keydown', e => {      // flechas izquierda/derecha entre pestañas
            const d = e.key === 'ArrowRight' ? 1 : e.key === 'ArrowLeft' ? -1 : 0;
            if (d) { e.preventDefault(); activar(tabs[(i + d + tabs.length) % tabs.length], true); }
        });
    });
    // Un campo obligatorio vacío en la pestaña oculta: se muestra esa pestaña para que el navegador pueda señalarlo.
    $('#form-cotiz').addEventListener('invalid', e => {
        const pane = e.target.closest('.tab-pane');
        if (pane && pane.hidden) activar(tabs.find(t => t.getAttribute('aria-controls') === pane.id));
    }, true);
})();

async function cargarCosto(row) {
    const id = $('.i-art', row).value;
    if (!id) return null;
    const r = await fetch(`{{ url('/articulos') }}/${id}/precio`, { headers: { Accept: 'application/json' } });
    const d = await r.json();
    row.dataset.costo = d.costo;
    return d;
}

function aplicarPrecio(row) {
    const costo = num(row.dataset.costo), rec = num($('.i-rec', row).value);
    $('.i-pcio', row).value = (costo + costo * rec / 100).toFixed(2);
    recalcFila(row);
}

function renumerar() { $$('#items-body tr').forEach((r, n) => { $('.i-nro', r).textContent = n + 1; }); }

function enlazarFila(row) {
    $('.i-art', row).addEventListener('change', async () => {
        const d = await cargarCosto(row);
        if (!d) return;
        $('.i-kgs', row).value = num(d.peso).toFixed(2);
        if ($('.i-rec', row).value === '') $('.i-rec', row).value = $('#porc_recargo').value || 0;
        aplicarPrecio(row);
    });
    $('.i-rec', row).addEventListener('change', async () => {
        if (row.dataset.costo === undefined) await cargarCosto(row);
        aplicarPrecio(row);
    });
    $$('.i-cant, .i-kgs, .i-pcio', row).forEach(el => el.addEventListener('input', () => recalcFila(row)));
    // Pesos y kilos: al salir del campo se normalizan a 2 decimales
    $$('.i-pcio, .i-kgs', row).forEach(el => el.addEventListener('blur', e => {
        if (e.target.value !== '') { e.target.value = num(e.target.value).toFixed(2); recalcFila(row); }
    }));
    $('.i-del', row).addEventListener('click', () => { row.remove(); renumerar(); recalcTotales(); });
}

$('#btn-add').addEventListener('click', () => {
    const html = $('#tpl-item').innerHTML.replaceAll('__I__', nextIndex++);
    $('#items-body').insertAdjacentHTML('beforeend', html);
    const row = $('#items-body').lastElementChild;
    $('.i-rec', row).value = $('#porc_recargo').value || '';
    enlazarFila(row); renumerar(); $('.i-art', row).focus();
});

$$('#items-body tr').forEach(r => { enlazarFila(r); recalcFila(r); });
renumerar();
['#porc_iva', '#porc_iibb'].forEach(s => $(s).addEventListener('input', recalcTotales));
recalcTotales();
</script>
@endpush
