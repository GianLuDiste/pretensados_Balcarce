@extends('layouts.app')
@section('title', $oc->IdOC ? 'Orden de compra a proveedor' : 'Nueva orden de compra a proveedor')
@section('main_class', 'page ancha')
@section('content')
@php
    $modifica = auth()->user()->puedeModificar('cmp-oc');
    $f10 = fn ($v) => $v ? substr($v, 0, 10) : '';
    $filas = old('items', $items->map(fn ($i) => ['detalle' => $i->Observaciones, 'unidad' => $i->IdUnidad, 'cantidad' => 0 + $i->Cantidad,
        'precio' => 0 + $i->Precio_Unitario, 'iva' => 0 + $i->Porc_IVA, 'recepcion' => $f10($i->Fecha_Recepcion)])->all());
@endphp
<h1>{{ $oc->IdOC ? 'Orden de compra Nº ' . sprintf('%08d', $oc->NroCbte) : 'Nueva orden de compra a proveedor' }}</h1>

@if ($errors->any())
    <div class="alert err" role="alert"><strong>Revisá estos datos:</strong>
        <ul style="margin:.4rem 0 0 1.1rem; padding:0">@foreach ($errors->all() as $e)<li>{{ $e }}</li>@endforeach</ul></div>
@endif

<form method="POST" action="{{ $oc->IdOC ? route('cmp-oc.update', $oc->IdOC) : route('cmp-oc.store') }}" autocomplete="off">
    @csrf
    @if ($oc->IdOC) @method('PUT') @endif
    <fieldset class="plano" @disabled(! $modifica)>
    <section class="panel">
        <h2>Datos de la orden</h2>
        <div class="grid">
            <div><label for="nro">Nº de OC</label><input id="nro" value="{{ $oc->NroCbte }}" readonly
                @unless ($oc->IdOC) title="Número propuesto: el definitivo se asigna al guardar" aria-describedby="nro-ayuda" @endunless>
                @unless ($oc->IdOC)<small id="nro-ayuda" class="info">Se asigna al guardar.</small>@endunless</div>
            <div class="span2"><label for="proveedor">Proveedor</label>
                <select id="proveedor" name="proveedor" required><option value="">Elegí un proveedor</option>
                    @foreach ($proveedores as $cod => $rs)<option value="{{ $cod }}" @selected(old('proveedor', $oc->IdProveedor) == $cod)>{{ $rs }}</option>@endforeach
                </select></div>
            <div><label for="cond_compra">Condición de compra</label>
                <select id="cond_compra" name="cond_compra" required><option value="">Elegí una condición</option>
                    @foreach ($formas as $cod => $txt)<option value="{{ $cod }}" @selected(old('cond_compra', $oc->IdCondCpra) == $cod)>{{ $txt }}</option>@endforeach
                </select></div>
            <div><label for="forma_pago">Forma de pago</label><input id="forma_pago" name="forma_pago" maxlength="56" value="{{ old('forma_pago', $oc->FormaPago) }}"></div>
            <div class="span2"><label for="lugar_entrega">Lugar de entrega</label><input id="lugar_entrega" name="lugar_entrega" maxlength="80" value="{{ old('lugar_entrega', $oc->LugarEntrega) }}"></div>
        </div>
        <div class="grid" style="margin-top:.85rem">
            <div><label for="fecha">Emisión</label><input id="fecha" type="date" name="fecha" value="{{ old('fecha', $f10($oc->Fecha)) }}" required></div>
            <div><label for="fecha_vigencia">Vigencia</label><input id="fecha_vigencia" type="date" name="fecha_vigencia" value="{{ old('fecha_vigencia', $f10($oc->Fecha_Vigencia)) }}" required></div>
            <div><label for="fecha_aprobacion">Aprobación</label><input id="fecha_aprobacion" type="date" name="fecha_aprobacion" value="{{ old('fecha_aprobacion', $f10($oc->Fecha_Aprobacion)) }}" required></div>
            <div><label for="fecha_recepcion">Recepción</label><input id="fecha_recepcion" type="date" name="fecha_recepcion" value="{{ old('fecha_recepcion', $f10($oc->Fecha_Recepcion)) }}" required></div>
            <div><label for="fecha_cierre">Cierre</label><input id="fecha_cierre" type="date" name="fecha_cierre" value="{{ old('fecha_cierre', $f10($oc->Fecha_Cierre)) }}" required></div>
        </div>
    </section>

    <section class="panel scroll">
        <h2>Renglones</h2>
        <table id="items" data-items>
            <thead><tr><th>Descripción</th><th>Unidad</th><th class="num">Cantidad</th><th class="num">Precio unit.</th><th class="num">% IVA</th><th class="num">Subtotal</th><th>Recepción</th><th><span class="sr-only">Quitar</span></th></tr></thead>
            <tbody>@foreach ($filas as $i => $f) @include('compras._oc_fila', ['i' => $i, 'f' => $f]) @endforeach</tbody>
            <template>@include('compras._oc_fila', ['i' => '__i__', 'f' => ['iva' => 21]])</template>
        </table>
        @if ($modifica)<button type="button" class="btn sec" data-agregar="#items" style="margin-top:.6rem">Agregar renglón</button>@endif
        <p style="text-align:right; margin:.6rem 0 0">Subtotal $ <strong data-total="#items"></strong> · IVA $ <strong id="tot-iva"></strong> · <strong>Total $ <span id="tot-total"></span></strong></p>
    </section>

    <section class="panel">
        <div class="grid">
            <div class="span2"><label for="comentarios">Comentarios</label><textarea id="comentarios" name="comentarios" rows="2">{{ old('comentarios', $oc->Comentarios) }}</textarea></div>
            <div><label for="confecciono">Confeccionó</label><input id="confecciono" name="confecciono" maxlength="50" value="{{ old('confecciono', $oc->Confecciono) }}"></div>
            <div><label for="retiro">Retiró</label><input id="retiro" name="retiro" maxlength="50" value="{{ old('retiro', $oc->Retiro) }}"></div>
            <div><label for="autorizo">Autorizó</label><input id="autorizo" name="autorizo" maxlength="50" value="{{ old('autorizo', $oc->Autorizo) }}"></div>
        </div>
    </section>
    </fieldset>

    <div class="actions">
        @if ($modifica)<button class="btn">Guardar</button>@endif
        <a class="btn sec" href="{{ $volver }}">{{ $modifica ? 'Cancelar' : 'Volver' }}</a>
        @if ($oc->IdOC)
            <a class="btn sec" target="_blank" href="{{ route('cmp-oc.print', $oc->IdOC) }}">Imprimir</a>
            @if ($modifica)<button class="btn danger" form="form-eliminar" data-confirmar="¿Confirma borrar la OC {{ $oc->NroCbte }}?">Eliminar</button>@endif
        @endif
    </div>
</form>
@if ($oc->IdOC)<form id="form-eliminar" method="POST" action="{{ route('cmp-oc.destroy', $oc->IdOC) }}">@csrf @method('DELETE')</form>@endif
@endsection

@push('scripts')
<script>
(function () {
    const t = document.getElementById('items');
    const fmt = v => v.toLocaleString('es-AR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    t.addEventListener('items:total', e => {
        let iva = 0;
        t.querySelectorAll('tbody tr').forEach(tr => {
            const c = parseFloat(tr.querySelector('[data-cant]').value) || 0, p = parseFloat(tr.querySelector('[data-precio]').value) || 0, a = parseFloat(tr.querySelector('.iva').value) || 0;
            iva += c * p * a / 100;
        });
        document.getElementById('tot-iva').textContent = fmt(iva);
        document.getElementById('tot-total').textContent = fmt(e.detail + iva);
    });
    t.dispatchEvent(new Event('input'));

    // Fechas: ninguna puede ser anterior a la emisión. La recepción de cada renglón toma por defecto la de la cabecera
    // (y la sigue mientras no se la cambie a mano).
    const emision = document.getElementById('fecha'), recep = document.getElementById('fecha_recepcion');
    const minimo = () => document.querySelectorAll('#fecha_vigencia, #fecha_aprobacion, #fecha_recepcion, #fecha_cierre, #items .recepcion')
        .forEach(i => { i.min = emision.value; });
    let recepAnterior = recep.value;
    emision.addEventListener('change', minimo);
    recep.addEventListener('change', () => {
        t.querySelectorAll('tbody .recepcion').forEach(i => { if (!i.value || i.value === recepAnterior) i.value = recep.value; });
        recepAnterior = recep.value;
    });
    document.querySelector('[data-agregar="#items"]')?.addEventListener('click', () => {
        const i = t.querySelector('tbody tr:last-child .recepcion');
        if (i && !i.value) i.value = recep.value;
        minimo();
    });
    minimo();
    if (!t.querySelector('tbody tr')) document.querySelector('[data-agregar="#items"]')?.click();
})();
</script>
@endpush
