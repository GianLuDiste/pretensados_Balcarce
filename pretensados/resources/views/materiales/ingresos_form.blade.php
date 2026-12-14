@extends('layouts.app')
@section('title', $rem ? 'Remito de proveedor' : 'Nuevo ingreso de materia prima')
@section('main_class', 'page ancha')
@section('content')
@php
    $modifica = auth()->user()->puedeModificar('mat-ingreso');
    $nro = $rem?->{'NRO-INT'};
    $oc ??= null;               // generado desde una OC de Compras: renglones de la OC con lo pedido y lo recibido
    $renglonesOc ??= collect();
    $nroOc = $oc ? sprintf('%08d', $oc->NroCbte) : null;
    $filas = old('items', $items->map(fn ($i) => ['material' => $i->MATERIAL, 'unidad' => $i->IdUnidad, 'cantidad' => 0 + $i->CANTIDAD, 'precio' => 0 + $i->{'IMP-UNIT'}])->all());
@endphp
<h1>{{ $rem ? "Remito de proveedor – Nº interno {$nro}" : 'Nuevo ingreso de materia prima' }}{{ $oc ? " (OC Nº {$nroOc})" : '' }}</h1>

@if ($errors->has('oc'))
    <div class="alert err" role="alert">{{ $errors->first('oc') }}</div>
@elseif ($errors->any())
    <div class="alert err" role="alert"><strong>Revisá estos datos:</strong>
        <ul style="margin:.4rem 0 0 1.1rem; padding:0">@foreach ($errors->all() as $e)<li>{{ $e }}</li>@endforeach</ul></div>
@endif

<form method="POST" action="{{ $rem ? route('mat-ingreso.update', $nro) : route('mat-ingreso.store') }}" autocomplete="off">
    @csrf
    @if ($rem) @method('PUT') @endif
    @if ($oc && ! $rem)<input type="hidden" name="id_oc" value="{{ $oc->IdOC }}">@endif
    <fieldset class="plano" @disabled(! $modifica)>
    <section class="panel">
        <h2>Datos del remito</h2>
        <div class="grid">
            <div class="span2"><label for="proveedor">Proveedor</label>
                {{-- Desde una OC el proveedor es el de la OC y no se cambia --}}
                <select id="proveedor" @unless ($oc) name="proveedor" @endunless required @disabled($oc)>
                    <option value="">Elegí un proveedor</option>
                    @foreach ($proveedores as $p)
                        <option value="{{ $p->CODIGO }}" data-info="{{ trim($p->DIRECCION . ' · Tel. ' . $p->TELEFONO . ' · CUIT ' . $p->CUIT, ' ·') }}"
                            @selected(old('proveedor', $oc?->IdProveedor ?? $rem?->PROVEEDOR) == $p->CODIGO)>{{ $p->{'RAZON-SOCIAL'} }}</option>
                    @endforeach
                </select>
                <p class="info" id="prov-info" style="margin:.25rem 0 0"></p></div>
            <div><label for="numero">Nº de remito impreso</label><input id="numero" type="number" min="0" name="numero" value="{{ old('numero', $rem?->NUMERO) }}"></div>
            <div><label for="fecha">Fecha</label><input id="fecha" type="date" name="fecha" value="{{ old('fecha', $rem ? substr($rem->FECHA, 0, 10) : now()->toDateString()) }}" required></div>
            <div><label for="bultos">Bultos</label><input id="bultos" type="number" min="0" name="bultos" value="{{ old('bultos', $rem?->BULTOS) }}"></div>
        </div>
    </section>

    @if ($oc)
    <section class="panel scroll">
        <h2>Materiales de la OC Nº {{ $nroOc }}</h2>
        <p class="info" style="margin-top:0">En «Recibido» cargá lo que llegó en este remito (0 si no llegó). Si cada renglón llega a lo pedido, la OC pasa a Recibida Total; si no, a Recibida Parcial.</p>
        <table id="items" data-items>
            <thead><tr><th>Materia prima</th><th>Unidad</th><th class="num">Pedido</th><th class="num">Recibido antes</th><th class="num">Recibido</th><th class="num">Precio unitario</th><th class="num">Total</th></tr></thead>
            <tbody>
            @foreach ($renglonesOc as $n => $ro)
                <tr>
                    <td>{{ $ro->DESCRIPCION ?? $ro->Observaciones }}<input type="hidden" name="items[{{ $n }}][renglon]" value="{{ $ro->Nro_Renglon }}"></td>
                    <td>{{ $ro->UNIDAD_MAT ?? $ro->IdUnidad }}</td>
                    <td class="num">{{ 0 + $ro->Cantidad }}</td>
                    <td class="num">{{ 0 + $ro->RECIBIDO_OTROS }}</td>
                    <td class="num"><input type="number" step="any" min="0" name="items[{{ $n }}][cantidad]" data-cant
                        value="{{ old("items.{$n}.cantidad", 0 + $ro->RECIBIDO) }}" required style="width:7rem" aria-label="Recibido de {{ $ro->DESCRIPCION }}"></td>
                    <td class="num"><input type="number" step="any" min="0" name="items[{{ $n }}][precio]" data-precio
                        value="{{ old("items.{$n}.precio", 0 + $ro->PRECIO) }}" style="width:8rem" aria-label="Precio unitario de {{ $ro->DESCRIPCION }}"></td>
                    <td class="num" data-subtotal></td>
                </tr>
            @endforeach
            </tbody>
        </table>
        <p style="text-align:right; margin:.6rem 0 0"><strong>Total $ <span data-total="#items"></span></strong></p>
    </section>
    @else
    <section class="panel scroll">
        <h2>Materiales entregados</h2>
        <table id="items" data-items>
            <thead><tr><th>Material</th><th>Unidad</th><th class="num">Cantidad</th><th class="num">Precio unitario</th><th class="num">Total</th><th><span class="sr-only">Quitar</span></th></tr></thead>
            <tbody>
            @foreach ($filas as $i => $f)
                @include('materiales._ingreso_fila', ['i' => $i, 'f' => $f])
            @endforeach
            </tbody>
            <template>@include('materiales._ingreso_fila', ['i' => '__i__', 'f' => []])</template>
        </table>
        @if ($modifica)<button type="button" class="btn sec" data-agregar="#items" style="margin-top:.6rem">Agregar material</button>@endif
        <p style="text-align:right; margin:.6rem 0 0"><strong>Total $ <span data-total="#items"></span></strong></p>
    </section>
    @endif
    </fieldset>

    <div class="actions">
        @if ($modifica)<button class="btn">Guardar</button>@endif
        <a class="btn sec" href="{{ $volver }}">{{ $modifica ? 'Cancelar' : 'Volver' }}</a>
        @if ($oc && auth()->user()->puedeVer('cmp-oc'))<a class="btn sec" href="{{ route('cmp-oc.edit', $oc->IdOC) }}">Ver OC Nº {{ $nroOc }}</a>@endif
        @if ($rem && $modifica)
            <button class="btn danger" form="form-eliminar" data-confirmar="¿Confirma borrar el remito Nº {{ $rem->NUMERO ?: $nro }}? Se descontará del stock.">Eliminar</button>
        @endif
    </div>
</form>
@if ($rem)<form id="form-eliminar" method="POST" action="{{ route('mat-ingreso.destroy', $nro) }}">@csrf @method('DELETE')</form>@endif
@endsection

@push('scripts')
<script>
(function () {
    const s = document.getElementById('proveedor'), p = document.getElementById('prov-info');
    const ver = () => { p.textContent = s.selectedOptions[0]?.dataset.info || ''; };
    s.addEventListener('change', ver); ver();
    if (!document.querySelector('#items tbody tr')) document.querySelector('[data-agregar="#items"]')?.click();
})();
</script>
@endpush
