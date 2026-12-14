@extends('layouts.print', ['titulo' => 'ORDEN DE COMPRA', 'subtitulo' => 'Nº ' . sprintf('%08d', $oc->NroCbte) . ' · ' . \Illuminate\Support\Carbon::parse($oc->Fecha)->format('d/m/Y')
    . ($oc->IdStatus !== null && (int) $oc->IdStatus === \App\Support\EstadoOc::ANULADA ? ' · ANULADA' : ''), 'vertical' => true, 'volver' => route('cmp-oc.index')])
@section('content')
@php($f = fn ($v) => $v ? \Illuminate\Support\Carbon::parse($v)->format('d/m/Y') : '')
<table>
    <tr><th style="width:18%">Proveedor</th><td colspan="3"><strong>{{ $oc->PROVEEDOR }}</strong></td></tr>
    <tr><th>Dirección</th><td>{{ $oc->PRV_DIRECCION }}</td><th style="width:14%">Teléfono</th><td>{{ $oc->PRV_TELEFONO }}</td></tr>
    <tr><th>CUIT</th><td>{{ $oc->PRV_CUIT }}</td><th>IVA</th><td>{{ $oc->PRV_IVA }}</td></tr>
    <tr><th>Condición de compra</th><td>{{ $oc->COND_COMPRA }}</td><th>Forma de pago</th><td>{{ $oc->FormaPago }}</td></tr>
    <tr><th>Lugar de entrega</th><td>{{ $oc->LugarEntrega }}</td><th>Recepción</th><td>{{ $f($oc->Fecha_Recepcion) }}</td></tr>
</table>
<table>
    <thead><tr><th>#</th><th class="r">Cantidad</th><th>Unidad</th><th>Descripción</th><th class="r">P. unitario</th><th class="r">% IVA</th><th class="r">P. unit. c/IVA</th><th class="r">Total</th></tr></thead>
    <tbody>
    @foreach ($items as $i)
        <tr><td>{{ $i->Nro_Renglon }}</td><td class="r">{{ 0 + $i->Cantidad }}</td><td>{{ $i->IdUnidad }}</td><td>{{ $i->Observaciones }}</td>
            <td class="r">{{ number_format((float) $i->Precio_Unitario, 2, ',', '.') }}</td><td class="r">{{ 0 + $i->Porc_IVA }}</td>
            <td class="r">{{ number_format((float) $i->PrecioUnitario_Net, 2, ',', '.') }}</td><td class="r">{{ number_format((float) $i->Precio_Total_Neto, 2, ',', '.') }}</td></tr>
    @endforeach
    <tr class="tot"><td colspan="7">Subtotal</td><td class="r">{{ number_format((float) $oc->Importe_Total_OC, 2, ',', '.') }}</td></tr>
    <tr class="tot"><td colspan="7">IVA</td><td class="r">{{ number_format((float) $oc->Importe_Total_IVA, 2, ',', '.') }}</td></tr>
    <tr class="tot"><td colspan="7">Total</td><td class="r">{{ number_format((float) $oc->Total_Neto, 2, ',', '.') }}</td></tr>
    </tbody>
</table>
<p>Son: <strong>{{ $letras }}</strong></p>
@if ($oc->Comentarios)<p>Comentarios: {{ $oc->Comentarios }}</p>@endif
<table style="margin-top:2.5rem">
    <tr><td class="c" style="width:33%; border:0; border-top:1px solid #000">Confeccionó: {{ $oc->Confecciono }}</td>
        <td class="c" style="width:33%; border:0; border-top:1px solid #000">Retiró: {{ $oc->Retiro }}</td>
        <td class="c" style="border:0; border-top:1px solid #000">Autorizó: {{ $oc->Autorizo }}</td></tr>
</table>
@endsection
