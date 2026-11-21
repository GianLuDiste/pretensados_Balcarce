@extends('layouts.app')
@section('title', 'Remito')
@section('content')
<h1>Remito {{ $rem->NUMERO ?: '(sin número)' }} <span class="info">(Nº interno {{ $rem->{'NRO-INT'} }})</span></h1>
<section class="panel">
    <div class="resumen">
        <div><span>Fecha</span><strong>{{ \Illuminate\Support\Carbon::parse($rem->FECHA)->format('d/m/Y') }}</strong></div>
        <div><span>Cliente</span><strong>{{ $rem->CLIENTE_NOMBRE }}</strong></div>
        <div><span>Importe</span><strong>$ {{ number_format((float) $rem->{'IMP-TOTAL'}, 2, ',', '.') }}</strong></div>
        <div><span>Estado</span><strong>{{ $rem->ESTADO === 'F' ? 'Facturado' : ($rem->{'NO-FACTURAR'} === 'V' ? 'No se factura' : 'Pendiente de facturar') }}</strong></div>
        <div><span>Transportista</span><strong>{{ $rem->TRANSP ?: '—' }}</strong></div>
        <div><span>Chofer / patente</span><strong>{{ trim($rem->CHOFER . ' ' . $rem->PATENTE) ?: '—' }}</strong></div>
    </div>
</section>
<section class="panel scroll">
    <table>
        <thead><tr><th>OC</th><th>Artículo / material</th><th class="num">Cantidad</th><th class="num">Devuelto</th><th class="num">Precio</th><th class="num">Total</th></tr></thead>
        <tbody>
        @foreach ($items as $i)
            <tr><td>{{ $i->OC_NUMERO }}</td><td>{{ $i->Material ? $i->MAT_DESC : $i->IDENTIFICACION }}</td><td class="num">{{ 0 + $i->CANTIDAD }}</td>
                <td class="num">{{ $i->Cant_devuelta ? 0 + $i->Cant_devuelta : '' }}</td>
                <td class="num">{{ number_format((float) $i->{'IMP-UNIT'}, 2, ',', '.') }}</td><td class="num">{{ number_format((float) $i->{'IMP-TOTAL'}, 2, ',', '.') }}</td></tr>
        @endforeach
        </tbody>
    </table>
</section>
<div class="actions"><a class="btn sec" href="{{ url()->previous() }}">Volver</a></div>
@endsection
