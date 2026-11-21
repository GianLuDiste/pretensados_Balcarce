@extends('layouts.print', ['titulo' => 'REMITO', 'subtitulo' => 'Nº ' . ($rem->NUMERO ? sprintf('%08d', $rem->NUMERO) : '(sin número)') . ' · ' . \Illuminate\Support\Carbon::parse($rem->FECHA)->format('d/m/Y'), 'vertical' => true, 'volver' => route('ped-remitos.edit', $rem->{'NRO-INT'})])
@section('content')
@for ($copia = 1; $copia <= $copias; $copia++)
<div style="{{ $copia > 1 ? 'page-break-before:always' : '' }}">
<table>
    <tr><th style="width:18%">Señor/es</th><td colspan="3"><strong>{{ $rem->CLIENTE_NOMBRE }}</strong></td></tr>
    <tr><th>Domicilio</th><td>{{ $rem->CLI_DIRECCION }}</td><th style="width:12%">Localidad</th><td>{{ trim($rem->CLI_CIUDAD) }} ({{ $rem->CLI_CP }})</td></tr>
    <tr><th>CUIT</th><td>{{ $rem->CLI_CUIT }}</td><th>Bultos</th><td>{{ $rem->BULTOS }}</td></tr>
</table>
<table>
    <thead><tr><th class="r" style="width:12%">Cantidad</th><th>Artículo</th><th>OC</th></tr></thead>
    <tbody>
    @foreach ($items as $i)
        <tr><td class="r">{{ 0 + $i->CANTIDAD }}</td><td>{{ $i->Material ? $i->MAT_DESC : $i->IDENTIFICACION . ' ' . $i->ART_DESC }}</td><td>{{ $i->OC_NUMERO }}</td></tr>
    @endforeach
    </tbody>
</table>
<table>
    <tr><th style="width:18%">Transportista</th><td>{{ $rem->TRANSP }}</td><th style="width:12%">CUIT</th><td>{{ $rem->TRANSP_CUIT }}</td></tr>
    <tr><th>Domicilio</th><td>{{ $rem->TRANSP_DIR }} {{ $rem->TRANSP_CIUDAD }}</td><th>Chofer</th><td>{{ $rem->CHOFER }}</td></tr>
    <tr><th>Patente</th><td>{{ $rem->PATENTE }}</td><th>Acoplado</th><td>{{ $rem->PATENTE_ACOPLADO }}</td></tr>
</table>
<p class="muted">Nº interno {{ $rem->{'NRO-INT'} }} · Valor declarado $ {{ number_format((float) $rem->{'IMP-TOTAL'}, 2, ',', '.') }}</p>
<table style="margin-top:2.5rem"><tr>
    <td class="c" style="border:0; border-top:1px solid #000; width:50%">Firma y aclaración de quien recibe</td><td style="border:0"></td>
</tr></table>
</div>
@endfor
@endsection
