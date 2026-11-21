@extends('layouts.print', ['titulo' => 'INGRESOS DE MATERIA PRIMA', 'subtitulo' => $filtro ?: ('Fecha: ' . now()->format('d/m/Y')), 'volver' => route('mat-ingreso.index')])
@section('content')
@php($total = 0)
<table>
    <thead><tr><th>Fecha</th><th>Nº int.</th><th>Nº remito</th><th>Proveedor</th><th>Material</th><th>Unidad</th><th class="r">Cantidad</th><th class="r">P. unit.</th><th class="r">Importe</th></tr></thead>
    <tbody>
    @foreach ($remitos as $r)
        @foreach ($items[$r->{'NRO-INT'}] ?? [(object) []] as $it)
            <tr>
                @if ($loop->first)
                    <td>{{ \Illuminate\Support\Carbon::parse($r->FECHA)->format('d/m/Y') }}</td><td>{{ $r->{'NRO-INT'} }}</td>
                    <td>{{ $r->NUMERO ? sprintf('%08d', $r->NUMERO) : '' }}</td><td>{{ $r->PROVEEDOR_NOMBRE }}</td>
                @else
                    <td colspan="4"></td>
                @endif
                <td>{{ $it->DESCRIPCION ?? '' }}</td><td>{{ $it->IdUnidad ?? '' }}</td>
                <td class="r">{{ isset($it->CANTIDAD) ? 0 + $it->CANTIDAD : '' }}</td>
                <td class="r">{{ isset($it->{'IMP-UNIT'}) ? number_format($it->{'IMP-UNIT'}, 2, ',', '.') : '' }}</td>
                <td class="r">{{ isset($it->{'IMP-TOTAL'}) ? number_format($it->{'IMP-TOTAL'}, 2, ',', '.') : '' }}</td>
            </tr>
        @endforeach
        @php($total += (float) $r->{'IMP-TOTAL'})
    @endforeach
    <tr class="tot"><td colspan="8">Total ({{ $remitos->count() }} remitos)</td><td class="r">{{ number_format($total, 2, ',', '.') }}</td></tr>
    </tbody>
</table>
@endsection
