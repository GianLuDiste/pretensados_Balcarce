@extends('layouts.print', ['titulo' => 'CÓMPUTO DE COSTOS', 'subtitulo' => $fam['nombre'] . ' · ' . $a->IDENTIFICACION, 'volver' => route('cos-computo.edit', [$fam['clave'], $a->CODIGO])])
@section('content')
@php($m = fn ($v) => number_format((float) $v, 2, ',', '.'))
<p>{{ $a->DESCRIPCION }} · Cantidad producida: {{ $d['cp'] }}</p>
<table style="width:100%"><tr>
@foreach (['base' => 'BASE', 'ult' => 'ÚLTIMO'] as $k => $tit)
    @php($c = $d[$k])
    <td style="width:50%; border:0; vertical-align:top; padding:0 .4rem 0 0">
        <h2>Cómputo {{ $tit }}</h2>
        <p class="muted">@foreach ($fam['dims'] as $dim => $label){{ $label }}: {{ 0 + $c['dims'][$dim] }}@if (! $loop->last) · @endif @endforeach</p>
        <table>
            <thead><tr><th>Material</th><th class="r">Cantidad</th><th>Un.</th><th class="r">P. unit.</th><th class="r">Total</th></tr></thead>
            <tbody>
            @foreach ($c['insumos'] as $i)
                <tr><td>{{ $i['descripcion'] }}</td><td class="r">{{ 0 + $i['cantidad'] }}</td><td>{{ $i['unidad'] }}</td><td class="r">{{ $m($i['pcio_unit']) }}</td><td class="r">{{ $m($i['total']) }}</td></tr>
            @endforeach
            </tbody>
        </table>
        <table>
            <tr><th>Subtotal insumos</th><td class="r">{{ $m($c['totales']['SUBTOTAL1']) }}</td></tr>
            <tr><th>Gastos generales ({{ 0 + $c['porc']['GGRALES_XUNI_PORC'] }} %)</th><td class="r">{{ $m($c['totales']['GTOS_GRALES_XUNI']) }}</td></tr>
            <tr><th>Impuestos ({{ 0 + $c['porc']['IMPUESTOS_PORC'] }} %)</th><td class="r">{{ $m($c['totales']['IMPUESTOS']) }}</td></tr>
            <tr><th>Amortización ({{ 0 + $c['porc']['AMORT_XUNI_PORC'] }} %)</th><td class="r">{{ $m($c['totales']['AMORT_XUNI']) }}</td></tr>
            <tr class="sub"><th>Subtotal</th><td class="r">{{ $m($c['totales']['SUBTOTAL2']) }}</td></tr>
            <tr><th>Imprevistos ({{ 0 + $c['porc']['IMPREVISTOS_PORC'] }} %)</th><td class="r">{{ $m($c['totales']['IMPREVISTOS']) }}</td></tr>
            <tr><th>Beneficio ({{ 0 + $c['porc']['BENEFICIO_PORC'] }} %)</th><td class="r">{{ $m($c['totales']['BENEFICIO']) }}</td></tr>
            <tr><th>Flete</th><td class="r">{{ $m($c['totales']['FLETE']) }}</td></tr>
            <tr class="tot"><th>Valor final</th><td class="r">{{ $m($c['totales']['VALOR_FINAL']) }}</td></tr>
        </table>
    </td>
@endforeach
</tr></table>
@endsection
