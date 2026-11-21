@extends('layouts.app')
@section('title', 'Cómputo ' . $a->IDENTIFICACION)
@section('main_class', 'page ancha')
@section('content')
@php
    $n = fn ($v, $dec = 3) => rtrim(rtrim(number_format((float) $v, $dec, '.', ''), '0'), '.');
    $m2 = fn ($v) => number_format((float) $v, 2, ',', '.');
    $etTot = ['SUBTOTAL1' => 'Subtotal insumos', 'GTOS_GRALES_XUNI' => 'Gastos generales', 'IMPUESTOS' => 'Impuestos', 'AMORT_XUNI' => 'Amortización',
        'SUBTOTAL2' => 'Subtotal', 'IMPREVISTOS' => 'Imprevistos', 'BENEFICIO' => 'Beneficio', 'TOTAL' => 'Total', 'FLETE' => 'Flete', 'VALOR_FINAL' => 'VALOR FINAL'];
@endphp
<h1>Cómputo de costos · {{ $a->IDENTIFICACION }} <span class="info">({{ $fam['nombre'] }})</span></h1>
@isset($aviso)<div class="alert info-ro" role="status">{{ $aviso }}</div>@endisset
@if ($errors->any())
    <div class="alert err" role="alert"><strong>Revisá estos datos:</strong>
        <ul style="margin:.4rem 0 0 1.1rem; padding:0">@foreach ($errors->all() as $e)<li>{{ $e }}</li>@endforeach</ul></div>
@endif

<form method="POST" action="{{ route('cos-computo.update', [$fam['clave'], $a->CODIGO]) }}" autocomplete="off">
    @csrf @method('PUT')
    <fieldset class="plano" @disabled(! $modifica)>
    <section class="panel">
        <div class="grid" style="align-items:end">
            <div><label for="cp">Cantidad producida (para recalcular)</label><input id="cp" type="number" step="any" min="0" name="cp" value="{{ $n($d['cp']) }}" required></div>
            <div><label class="check-line"><input type="checkbox" name="precios" value="1"> Al recalcular, tomar el precio de costo actual de cada material</label></div>
        </div>
    </section>

    <div class="grid" style="grid-template-columns: repeat(auto-fit, minmax(520px, 1fr)); align-items:start">
    @foreach (['base' => 'Cómputo BASE', 'ult' => 'Cómputo ÚLTIMO'] as $k => $titulo)
        @php($c = $d[$k])
        <section class="panel scroll" style="margin:0">
            <h2>{{ $titulo }}</h2>
            <div class="grid" style="grid-template-columns: repeat(auto-fit, minmax(130px, 1fr))">
                @foreach ($fam['dims'] as $dim => $label)
                    <div><label for="{{ $k }}-{{ $dim }}">{{ $label }}</label>
                        <input id="{{ $k }}-{{ $dim }}" type="number" step="any" name="c[{{ $k }}][dims][{{ $dim }}]" value="{{ $n($c['dims'][$dim] ?? 0) }}"
                            @if (in_array($dim, ['PESO', 'DIAMETRO_BASE'])) readonly title="Se calcula" @endif></div>
                @endforeach
            </div>

            <table id="ins-{{ $k }}" data-items style="margin-top:.8rem">
                <thead><tr><th>Material</th><th class="num">Cant. Fe</th><th class="num">Mts. Fe</th><th class="num">Cantidad</th><th>Un.</th><th class="num">P. unit.</th><th class="num">Total</th><th title="Suma al peso">Peso</th><th title="Es mano de obra">MO</th><th></th></tr></thead>
                <tbody>
                @foreach ($c['insumos'] as $i => $ins)
                    @include('costos._computo_fila', ['k' => $k, 'i' => $i, 'ins' => $ins])
                @endforeach
                </tbody>
                <template>@include('costos._computo_fila', ['k' => $k, 'i' => '__i__', 'ins' => []])</template>
            </table>
            @if ($modifica)
                <div class="actions" style="margin-top:.5rem">
                    <button type="button" class="btn sec chico" data-agregar="#ins-{{ $k }}">Agregar material</button>
                    @if ($materialMO)<button type="button" class="btn sec chico agregar-mo" data-tabla="ins-{{ $k }}">Agregar mano de obra</button>@endif
                </div>
            @endif

            <div class="grid" style="grid-template-columns: repeat(auto-fit, minmax(130px, 1fr)); margin-top:.8rem">
                @foreach (\App\Services\ComputoCostos::PORCENTAJES as $p => $label)
                    <div><label>{{ $label }}</label><input type="number" step="any" min="0" name="c[{{ $k }}][porc][{{ $p }}]" value="{{ $n($c['porc'][$p]) }}"></div>
                @endforeach
                <div><label>Flete</label><input type="number" step="any" min="0" name="c[{{ $k }}][flete]" value="{{ $n($c['flete']) }}"></div>
            </div>
            <table class="totales" style="margin-top:.8rem">
                @foreach ($etTot as $t => $label)
                    <tr class="{{ $t === 'VALOR_FINAL' ? 'total' : '' }}"><th>{{ $label }}</th><td class="num">$ {{ $m2($c['totales'][$t] ?? 0) }}</td></tr>
                @endforeach
            </table>
        </section>
    @endforeach
    </div>
    </fieldset>

    <div class="actions" style="margin-top:1rem">
        <button class="btn sec" name="accion" value="calcular">Calcular totales</button>
        @if ($modifica)
            <button class="btn sec" name="accion" value="copiar" onclick="return confirm('¿Confirma traer los datos del cómputo base al último?')">Copiar base → último</button>
            <button class="btn sec" name="accion" value="recalcular">Recalcular último con fórmulas</button>
            <button class="btn" name="accion" value="guardar">Guardar</button>
        @endif
        <a class="btn sec" href="{{ route('cos-computo.index', $fam['clave']) }}">Volver</a>
        <a class="btn sec" target="_blank" href="{{ route('cos-computo.print', [$fam['clave'], $a->CODIGO]) }}">Imprimir</a>
    </div>
</form>
<p class="info">Reemplaza: {{ $fam['vb'] }}. Los totales se actualizan con «Calcular totales»; nada se graba hasta «Guardar».</p>
@endsection

@push('scripts')
<script>
// cmdMO del VB: agrega un renglón de MANO DE OBRA con el costo de mano de obra del tipo de artículo
document.querySelectorAll('.agregar-mo').forEach(b => b.addEventListener('click', () => {
    document.querySelector('[data-agregar="#' + b.dataset.tabla + '"]').click();
    const tr = document.querySelector('#' + b.dataset.tabla + ' tbody tr:last-child');
    const sel = tr.querySelector('select');
    sel.value = '{{ $materialMO }}';
    tr.querySelector('[data-precio]').value = '{{ $costoMO }}';
    tr.querySelector('.es-mo').checked = true;
    sel.dispatchEvent(new Event('change'));
}));
</script>
@endpush
