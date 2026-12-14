{{-- Tabla de resultado de un informe (pantalla e impresión). Variables: $res (App\Informes\Resultado) --}}
@php
    use App\Informes\Resultado;
    $cols = $res->columnasVisibles();
    $n = count($cols);
    $maxBarra = collect($cols)->filter(fn ($c) => $c['tipo'] === 'barra')->map(fn ($c, $k) => max(1, (float) $res->filas->max($k)))->all();
    $celda = function ($fila, $k, $c) use ($maxBarra) {
        if ($c['tipo'] === 'barra') {
            $pct = round(100 * (float) ($fila[$k] ?? 0) / $maxBarra[$k], 1);
            return '<div class="barra" style="width:' . max(0, $pct) . '%"></div>';
        }
        return e(Resultado::formatear($fila[$k] ?? null, $c['tipo']));
    };
    $filaTotales = function ($tot, $etiqueta, $clase) use ($cols) {
        $html = '<tr class="' . $clase . '">';
        $puesta = false;
        foreach ($cols as $k => $c) {
            if (array_key_exists($k, $tot)) {
                $html .= '<td class="num">' . e(Resultado::formatear($tot[$k], $c['tipo'] === 'entero' ? 'entero' : ($c['tipo'] === 'cantidad' ? 'cantidad' : 'importe'))) . '</td>';
            } else {
                $html .= '<td>' . ($puesta ? '' : e($etiqueta)) . '</td>';
                $puesta = true;
            }
        }
        return $html . '</tr>';
    };
@endphp
@if ($res->resumen)
    <div class="resumen">
        @foreach ($res->resumen as $label => $valor)<div><span>{{ $label }}</span><strong>{{ $valor }}</strong></div>@endforeach
    </div>
@endif
<table>
    <thead><tr>
        @foreach ($cols as $c)<th class="{{ Resultado::esNumerico($c['tipo']) ? 'num' : '' }}" @if ($c['tipo'] === 'barra') style="width:30%" @endif>{{ $c['label'] }}</th>@endforeach
    </tr></thead>
    <tbody>
    @if ($res->filas->isEmpty())
        <tr><td colspan="{{ $n }}" class="info">No hay datos para los filtros elegidos.</td></tr>
    @endif
    @foreach ($res->grupos() as $titulo => $todas)
        @php($filas = $res->visibles($todas))
        @continue($filas->isEmpty())
        @if ($res->agrupar)
            <tr class="fila-grupo grupo"><th colspan="{{ $n }}">{{ $titulo }}{{ $filas->keys()->first() !== $todas->keys()->first() ? ' (continuación)' : '' }}</th></tr>
        @endif
        @foreach ($filas as $fila)
            <tr @if (! empty($fila['_clase'])) class="{{ $fila['_clase'] }}" @endif>
                @foreach ($cols as $k => $c)<td class="{{ Resultado::esNumerico($c['tipo']) ? 'num' : '' }} {{ $c['tipo'] === 'fecha' ? 'nowrap' : '' }}">{!! $celda($fila, $k, $c) !!}</td>@endforeach
            </tr>
        @endforeach
        @if ($res->agrupar && $res->hayTotales() && $filas->keys()->last() === $todas->keys()->last())
            {!! $filaTotales($res->totales($todas), 'Subtotal ' . $titulo, 'fila-subtotal sub') !!}
        @endif
    @endforeach
    @if ($res->filas->isNotEmpty() && $res->hayTotales() && $res->totalGeneral && $res->muestraFinal())
        {!! $filaTotales($res->totales(), 'Total general', 'fila-total tot') !!}
    @endif
    </tbody>
</table>
@if ($res->filas->isNotEmpty() && $res->hayTotales() && $res->totalGeneral && ! $res->muestraFinal())<p class="info muted">El total general figura en la última página.</p>@endif
@foreach ($res->notas as $nota)<p class="info muted">{{ $nota }}</p>@endforeach
