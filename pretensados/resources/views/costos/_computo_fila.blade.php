@php($fmt = fn ($v) => $v === null || $v === '' ? '' : rtrim(rtrim(number_format((float) $v, 4, '.', ''), '0'), '.'))
<tr @if (! empty($ins['f_cant'])) title="Fórmula de cantidad: {{ $ins['f_cant'] }}{{ ! empty($ins['f_pcio']) ? ' · Fórmula de precio: ' . $ins['f_pcio'] : '' }}" @endif>
    <td><select name="c[{{ $k }}][insumos][{{ $i }}][material]" required style="min-width:11rem">
        <option value="">Material</option>
        @foreach ($materiales as $m)<option value="{{ $m->CODIGO }}" data-precio="{{ 0 + $m->Pcio_Costo }}" data-unidad="{{ $m->IdUnidad }}" @selected(($ins['material'] ?? null) == $m->CODIGO)>{{ $m->DESCRIPCION }}</option>@endforeach
    </select>@if (! empty($ins['f_cant']))<span class="info" aria-hidden="true"> ƒ</span>@endif</td>
    <td class="num"><input type="number" step="any" name="c[{{ $k }}][insumos][{{ $i }}][cant_fe]" value="{{ $fmt($ins['cant_fe'] ?? '') }}" style="width:4.5rem"></td>
    <td class="num"><input type="number" step="any" name="c[{{ $k }}][insumos][{{ $i }}][metros_fe]" value="{{ $fmt($ins['metros_fe'] ?? '') }}" style="width:4.5rem"></td>
    <td class="num"><input type="number" step="any" name="c[{{ $k }}][insumos][{{ $i }}][cantidad]" data-cant value="{{ $fmt($ins['cantidad'] ?? '') }}" required style="width:6rem"></td>
    <td><input name="c[{{ $k }}][insumos][{{ $i }}][unidad]" data-unidad value="{{ $ins['unidad'] ?? '' }}" maxlength="3" style="width:3.6rem"></td>
    <td class="num"><input type="number" step="any" name="c[{{ $k }}][insumos][{{ $i }}][pcio_unit]" data-precio value="{{ $fmt($ins['pcio_unit'] ?? '') }}" required style="width:6.5rem"></td>
    <td class="num">{{ isset($ins['total']) ? number_format($ins['total'], 2, ',', '.') : '' }}</td>
    <td class="c"><input type="checkbox" name="c[{{ $k }}][insumos][{{ $i }}][suma_peso]" value="1" @checked($ins['suma_peso'] ?? false)></td>
    <td class="c"><input type="checkbox" class="es-mo" name="c[{{ $k }}][insumos][{{ $i }}][es_mo]" value="1" @checked($ins['es_mo'] ?? false)></td>
    <td class="iconos"><button type="button" class="ico-btn peligro i-del" title="Quitar" aria-label="Quitar renglón">✕</button></td>
</tr>
