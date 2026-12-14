@php($ent = (int) ($f['entregado'] ?? 0))
<tr>
    <td><input type="hidden" name="items[{{ $i }}][id]" value="{{ $f['id'] ?? '' }}">
        <select name="items[{{ $i }}][articulo]" required @if ($ent > 0) style="pointer-events:none" tabindex="-1" @endif>
            <option value="">Elegí un artículo</option>
            @foreach ($articulos as $a)<option value="{{ $a->CODIGO }}" @selected(($f['articulo'] ?? null) == $a->CODIGO)>{{ $a->IDENTIFICACION }} — {{ $a->DESCRIPCION }}</option>@endforeach
        </select></td>
    <td><select name="items[{{ $i }}][destino]" class="destino">
        <option value="">—</option>
        @foreach ($ciudades as $cod => $txt)<option value="{{ $cod }}" @selected(($f['destino'] ?? null) == $cod)>{{ $txt }}</option>@endforeach
    </select></td>
    <td><input type="date" name="items[{{ $i }}][fecha]" class="fecha" value="{{ $f['fecha'] ?? '' }}"></td>
    <td class="num"><input type="number" min="{{ max(1, $ent) }}" step="1" name="items[{{ $i }}][cantidad]" data-cant data-entregado="{{ $ent }}" value="{{ $f['cantidad'] ?? '' }}" required></td>
    <td class="num"><input type="number" min="0" step="any" name="items[{{ $i }}][precio]" data-precio value="{{ $f['precio'] ?? '' }}" required></td>
    <td class="num" data-subtotal></td>
    @if ($conRemitos ?? true)<td class="num">{{ $ent ?: '' }}<input type="hidden" name="items[{{ $i }}][entregado]" value="{{ $ent }}"></td>@endif
    <td class="iconos">@if ($ent == 0)<button type="button" class="ico-btn peligro i-del" title="Quitar renglón" aria-label="Quitar renglón">✕</button>@endif</td>
</tr>
