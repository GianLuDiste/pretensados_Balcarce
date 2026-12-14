<tr>
    <td><input name="items[{{ $i }}][detalle]" maxlength="75" value="{{ $f['detalle'] ?? '' }}" required></td>
    <td><select name="items[{{ $i }}][unidad]" style="width:6rem"><option value="">—</option>
        @foreach ($unidades as $cod => $txt)<option value="{{ $cod }}" title="{{ $txt }}" @selected(($f['unidad'] ?? null) == $cod)>{{ $cod }}</option>@endforeach
    </select></td>
    <td class="num"><input type="number" step="any" min="0" name="items[{{ $i }}][cantidad]" data-cant value="{{ $f['cantidad'] ?? '' }}" required style="width:6.5rem"></td>
    <td class="num"><input type="number" step="any" min="0" name="items[{{ $i }}][precio]" data-precio value="{{ $f['precio'] ?? '' }}" style="width:8rem"></td>
    <td class="num"><input type="number" step="any" min="0" max="100" name="items[{{ $i }}][iva]" class="iva" value="{{ $f['iva'] ?? 21 }}" style="width:5rem"></td>
    <td class="num" data-subtotal></td>
    <td><input type="date" class="recepcion" name="items[{{ $i }}][recepcion]" value="{{ $f['recepcion'] ?? '' }}"></td>
    <td class="iconos"><button type="button" class="ico-btn peligro i-del" title="Quitar renglón" aria-label="Quitar renglón">✕</button></td>
</tr>
