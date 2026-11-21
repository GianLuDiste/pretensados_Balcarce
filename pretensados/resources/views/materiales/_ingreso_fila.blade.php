<tr>
    <td><select name="items[{{ $i }}][material]" required>
        <option value="">Elegí un material</option>
        @foreach ($materiales as $m)
            <option value="{{ $m->CODIGO }}" data-precio="{{ 0 + $m->Pcio_Costo }}" data-unidad="{{ $m->IdUnidad }}" @selected(($f['material'] ?? null) == $m->CODIGO)>{{ $m->DESCRIPCION }}</option>
        @endforeach
    </select></td>
    <td><input name="items[{{ $i }}][unidad]" data-unidad value="{{ $f['unidad'] ?? '' }}" maxlength="3" style="width:4.5rem" readonly></td>
    <td class="num"><input type="number" step="any" min="0" name="items[{{ $i }}][cantidad]" data-cant value="{{ $f['cantidad'] ?? '' }}" required style="width:7rem"></td>
    <td class="num"><input type="number" step="any" min="0" name="items[{{ $i }}][precio]" data-precio value="{{ $f['precio'] ?? '' }}" required style="width:8rem"></td>
    <td class="num" data-subtotal></td>
    <td class="iconos"><button type="button" class="ico-btn peligro i-del" title="Quitar renglón" aria-label="Quitar renglón">✕</button></td>
</tr>
