<tr>
    <td><select name="items[{{ $n }}][tipo]" class="tipo" style="width:9rem">
        <option value="A" @selected(($o['tipo'] ?? 'A') === 'A')>Artículo</option>
        <option value="H" @selected(($o['tipo'] ?? '') === 'H')>Hormigón elab.</option>
        <option value="M" @selected(($o['tipo'] ?? '') === 'M')>Material</option>
    </select></td>
    <td>
        <select name="items[{{ $n }}][codigo]" class="sel-art" required><option value="">Elegí</option>
            @foreach ($articulos as $a)<option value="{{ $a->CODIGO }}" data-precio="{{ 0 + $a->COSTO }}" @selected(($o['tipo'] ?? 'A') !== 'M' && ($o['codigo'] ?? null) == $a->CODIGO)>{{ $a->IDENTIFICACION }} — {{ $a->DESCRIPCION }}</option>@endforeach
        </select>
        <select name="items[{{ $n }}][codigo]" class="sel-mat" required hidden disabled><option value="">Elegí</option>
            @foreach ($materiales as $m)<option value="{{ $m->CODIGO }}" data-precio="{{ 0 + $m->Pcio_Costo }}" @selected(($o['tipo'] ?? '') === 'M' && ($o['codigo'] ?? null) == $m->CODIGO)>{{ $m->DESCRIPCION }}</option>@endforeach
        </select>
    </td>
    <td class="num"><input type="number" step="any" min="0" name="items[{{ $n }}][cantidad]" data-cant value="{{ $o['cantidad'] ?? '' }}" required style="width:6rem"></td>
    <td class="num"><input type="number" step="any" min="0" name="items[{{ $n }}][precio]" data-precio value="{{ $o['precio'] ?? '' }}" style="width:8rem"></td>
    <td class="num" data-subtotal></td>
    <td class="iconos"><button type="button" class="ico-btn peligro i-del" title="Quitar" aria-label="Quitar renglón">✕</button></td>
</tr>
