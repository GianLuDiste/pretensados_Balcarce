<tr>
    <td><select name="items[{{ $i }}][material]" class="i-mat" required>
        <option value="">Elegí una materia prima</option>
        @foreach ($materiales as $m)
            <option value="{{ $m->CODIGO }}" data-precio="{{ 0 + $m->Pcio_Costo }}" data-unid="{{ $m->IdUnidad }}" @selected(($f['material'] ?? null) == $m->CODIGO)>{{ $m->DESCRIPCION }}</option>
        @endforeach
    </select>
    {{-- OC anterior al maestro: se muestra la descripción libre que tenía, para elegir la materia prima que corresponde --}}
    @if (empty($f['material']) && ! empty($f['detalle']))<small class="info">Antes: {{ $f['detalle'] }}</small>@endif</td>
    <td><select name="items[{{ $i }}][unidad]" class="i-unidad" style="width:6rem"><option value="">—</option>
        @foreach ($unidades as $cod => $txt)<option value="{{ $cod }}" title="{{ $txt }}" @selected(($f['unidad'] ?? null) == $cod)>{{ $cod }}</option>@endforeach
    </select></td>
    <td class="num"><input type="number" step="any" min="0" name="items[{{ $i }}][cantidad]" data-cant value="{{ $f['cantidad'] ?? '' }}" required style="width:6.5rem"></td>
    <td class="num"><input type="number" step="any" min="0.0001" required name="items[{{ $i }}][precio]" data-precio value="{{ $f['precio'] ?? '' }}" style="width:8rem"></td>
    <td class="num"><input type="number" step="any" min="0" max="100" name="items[{{ $i }}][iva]" class="iva" value="{{ $f['iva'] ?? 21 }}" style="width:5rem"></td>
    <td class="num" data-subtotal></td>
    <td><input type="date" class="recepcion" name="items[{{ $i }}][recepcion]" value="{{ $f['recepcion'] ?? '' }}"></td>
    <td class="iconos"><button type="button" class="ico-btn peligro i-del" title="Quitar renglón" aria-label="Quitar renglón">✕</button></td>
</tr>
