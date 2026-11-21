<tr>
    <td><select name="items[{{ $n }}][empleado]" required><option value="">Elegí</option>
        @foreach ($empleados as $cod => $nom)<option value="{{ $cod }}" @selected(($f['empleado'] ?? null) == $cod)>{{ $nom }}</option>@endforeach</select></td>
    <td class="num"><input type="number" step="any" min="0" name="items[{{ $n }}][horas]" data-cant value="{{ $f['horas'] ?? '' }}" required style="width:6rem"></td>
    <td class="num"><input type="number" step="any" min="0" name="items[{{ $n }}][costo]" data-precio value="{{ $f['costo'] ?? '' }}" required style="width:7rem"></td>
    <td class="num" data-subtotal></td>
    <td class="iconos"><button type="button" class="ico-btn peligro i-del" title="Quitar" aria-label="Quitar renglón">✕</button></td>
</tr>
