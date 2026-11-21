<tr>
    @foreach ($def['detalle']['campos'] as $col => $c)
        @php($nm = $campo($col))
        <td>
            @if (($c['tipo'] ?? 'texto') === 'fecha')
                <input type="date" name="detalle[{{ $n }}][{{ $nm }}]" value="{{ ! empty($f[$nm]) ? substr($f[$nm], 0, 10) : '' }}">
            @else
                <input name="detalle[{{ $n }}][{{ $nm }}]" value="{{ $f[$nm] ?? '' }}" @isset($c['max']) maxlength="{{ $c['max'] }}" @endisset style="text-transform:uppercase">
            @endif
        </td>
    @endforeach
    <td class="iconos"><button type="button" class="ico-btn peligro i-del" title="Quitar" aria-label="Quitar renglón">✕</button></td>
</tr>
