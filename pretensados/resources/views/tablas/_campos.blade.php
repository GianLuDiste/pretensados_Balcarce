{{-- Campos de una tabla simple (alta / edición). Lo usan form.blade.php y ficha.blade.php.
     Espera en el ámbito: $def, $existe, $id, $v (valor del campo con old()), $campo (nombre del input), $opciones. --}}
@if ($def['pk_manual'])
    <div><label for="pk">{{ $def['pk_label'] ?? 'Código' }}</label>
        @if ($existe)
            <input id="pk" value="{{ $id }}" readonly>
        @else
            <input id="pk" name="{{ $campo($def['pk']) }}" maxlength="{{ $def['pk_max'] ?? 50 }}" value="{{ old($campo($def['pk'])) }}" style="text-transform:uppercase" required autofocus>
        @endif
    </div>
@endif

@foreach ($def['campos'] as $col => $c)
    @php($n = $campo($col))
    <div class="{{ ($c['max'] ?? 0) >= 100 ? 'span2' : '' }}">
        @if (! empty($c['solo_lectura']))
            <label>{{ $c['label'] }}</label>
            <input value="{{ $c['tipo'] === 'select' ? ($opciones[$col][$v($col)] ?? $v($col)) : ($c['tipo'] === 'fecha' && $v($col) ? \Illuminate\Support\Carbon::parse($v($col))->format('d/m/Y') : $v($col)) }}" readonly>
        @elseif ($c['tipo'] === 'check')
            <label class="check-line" style="margin-top:1.6rem"><input type="checkbox" name="{{ $n }}" value="1" @checked($v($col) === 'S' || $v($col) === '1')> {{ $c['label'] }}</label>
        @else
            <label for="{{ $n }}">{{ $c['label'] }}</label>
            @if ($c['tipo'] === 'select')
                <select id="{{ $n }}" name="{{ $n }}" @required($c['requerido'])>
                    <option value="">Elegí una opción</option>
                    @foreach ($opciones[$col] as $valor => $texto)
                        <option value="{{ $valor }}" @selected((string) $v($col) === (string) $valor)>{{ $texto }}</option>
                    @endforeach
                </select>
            @elseif ($c['tipo'] === 'entero')
                <input id="{{ $n }}" name="{{ $n }}" type="number" min="0" step="1" value="{{ $v($col) === null ? '' : (int) $v($col) }}" @required($c['requerido'])>
            @elseif ($c['tipo'] === 'decimal')
                <input id="{{ $n }}" name="{{ $n }}" type="number" step="any" value="{{ $v($col) }}" @required($c['requerido'])>
            @elseif ($c['tipo'] === 'fecha')
                <input id="{{ $n }}" name="{{ $n }}" type="date" value="{{ $v($col) ? substr($v($col), 0, 10) : '' }}" @required($c['requerido'])>
            @else
                <input id="{{ $n }}" name="{{ $n }}" @if ($c['max']) maxlength="{{ $c['max'] }}" @endif value="{{ $v($col) }}"
                       @if ($c['mayus']) style="text-transform:uppercase" @endif @required($c['requerido'])
                       @if ($loop->first && ! $def['pk_manual']) autofocus @endif>
            @endif
        @endif
        @isset($c['ayuda'])<p class="info" style="margin:.25rem 0 0">{{ $c['ayuda'] }}</p>@endisset
    </div>
@endforeach
