{{-- Campos de filtro de un informe. Variables: $inf, $f --}}
@foreach ($inf->filtros() as $k => $d)
    @php($val = old($k, $f[$k] ?? null))
    @if ($d['tipo'] === 'check')
        <div><label class="check-line" style="margin-top:1.6rem"><input type="checkbox" name="{{ $k }}" value="1" @checked($val)> {{ $d['label'] }}</label></div>
    @elseif ($d['tipo'] === 'radio')
        <div class="{{ count($inf->opciones($k)) > 3 ? 'span2' : '' }}"><label>{{ $d['label'] }}</label>
            <div class="niveles" role="radiogroup" aria-label="{{ $d['label'] }}">
                @foreach ($inf->opciones($k) as $valor => $texto)
                    <label class="check-line"><input type="radio" name="{{ $k }}" value="{{ $valor }}" @checked((string) $val === (string) $valor)> {{ $texto }}</label>
                @endforeach
            </div></div>
    @else
        <div><label for="f-{{ $k }}">{{ $d['label'] }}</label>
            @switch($d['tipo'])
                @case('fecha') <input id="f-{{ $k }}" type="date" name="{{ $k }}" value="{{ $val }}" @required(! empty($d['requerido']))> @break
                @case('mes') <input id="f-{{ $k }}" type="month" name="{{ $k }}" value="{{ $val }}" @required(! empty($d['requerido']))> @break
                @case('entero') <input id="f-{{ $k }}" type="number" step="1" name="{{ $k }}" value="{{ $val }}" @required(! empty($d['requerido']))> @break
                @case('select')
                    <select id="f-{{ $k }}" name="{{ $k }}" @required(! empty($d['requerido']))>
                        @if (empty($d['requerido']) || ! empty($d['vacio']))<option value="">{{ $d['vacio'] ?? 'Todos' }}</option>@endif
                        @foreach ($inf->opciones($k) as $valor => $texto)
                            <option value="{{ $valor }}" @selected((string) $val === (string) $valor)>{{ $texto }}</option>
                        @endforeach
                    </select>
                    @break
                @default <input id="f-{{ $k }}" name="{{ $k }}" value="{{ $val }}" @required(! empty($d['requerido']))>
            @endswitch
        </div>
    @endif
@endforeach
