@extends('layouts.app')
@section('title', 'Cómputo de costos')
@section('main_class', 'page ancha')
@section('content')
<h1>Cómputo de costos · {{ $fam['nombre'] }}</h1>

<section class="panel">
    <form method="GET" class="grid" style="align-items:end" onsubmit="location.href = '{{ url('costos/computo') }}/' + this.familia.value; return false;">
        <div><label for="familia">Familia de artículos</label>
            <select id="familia" name="familia" onchange="this.form.onsubmit()">
                @foreach ($familias as $k => $n)<option value="{{ $k }}" @selected($k === $fam['clave'])>{{ $n }}</option>@endforeach
            </select></div>
    </form>
</section>

<section class="panel scroll">
    @include('layouts._filtro-grilla', ['tabla' => 'grilla'])
    <table id="grilla">
        <thead><tr><th>Artículo</th><th>Descripción</th><th class="num">Cant. producida</th><th class="num">Valor final base</th><th class="num">Valor final último</th><th><span class="sr-only">Abrir</span></th></tr></thead>
        <tbody>
        @forelse ($articulos as $a)
            <tr>
                <td><strong>{{ $a->IDENTIFICACION }}</strong></td><td>{{ $a->DESCRIPCION }}</td>
                <td class="num">{{ $a->CANTIDAD_PRODUCIDA }}</td>
                <td class="num">{{ $a->VALOR_FINAL_BASE !== null ? number_format($a->VALOR_FINAL_BASE, 2, ',', '.') : '—' }}</td>
                <td class="num">{{ $a->VALOR_FINAL_ULT !== null ? number_format($a->VALOR_FINAL_ULT, 2, ',', '.') : '—' }}</td>
                <td class="iconos">@include('layouts._ico-abrir', ['href' => route('cos-computo.edit', [$fam['clave'], $a->CODIGO]), 'modifica' => auth()->user()->puedeModificar($fam['acceso']), 'que' => "cómputo de {$a->IDENTIFICACION}"])</td>
            </tr>
        @empty
            <tr><td colspan="6" class="info">No hay artículos de esta familia. Clasificalos en Costos › Clasificar artículos.</td></tr>
        @endforelse
        </tbody>
    </table>
</section>
<p class="info">Reemplaza: {{ $fam['vb'] }}</p>
@endsection
