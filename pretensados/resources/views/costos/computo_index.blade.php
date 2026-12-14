@extends('layouts.app')
@section('title', 'Cómputo de costos')
@section('main_class', 'page ancha')
@section('content')
<h1>Cómputo de costos · {{ $fam['nombre'] }}</h1>

<section class="panel">
    <form method="GET" class="grid" style="align-items:end" action="{{ route('cos-computo.index', $fam['clave']) }}">
        <div><label for="familia">Familia de artículos</label>
            <select id="familia" onchange="location.href = '{{ url('costos/computo') }}/' + this.value">
                @foreach ($familias as $k => $n)<option value="{{ $k }}" @selected($k === $fam['clave'])>{{ $n }}</option>@endforeach
            </select></div>
        <div><label for="q">Artículo</label><input id="q" type="search" name="q" value="{{ request('q') }}" placeholder="Identificación o descripción"></div>
        <div class="actions"><button class="btn">Buscar</button><a class="btn sec" href="{{ route('cos-computo.index', $fam['clave']) }}">Limpiar</a></div>
    </form>
</section>

<section class="panel scroll">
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
            <tr><td colspan="6" class="info">{{ request('q') ? 'No hay artículos de esta familia que coincidan con la búsqueda.' : 'No hay artículos de esta familia. Clasificalos en Costos › Clasificar artículos.' }}</td></tr>
        @endforelse
        </tbody>
    </table>
</section>
{{ $articulos->links('vendor.pagination.brand') }}
@endsection
