@extends('layouts.app')
@section('title', 'Devoluciones')
@section('content')
@php($modifica = auth()->user()->puedeModificar('ped-devoluciones'))
<h1>Devoluciones de mercadería</h1>
@if ($errors->any()) <div class="alert err" role="alert">{{ $errors->first() }}</div> @endif

<section class="panel">
    <form method="GET" class="grid" style="align-items:end">
        <div><label for="remito">Nº de remito o interno</label><input id="remito" type="number" name="remito" value="{{ $buscado }}" required></div>
        <div class="actions"><button class="btn">Buscar</button></div>
    </form>
    @if ($buscado && ! $rem)<p class="info tag-err" style="margin:.6rem 0 0">No se encontró el remito {{ $buscado }}.</p>@endif
</section>

@if ($rem)
<form method="POST" action="{{ route('ped-devoluciones.store') }}">
    @csrf
    <input type="hidden" name="remito" value="{{ $rem->{'NRO-INT'} }}">
    <fieldset class="plano" @disabled(! $modifica)>
    <section class="panel scroll">
        <h2>Remito {{ $rem->NUMERO ?: '' }} (int. {{ $rem->{'NRO-INT'} }}) · {{ $rem->CLIENTE_NOMBRE }} · {{ \Illuminate\Support\Carbon::parse($rem->FECHA)->format('d/m/Y') }}</h2>
        <div style="max-width:220px; margin-bottom:.7rem"><label for="fecha">Fecha de la devolución</label><input id="fecha" type="date" name="fecha" value="{{ now()->toDateString() }}" required></div>
        <table>
            <thead><tr><th>OC</th><th>Artículo</th><th class="num">Entregado</th><th class="num">Ya devuelto</th><th class="num">A devolver</th></tr></thead>
            <tbody>
            @forelse ($items as $i)
                <tr><td>{{ $i->OC_NUMERO }}</td><td><strong>{{ $i->IDENTIFICACION }}</strong></td><td class="num">{{ 0 + $i->CANTIDAD }}</td><td class="num">{{ $i->Cant_devuelta ? 0 + $i->Cant_devuelta : '' }}</td>
                    <td class="num"><input type="number" min="0" max="{{ 0 + $i->CANTIDAD }}" step="any" name="dev[{{ $i->ARTICULO }}-{{ $i->IdItem_OC }}]" style="width:6rem"></td></tr>
            @empty
                <tr><td colspan="5" class="info">El remito no tiene artículos para devolver.</td></tr>
            @endforelse
            </tbody>
        </table>
    </section>
    </fieldset>
    <div class="actions">@if ($modifica && $items->isNotEmpty())<button class="btn" onclick="return confirm('¿Confirma la devolución? Los artículos vuelven al stock.')">Registrar devolución</button>@endif</div>
</form>
@endif
@endsection
