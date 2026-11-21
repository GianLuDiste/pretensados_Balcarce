@extends('layouts.app')
@section('title', 'Remitos por obra')
@section('content')
@php($modifica = auth()->user()->puedeModificar('obr-remitos'))
<h1>Remitos por obra</h1>
<section class="panel">
    <form method="GET" class="grid" style="align-items:end">
        <div class="span2"><label for="obra">Obra</label><select id="obra" name="obra"><option value="">Todas</option>
            @foreach ($obras as $id => $d)<option value="{{ $id }}" @selected(request('obra') == $id)>{{ $id }} – {{ $d }}</option>@endforeach</select></div>
        <div class="actions"><button class="btn">Buscar</button>@if ($modifica)<a class="btn" href="{{ route('obr-remitos.create') }}">Nuevo remito a obra</a>@endif</div>
    </form>
</section>
<section class="panel scroll">
    <table>
        <thead><tr><th class="num">Nº</th><th>Fecha</th><th>Obra</th><th class="num">Importe</th><th></th></tr></thead>
        <tbody>
        @forelse ($remitos as $r)
            <tr><td class="num">{{ $r->IdRemito }}</td><td>{{ \Illuminate\Support\Carbon::parse($r->Fecha)->format('d/m/Y') }}</td><td>{{ $r->OBRA }}</td>
                <td class="num">{{ number_format((float) $r->{'IMP-TOTAL'}, 2, ',', '.') }}</td>
                <td class="iconos">@include('layouts._ico-abrir', ['href' => route('obr-remitos.edit', $r->IdRemito), 'modifica' => $modifica, 'que' => "remito {$r->IdRemito}"])</td></tr>
        @empty
            <tr><td colspan="5" class="info">No hay remitos a obras.</td></tr>
        @endforelse
        </tbody>
    </table>
</section>
{{ $remitos->links('vendor.pagination.brand') }}
@endsection
