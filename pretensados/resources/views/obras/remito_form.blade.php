@extends('layouts.app')
@section('title', $rem ? 'Remito a obra' : 'Nuevo remito a obra')
@section('main_class', 'page ancha')
@section('content')
@php($modifica = auth()->user()->puedeModificar('obr-remitos'))
<h1>{{ $rem ? "Remito a obra Nº {$rem->IdRemito}" : 'Nuevo remito a obra' }}</h1>
@if ($errors->any())
    <div class="alert err" role="alert"><strong>Revisá estos datos:</strong>
        <ul style="margin:.4rem 0 0 1.1rem; padding:0">@foreach ($errors->all() as $e)<li>{{ $e }}</li>@endforeach</ul></div>
@endif
<form method="POST" action="{{ $rem ? route('obr-remitos.update', $rem->IdRemito) : route('obr-remitos.store') }}" autocomplete="off">
    @csrf
    @if ($rem) @method('PUT') @endif
    <fieldset class="plano" @disabled(! $modifica)>
    <section class="panel">
        <div class="grid">
            <div class="span2"><label for="obra">Obra</label><select id="obra" name="obra" required><option value="">Elegí una obra</option>
                @foreach ($obras as $id => $d)<option value="{{ $id }}" @selected(old('obra', $rem?->IdObra) == $id)>{{ $id }} – {{ $d }}</option>@endforeach</select></div>
            <div><label for="fecha">Fecha</label><input id="fecha" type="date" name="fecha" value="{{ old('fecha', $rem ? substr($rem->Fecha, 0, 10) : now()->toDateString()) }}" required></div>
            <div><label for="bultos">Bultos</label><input id="bultos" type="number" min="0" name="bultos" value="{{ old('bultos', $rem?->Bultos) }}"></div>
            <div class="span2"><label for="transportista">Transportista</label><select id="transportista" name="transportista"><option value="">—</option>
                @foreach ($transportistas as $cod => $rs)<option value="{{ $cod }}" @selected(old('transportista', $rem?->TRANSPORTISTA) == $cod)>{{ $rs }}</option>@endforeach</select></div>
            <div><label for="chofer">Chofer</label><input id="chofer" name="chofer" maxlength="50" value="{{ old('chofer', $rem?->CHOFER) }}"></div>
            <div><label for="patente">Patente</label><input id="patente" name="patente" maxlength="50" value="{{ old('patente', $rem?->PATENTE) }}"></div>
        </div>
    </section>
    <section class="panel scroll">
        <h2>Artículos y materiales</h2>
        <table id="otros" data-items>
            <thead><tr><th>Tipo</th><th>Artículo / material</th><th class="num">Cantidad</th><th class="num">Precio</th><th class="num">Total</th><th></th></tr></thead>
            <tbody>
            @foreach ($items as $n => $it)
                @include('obras._remito_fila', ['n' => $n, 'o' => ['tipo' => $it->Tipo_mat, 'codigo' => $it->Tipo_mat === 'M' ? $it->Material : $it->Articulo, 'cantidad' => 0 + $it->CANTIDAD, 'precio' => 0 + $it->{'IMP-UNIT'}]])
            @endforeach
            </tbody>
            <template>@include('obras._remito_fila', ['n' => '__i__', 'o' => []])</template>
        </table>
        @if ($modifica)<button type="button" class="btn sec" data-agregar="#otros" style="margin-top:.6rem">Agregar renglón</button>@endif
        <p style="text-align:right; margin:.6rem 0 0"><strong>Total $ <span data-total="#otros"></span></strong></p>
    </section>
    </fieldset>
    <div class="actions">
        @if ($modifica)<button class="btn">Guardar</button>@endif
        <a class="btn sec" href="{{ route('obr-remitos.index') }}">Volver</a>
        @if ($rem && $modifica)<button class="btn danger" form="form-eliminar" onclick="return confirm('¿Confirma borrar el remito? Vuelve el stock.')">Eliminar</button>@endif
    </div>
</form>
@if ($rem)<form id="form-eliminar" method="POST" action="{{ route('obr-remitos.destroy', $rem->IdRemito) }}">@csrf @method('DELETE')</form>@endif
@endsection

@push('scripts')
<script>
document.getElementById('otros').addEventListener('change', e => {
    if (!e.target.classList.contains('tipo')) return;
    const tr = e.target.closest('tr'), esMat = e.target.value === 'M';
    tr.querySelector('.sel-art').hidden = esMat; tr.querySelector('.sel-art').disabled = esMat;
    tr.querySelector('.sel-mat').hidden = !esMat; tr.querySelector('.sel-mat').disabled = !esMat;
});
document.querySelectorAll('#otros .tipo').forEach(s => s.dispatchEvent(new Event('change', { bubbles: true })));
if (!document.querySelector('#otros tbody tr')) document.querySelector('[data-agregar="#otros"]')?.click();
</script>
@endpush
