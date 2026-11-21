@extends('layouts.app')
@section('title', $m ? 'Material' : 'Nuevo material')
@section('main_class', 'page ancha')
@section('content')
@php($modifica = auth()->user()->puedeModificar('cos-materiales'))
<h1>{{ $m ? "Material {$m->CODIGO} – {$m->DESCRIPCION}" : 'Nuevo material' }}</h1>
@if ($errors->any())
    <div class="alert err" role="alert"><strong>Revisá estos datos:</strong>
        <ul style="margin:.4rem 0 0 1.1rem; padding:0">@foreach ($errors->all() as $e)<li>{{ $e }}</li>@endforeach</ul></div>
@endif

<form method="POST" action="{{ $m ? route('cos-materiales.update', $m->CODIGO) : route('cos-materiales.store') }}" autocomplete="off">
    @csrf
    @if ($m) @method('PUT') @endif
    <fieldset class="plano" @disabled(! $modifica)>
    <section class="panel">
        <div class="grid">
            <div class="span2"><label for="descripcion">Descripción</label><input id="descripcion" name="descripcion" maxlength="50" value="{{ old('descripcion', $m?->DESCRIPCION) }}" style="text-transform:uppercase" required></div>
            <div><label for="unidad">Unidad</label><select id="unidad" name="unidad"><option value="">—</option>
                @foreach ($unidades as $cod => $txt)<option value="{{ $cod }}" @selected(old('unidad', $m?->IdUnidad) == $cod)>{{ $cod }} – {{ $txt }}</option>@endforeach</select></div>
            <div><label for="precio">Precio de costo</label><input id="precio" type="number" step="any" min="0" name="precio" value="{{ old('precio', $m ? 0 + $m->Pcio_Costo : '') }}"></div>
        </div>
    </section>

    <section class="panel">
        <h2>Fórmulas para cómputo de costos</h2>
        <p class="info" style="margin-top:0">Variables (tocá para insertar en la fórmula activa):
            @foreach ($variables as $var)<button type="button" class="btn sec chico var" data-v="{{ $var }}">{{ $var }}</button> @endforeach
            · Operadores: + − * / ( ). Vacía = cantidad × precio unitario.</p>
        <div class="scroll">
        <table>
            <thead><tr><th>Familia</th><th>Fórmula de cantidad</th><th>Fórmula de precio</th></tr></thead>
            <tbody>
            @foreach ($formulas as $familia => [$fc, $fp])
                <tr><td><strong>{{ $familia }}</strong></td>
                    <td><input class="formula" name="f[{{ $fc }}]" value="{{ old("f.$fc", $m?->{$fc}) }}" style="text-transform:uppercase; font-family:monospace"></td>
                    <td>@if ($fp)<input class="formula" name="f[{{ $fp }}]" value="{{ old("f.$fp", $m?->{$fp}) }}" style="text-transform:uppercase; font-family:monospace">@else<span class="info">—</span>@endif</td></tr>
            @endforeach
            </tbody>
        </table>
        </div>
    </section>
    </fieldset>

    <div class="actions">
        @if ($modifica)<button class="btn">Guardar</button>@endif
        <a class="btn sec" href="{{ route('cos-materiales.index') }}">{{ $modifica ? 'Cancelar' : 'Volver' }}</a>
        @if ($m && $modifica)<button class="btn danger" form="form-eliminar" onclick="return confirm('¿Confirma el borrado?')">Eliminar</button>@endif
    </div>
</form>
@if ($m)<form id="form-eliminar" method="POST" action="{{ route('cos-materiales.destroy', $m->CODIGO) }}">@csrf @method('DELETE')</form>@endif
@endsection

@push('scripts')
<script>
// cmdUp del VB: arma la fórmula agregando variables; acá se insertan en la posición del cursor del campo activo.
(function () {
    let activo = null;
    document.querySelectorAll('input.formula').forEach(i => i.addEventListener('focus', () => { activo = i; }));
    document.querySelectorAll('button.var').forEach(b => b.addEventListener('mousedown', e => e.preventDefault()));
    document.querySelectorAll('button.var').forEach(b => b.addEventListener('click', () => {
        if (!activo) return;
        const p = activo.selectionStart ?? activo.value.length, v = activo.value;
        const txt = (p > 0 && v[p - 1] !== ' ' ? ' ' : '') + b.dataset.v + ' ';
        activo.value = v.slice(0, p) + txt + v.slice(p);
        activo.setSelectionRange(p + txt.length, p + txt.length);
    }));
})();
</script>
@endpush
