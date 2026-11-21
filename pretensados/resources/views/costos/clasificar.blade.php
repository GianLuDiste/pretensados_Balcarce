@extends('layouts.app')
@section('title', 'Clasificar artículos')
@section('main_class', 'page ancha')
@section('content')
@php($modifica = auth()->user()->puedeModificar('cos-clasificar'))
<h1>Clasificación de artículos por tipo</h1>
<p class="info">Elegí el tipo de artículo (define qué cómputo de costos usa) y marcá los artículos que pertenecen a él.</p>

<section class="panel">
    <form method="GET" class="grid" style="align-items:end">
        <div><label for="tipo-sel">Tipo de artículo</label>
            <select id="tipo-sel" name="tipo" onchange="this.form.submit()">
                <option value="">Elegí un tipo</option>
                @foreach ($tipos as $t)<option value="{{ $t->IdTipo_Articulo }}" @selected($tipo == $t->IdTipo_Articulo)>{{ $t->Descripcion }}</option>@endforeach
            </select></div>
    </form>
</section>

@if ($tipo)
<form method="POST" action="{{ route('cos-clasificar.store') }}" data-grilla="articulos">
    @csrf
    <input type="hidden" name="tipo" value="{{ $tipo }}">
    <fieldset class="plano" @disabled(! $modifica)>
    <section class="panel scroll">
        @include('layouts._filtro-grilla', ['tabla' => 'grilla'])
        <label class="check-line" style="margin-bottom:.5rem"><input type="checkbox" id="ver-marcados"> Ver solo los marcados</label>
        <table id="grilla">
            <thead><tr><th style="width:3rem"></th><th>Identificación</th><th>Descripción</th><th>Tipo actual</th></tr></thead>
            <tbody>
            @foreach ($articulos as $a)
                <tr>
                    <td><input type="checkbox" class="art" name="articulos[{{ $a->CODIGO }}]" value="{{ $a->CODIGO }}" @checked($a->IdTipo_Articulo == $tipo) aria-label="{{ $a->IDENTIFICACION }}"></td>
                    <td><strong>{{ $a->IDENTIFICACION }}</strong></td><td>{{ $a->DESCRIPCION }}</td>
                    <td>{{ $a->TIPO }}</td>
                </tr>
            @endforeach
            </tbody>
        </table>
    </section>
    </fieldset>
    <div class="actions">@if ($modifica)<button class="btn" onclick="return confirm('¿Confirma que los artículos seleccionados son del tipo indicado?')">Grabar</button>@endif</div>
</form>
@endif
@endsection

@push('scripts')
<script>
document.getElementById('ver-marcados')?.addEventListener('change', function () {
    document.querySelectorAll('#grilla tbody tr').forEach(tr => { tr.style.display = this.checked && !tr.querySelector('.art').checked ? 'none' : ''; });
});
</script>
@endpush
