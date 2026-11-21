@extends('layouts.app')
@section('title', 'Costos de mano de obra')
@section('content')
@php($modifica = auth()->user()->puedeModificar('cos-mano-obra'))
<h1>Costos de mano de obra</h1>
<p class="info">Valor de la hora de mano de obra para cada tipo de artículo. Se usa al agregar mano de obra en el cómputo de costos.</p>
@if ($errors->any()) <div class="alert err" role="alert">{{ $errors->first() }}</div> @endif
<form method="POST" action="{{ route('cos-mano-obra.store') }}">
    @csrf
    <fieldset class="plano" @disabled(! $modifica)>
    <section class="panel scroll">
        <table>
            <thead><tr><th>Tipo de artículo</th><th class="num">Costo mano de obra</th></tr></thead>
            <tbody>
            @foreach ($tipos as $t)
                <tr><td><strong>{{ $t->Descripcion }}</strong></td>
                    <td class="num"><input type="number" step="any" min="0" name="costo[{{ $t->IdTipo_Articulo }}]" value="{{ old("costo.{$t->IdTipo_Articulo}", 0 + $t->Costo_MObra) }}" style="width:9rem" required></td></tr>
            @endforeach
            </tbody>
        </table>
    </section>
    </fieldset>
    <div class="actions">@if ($modifica)<button class="btn" onclick="return confirm('¿Confirma la actualización de los costos?')">Guardar</button>@endif</div>
</form>
@endsection
