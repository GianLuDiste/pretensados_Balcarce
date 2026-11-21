@extends('layouts.app')
@section('title', 'Mano de obra de accesorios')
@section('content')
@php($modifica = auth()->user()->puedeModificar('cos-mano-obra-global'))
<h1>Mano de obra de accesorios (global)</h1>
<p class="info">Aplica el mismo valor de hora de mano de obra a <strong>todos los tipos de artículo salvo Columnas</strong>.</p>
@if ($errors->any()) <div class="alert err" role="alert">{{ $errors->first() }}</div> @endif
<section class="panel">
    <p style="margin-top:0">Valores actuales: @foreach ($actual as $a)<strong>$ {{ number_format($a->Costo_MObra, 2, ',', '.') }}</strong> ({{ $a->n }} tipos)@if (! $loop->last), @endif @endforeach</p>
    <form method="POST" action="{{ route('cos-mano-obra-global.store') }}" class="grid" style="align-items:end">
        @csrf
        <fieldset class="plano" @disabled(! $modifica) style="display:contents">
        <div><label for="valor">Valor de la hora de mano de obra</label><input id="valor" type="number" step="any" min="0" name="valor" value="{{ old('valor') }}" required></div>
        <div class="actions">@if ($modifica)<button class="btn" onclick="return confirm('¿Confirma el valor de la mano de obra para TODOS los accesorios?')">Aplicar a todos los accesorios</button>@endif</div>
        </fieldset>
    </form>
</section>
@endsection
