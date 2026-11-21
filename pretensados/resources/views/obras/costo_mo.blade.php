@extends('layouts.app')
@section('title', 'Costo de mano de obra en obras')
@section('content')
@php($modifica = auth()->user()->puedeModificar('obr-costo-mo'))
<h1>Costo de mano de obra en obras</h1>
@if ($errors->any()) <div class="alert err" role="alert">{{ $errors->first() }}</div> @endif
<section class="panel">
    <form method="POST" action="{{ route('obr-costo-mo.store') }}" class="grid" style="align-items:end">
        @csrf
        <div><label for="costo">Costo de la hora ($)</label><input id="costo" type="number" step="any" min="0" name="costo" value="{{ old('costo', 0 + $costo) }}" @disabled(! $modifica) required></div>
        <div class="actions">@if ($modifica)<button class="btn">Guardar</button>@endif</div>
    </form>
    <p class="info" style="margin:.6rem 0 0">Es el valor que se propone al cargar horas de mano de obra en una obra.</p>
</section>
@endsection
