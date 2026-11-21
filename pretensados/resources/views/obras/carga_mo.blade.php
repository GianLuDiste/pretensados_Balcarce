@extends('layouts.app')
@section('title', 'Carga de mano de obra')
@section('content')
@php($modifica = auth()->user()->puedeModificar('obr-carga-mo'))
<h1>Carga de mano de obra en obras</h1>
@if ($errors->any())
    <div class="alert err" role="alert">@foreach ($errors->all() as $e){{ $e }}<br>@endforeach</div>
@endif
<section class="panel">
    <form method="GET" class="grid" style="align-items:end">
        <div class="span2"><label for="obra">Obra</label><select id="obra" name="obra" onchange="this.form.submit()"><option value="">Elegí una obra</option>
            @foreach ($obras as $o)<option value="{{ $o->IdObra }}" @selected($obra == $o->IdObra)>{{ $o->IdObra }} – {{ $o->Descripcion }} {{ $o->Estado === 'F' ? '(finalizada)' : '' }}</option>@endforeach</select></div>
        <div><label for="fecha">Fecha</label><input id="fecha" type="date" name="fecha" value="{{ $fecha }}" onchange="this.form.submit()"></div>
    </form>
    @if ($obras->isEmpty())<p class="info" style="margin:.6rem 0 0">No hay obras cargadas: creálas en Obras › Inicio de obras.</p>@endif
</section>
@if ($obra)
<form method="POST" action="{{ route('obr-carga-mo.store') }}">
    @csrf
    <input type="hidden" name="obra" value="{{ $obra }}"><input type="hidden" name="fecha" value="{{ $fecha }}">
    <fieldset class="plano" @disabled(! $modifica)>
    <section class="panel scroll">
        <table id="items" data-items>
            <thead><tr><th>Empleado</th><th class="num">Horas</th><th class="num">Costo hora</th><th class="num">Total</th><th></th></tr></thead>
            <tbody>
            @foreach ($filas as $n => $f)@include('obras._mo_fila', ['n' => $n, 'f' => ['empleado' => $f->IdEmpleado, 'horas' => 0 + $f->Cant_hs, 'costo' => 0 + $f->Costo_hora]])@endforeach
            </tbody>
            <template>@include('obras._mo_fila', ['n' => '__i__', 'f' => ['costo' => $costoHora]])</template>
        </table>
        @if ($modifica)<button type="button" class="btn sec" data-agregar="#items" style="margin-top:.6rem">Agregar empleado</button>@endif
        <p style="text-align:right; margin:.6rem 0 0"><strong>Total $ <span data-total="#items"></span></strong></p>
    </section>
    </fieldset>
    <div class="actions">@if ($modifica)<button class="btn">Guardar</button>@endif</div>
</form>
@endif
@endsection
