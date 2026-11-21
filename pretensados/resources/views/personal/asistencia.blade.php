@extends('layouts.app')
@section('title', 'Control de asistencia')
@section('content')
@php
    $modifica = auth()->user()->puedeModificar('per-asistencia');
    $codigos = \App\Http\Controllers\Personal\AsistenciaController::CODIGOS;
    $domingo = \Illuminate\Support\Carbon::parse($fecha)->isSunday();
@endphp
<h1>Control de asistencia</h1>
@if ($errors->any()) <div class="alert err" role="alert">{{ $errors->first() }}</div> @endif

<section class="panel">
    <form method="GET" class="grid" style="align-items:end">
        <div><label for="fecha-sel">Fecha</label><input id="fecha-sel" type="date" name="fecha" value="{{ $fecha }}" onchange="this.form.submit()"></div>
        <div class="actions">@if (Route::has('per-inf-asist-mes.index'))<a class="btn sec" href="{{ route('per-inf-asist-mes.index', ['mes' => substr($fecha, 0, 7), 'ver' => 1]) }}">Asistencia del mes</a>@endif</div>
    </form>
    @if ($nueva)<p class="info" style="margin:.6rem 0 0">Día sin carga: se propone a todos como Presentes.</p>@endif
    @if ($domingo)<p class="info tag-err" style="margin:.4rem 0 0">Atención: la fecha elegida es DOMINGO.</p>@endif
</section>

<form method="POST" action="{{ route('per-asistencia.store') }}">
    @csrf
    <input type="hidden" name="fecha" value="{{ $fecha }}">
    <datalist id="codigos">@foreach ($codigos as $c => $t)<option value="{{ $c }}">{{ $t }}</option>@endforeach</datalist>
    <fieldset class="plano" @disabled(! $modifica)>
    <section class="panel scroll">
        <table>
            <thead><tr><th>Turno</th><th>Empleado</th><th>Asistencia</th></tr></thead>
            <tbody>
            @foreach ($empleados as $e)
                <tr><td>{{ $e->TURNO_NOMBRE ?? $e->TURNO }}</td><td><strong>{{ $e->DESCRIPCION }}</strong></td>
                    <td><input name="asist[{{ $e->CODIGO }}]" list="codigos" maxlength="50" style="width:9rem; text-transform:uppercase"
                        value="{{ old("asist.{$e->CODIGO}", $nueva ? 'P' : ($cargada[$e->CODIGO] ?? '')) }}" aria-label="Asistencia de {{ $e->DESCRIPCION }}"></td></tr>
            @endforeach
            </tbody>
        </table>
        <p class="info">Códigos: @foreach ($codigos as $c => $t)<strong>{{ $c }}</strong> {{ $t }}@if (! $loop->last) · @endif @endforeach</p>
    </section>
    </fieldset>
    <div class="actions">@if ($modifica)<button class="btn" @if ($domingo) onclick="return confirm('Se ha seleccionado un día DOMINGO. ¿Continúa?')" @endif>Grabar asistencia</button>@endif</div>
</form>
@endsection
