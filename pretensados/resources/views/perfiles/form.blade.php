@extends('layouts.app')
@section('title', $perfil->exists ? 'Perfil' : 'Nuevo perfil')

@php
    $v = fn ($k) => old($k, $perfil->{$k});
    $nivelDe = fn ($a) => old("accesos.{$a->id}", $niveles[$a->codigo] ?? '');
    $usuariosMarcados = array_map('intval', old('usuarios', $perfil->usuarios->pluck('id')->all()));
    $porModulo = $accesos->groupBy(fn ($a) => $a->modulo ?? 'otros');
@endphp

@section('content')
<h1>{{ $perfil->exists ? "Perfil «{$perfil->nombre}»" : 'Nuevo perfil' }}</h1>

@if ($errors->any())
    <div class="alert err" role="alert"><strong>Revisá estos datos:</strong>
        <ul style="margin:.4rem 0 0 1.1rem; padding:0">@foreach ($errors->all() as $e)<li>{{ $e }}</li>@endforeach</ul>
    </div>
@endif

<form method="POST" action="{{ $perfil->exists ? route('perfiles.update', $perfil) : route('perfiles.store') }}" autocomplete="off">
    @csrf
    @if ($perfil->exists) @method('PUT') @endif

    <fieldset class="plano" @disabled($soloLectura)>
    <section class="panel">
        <h2>Datos</h2>
        <div class="grid">
            <div><label for="nombre">Nombre</label><input id="nombre" name="nombre" maxlength="100" value="{{ $v('nombre') }}" required></div>
            <div class="span2"><label for="descripcion">Descripción</label><input id="descripcion" name="descripcion" maxlength="255" value="{{ $v('descripcion') }}"></div>
        </div>
    </section>

    <section class="panel">
        <h2>Accesos del perfil</h2>
        @if ($perfil->es_admin)
            <p class="info" style="margin:0">El perfil Administrador tiene <strong>modificación en todos los accesos</strong>, incluidos los que se agreguen en el futuro. No necesita configuración.</p>
        @else
            <p class="info" style="margin-top:0"><strong>Solo consulta:</strong> ver, buscar e imprimir. <strong>Modificación:</strong> además, dar de alta, modificar y eliminar.
                Las consultas e informes solo tienen nivel de consulta. Abrí cada módulo para ver sus opciones.</p>
            @foreach ($porModulo as $modulo => $lista)
                @php
                    $conAcceso = $lista->filter(fn ($a) => $nivelDe($a) !== '')->count();
                    $nombreModulo = $lista->first()->nombreModulo();
                @endphp
                <details class="modulo-accesos" data-modulo="{{ $modulo }}" @if ($errors->has('accesos.*')) open @endif>
                    <summary>
                        <strong>{{ $nombreModulo }}</strong>
                        <span class="info cuenta" data-total="{{ $lista->count() }}">{{ $conAcceso }} de {{ $lista->count() }} con acceso</span>
                    </summary>
                    @unless ($soloLectura)
                        <div class="actions todo-modulo" style="margin:.4rem 0 .6rem">
                            <span class="info">Todo el módulo:</span>
                            <button type="button" class="btn sec chico" data-nivel="">Sin acceso</button>
                            <button type="button" class="btn sec chico" data-nivel="C">Solo consulta</button>
                            <button type="button" class="btn sec chico" data-nivel="M">Modificación</button>
                        </div>
                    @endunless
                    <div class="scroll">
                    <table>
                        <thead><tr><th>Opción del menú</th><th>Nivel</th></tr></thead>
                        <tbody>
                        @foreach ($lista as $a)
                            @if ($a->grupo && ($loop->first || $lista[$loop->index - 1]->grupo !== $a->grupo))
                                <tr class="fila-grupo"><th colspan="2">{{ $a->grupo }}</th></tr>
                            @endif
                            <tr>
                                <td><strong>{{ $a->nombre }}</strong>@if ($a->descripcion)<br><span class="info">{{ $a->descripcion }}</span>@endif</td>
                                <td>
                                    <div class="niveles" role="radiogroup" aria-label="Nivel en {{ $a->nombre }}">
                                        <label class="check-line"><input type="radio" name="accesos[{{ $a->id }}]" value="" @checked($nivelDe($a) === '')> Sin acceso</label>
                                        <label class="check-line"><input type="radio" name="accesos[{{ $a->id }}]" value="C" @checked($nivelDe($a) === 'C')> {{ $a->solo_consulta ? 'Consulta' : 'Solo consulta' }}</label>
                                        @unless ($a->solo_consulta)
                                            <label class="check-line"><input type="radio" name="accesos[{{ $a->id }}]" value="M" @checked($nivelDe($a) === 'M')> Modificación</label>
                                        @endunless
                                    </div>
                                </td>
                            </tr>
                        @endforeach
                        </tbody>
                    </table>
                    </div>
                </details>
            @endforeach
        @endif
    </section>

    <section class="panel">
        <h2>Usuarios con este perfil</h2>
        @if ($usuarios->isEmpty())
            <p class="info" style="margin:0">No hay usuarios cargados.</p>
        @else
            <div class="grid">
                @foreach ($usuarios as $u)
                    <label class="check-line">
                        <input type="checkbox" name="usuarios[]" value="{{ $u->id }}" @checked(in_array($u->id, $usuariosMarcados, true))>
                        {{ $u->name }} <span class="info">({{ $u->username }})</span>
                        @unless ($u->activo) <span class="badge off">Inactivo</span> @endunless
                    </label>
                @endforeach
            </div>
        @endif
    </section>
    </fieldset>

    <div class="actions">
        @unless ($soloLectura) <button class="btn">Guardar</button> @endunless
        <a class="btn sec" href="{{ route('perfiles.index') }}">{{ $soloLectura ? 'Volver' : 'Cancelar' }}</a>
        @if ($perfil->exists && ! $perfil->es_admin && ! $soloLectura)
            <button class="btn danger" form="form-eliminar"
                onclick="return confirm('¿Confirma la eliminación del perfil «{{ addslashes($perfil->nombre) }}»?')">Eliminar</button>
        @endif
    </div>
</form>

@if ($perfil->exists && ! $perfil->es_admin)
    <form id="form-eliminar" method="POST" action="{{ route('perfiles.destroy', $perfil) }}">@csrf @method('DELETE')</form>
@endif
@endsection

@push('scripts')
<script>
// Botones "Todo el módulo" y contador de opciones con acceso por módulo.
document.querySelectorAll('details.modulo-accesos').forEach(function (det) {
    const cuenta = det.querySelector('.cuenta');
    function contar() {
        const n = [...det.querySelectorAll('input[type=radio]:checked')].filter(r => r.value !== '').length;
        cuenta.textContent = n + ' de ' + cuenta.dataset.total + ' con acceso';
    }
    det.querySelectorAll('.todo-modulo button').forEach(function (b) {
        b.addEventListener('click', function () {
            det.querySelectorAll('.niveles').forEach(function (g) {
                // Si el acceso es de solo consulta y se pide M, queda en consulta.
                const r = g.querySelector('input[value="' + b.dataset.nivel + '"]') || g.querySelector('input[value="C"]');
                r.checked = true;
            });
            contar();
        });
    });
    det.addEventListener('change', contar);
});
</script>
@endpush
