@extends('layouts.app')
@section('title', 'Accesos')
@section('main_class', 'page ancha')
@section('content')
@php($puedeModificar = auth()->user()->puedeModificar('accesos'))
<h1>Accesos</h1>

@if ($errors->any()) <div class="alert err" role="alert">{{ $errors->first() }}</div> @endif

<p class="info">Cada acceso es una funcionalidad del sistema (una opción del menú). En cada perfil se le asigna <strong>solo consulta</strong> o <strong>modificación</strong>;
    las consultas e informes solo tienen consulta. Los accesos marcados <span class="badge">sistema</span> los usa el sistema y no se pueden eliminar.</p>
@if ($puedeModificar)
    <div class="actions" style="margin-bottom:1rem"><a class="btn" href="{{ route('accesos.create') }}">Nuevo acceso</a></div>
@endif

<section class="panel scroll">
    <table>
        <thead><tr><th>Acceso</th><th>Código</th><th>Descripción</th><th>Niveles</th><th class="num">Perfiles</th><th><span class="sr-only">Acciones</span></th></tr></thead>
        <tbody>
        @forelse ($accesos->getCollection()->groupBy(fn ($a) => $a->modulo ?? 'otros') as $lista)
            <tr class="fila-grupo"><th colspan="6">{{ $lista->first()->nombreModulo() }}</th></tr>
            @foreach ($lista as $a)
                <tr>
                    <td><strong>{{ $a->grupo ? "{$a->grupo} › " : '' }}{{ $a->nombre }}</strong></td>
                    <td><code>{{ $a->codigo }}</code> @if ($a->esDelSistema()) <span class="badge" title="Lo usa el sistema: no se puede eliminar">sistema</span> @endif</td>
                    <td>{{ $a->descripcion }}</td>
                    <td>{{ $a->solo_consulta ? 'Consulta' : 'Consulta / Modificación' }}</td>
                    <td class="num">{{ $a->perfiles_count }}</td>
                    <td class="iconos">
                        @include('layouts._ico-abrir', ['href' => route('accesos.edit', $a), 'modifica' => $puedeModificar, 'que' => "acceso {$a->nombre}"])
                    </td>
                </tr>
            @endforeach
        @empty
            <tr><td colspan="6" class="info">No hay accesos.</td></tr>
        @endforelse
        </tbody>
    </table>
</section>
{{ $accesos->links('vendor.pagination.brand') }}
@endsection
