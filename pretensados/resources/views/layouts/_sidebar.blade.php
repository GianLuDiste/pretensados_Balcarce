{{-- Menú generado desde App\Support\Catalogo: módulos (nivel 1) → funcionalidades migradas que el usuario puede ver (nivel 2). --}}
@php
    $u = auth()->user();
    $menu = \App\Support\Catalogo::menuPara($u);
    $atajos = \App\Support\Catalogo::ATAJOS_ALTA;
@endphp

<aside id="sidebar" class="sidebar" aria-label="Menú principal">
    <nav>
        <ul class="menu">
            <li>
                <a class="item home-link {{ request()->routeIs('home') ? 'active' : '' }}" href="{{ route('home') }}"
                   title="Inicio" aria-label="Inicio" @if (request()->routeIs('home')) aria-current="page" @endif>
                    @include('layouts._logo-mark')
                </a>
            </li>

            @foreach ($menu as $clave => $mod)
                @php
                    $codigos = collect($mod['grupos'])->flatten(1)->pluck('codigo');
                    $activo = $codigos->contains(fn ($c) => request()->routeIs("{$c}.*"));
                @endphp
                <li class="has-sub {{ $activo ? 'open active' : '' }}">
                    <button type="button" class="item" aria-expanded="{{ $activo ? 'true' : 'false' }}" aria-controls="sub-{{ $clave }}" title="{{ $mod['nombre'] }}">
                        <svg class="ico" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">{!! \App\Support\Catalogo::icono($clave) !!}</svg>
                        <span class="txt">{{ $mod['nombre'] }}</span>
                        <svg class="chev" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="m6 9 6 6 6-6"/></svg>
                    </button>
                    <ul class="sub" id="sub-{{ $clave }}">
                        <li class="sub-title" aria-hidden="true">{{ $mod['nombre'] }}</li>
                        @foreach ($mod['grupos'] as $grupo => $items)
                            @if ($grupo !== '') <li class="sub-grupo" aria-hidden="true">{{ $grupo }}</li> @endif
                            @foreach ($items as $it)
                                @php($alta = $atajos[$it['codigo']] ?? null)
                                <li><a class="subitem {{ request()->routeIs("{$it['codigo']}.*") && ! ($alta && request()->routeIs("{$it['codigo']}.create")) ? 'active' : '' }}"
                                       href="{{ route($it['ruta']) }}">{{ $it['nombre'] }}</a></li>
                                @if ($alta && $u->puedeModificar($it['codigo']) && Route::has("{$it['codigo']}.create"))
                                    <li><a class="subitem {{ request()->routeIs("{$it['codigo']}.create") ? 'active' : '' }}"
                                           href="{{ route("{$it['codigo']}.create") }}">{{ $alta }}</a></li>
                                @endif
                            @endforeach
                        @endforeach
                    </ul>
                </li>
            @endforeach
        </ul>
    </nav>
</aside>
