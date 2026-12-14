<!doctype html>
<html lang="es">
<head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <meta name="csrf-token" content="{{ csrf_token() }}">
    <title>@yield('title', 'Cotizaciones') · Pretensados Balcarce</title>
    <link rel="icon" type="image/png" href="{{ asset('img/favicon.png') }}">
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
    <link href="https://fonts.googleapis.com/css2?family=Montserrat:wght@400;500;600;700;800&display=swap" rel="stylesheet">
    <link rel="stylesheet" href="{{ asset('css/brand.css') }}?v={{ filemtime(public_path('css/brand.css')) }}">
    {{-- Recuerda si el menú quedó reducido; va en el <head> para evitar el "salto" al cargar --}}
    <script>try { if (localStorage.getItem('nav') === 'collapsed') document.documentElement.classList.add('nav-collapsed'); } catch (e) {}</script>
</head>
<body>
<div class="app">
    @auth @include('layouts._sidebar') @endauth
    <div class="scrim" id="scrim"></div>

    <div class="content">
        <header class="topbar">
            @auth
                <button type="button" class="burger" id="nav-toggle" aria-controls="sidebar" aria-expanded="true" aria-label="Mostrar u ocultar el menú">
                    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><path d="M4 6h16M4 12h16M4 18h16"/></svg>
                </button>
                <div class="quien">
                    <span>{{ auth()->user()->name }}</span>
                    <form method="POST" action="{{ route('logout') }}">@csrf <button type="submit">Cerrar sesión</button></form>
                </div>
            @endauth
        </header>

        <main class="@yield('main_class', 'page')">
            @if (session('ok')) <div class="alert ok" role="status">{{ session('ok') }}</div> @endif
            @yield('content')
        </main>
    </div>
</div>

<script>
(function () {
    var root = document.documentElement, btn = document.getElementById('nav-toggle');
    if (!btn) return;
    var movil = window.matchMedia('(max-width: 900px)');

    function sync() {
        btn.setAttribute('aria-expanded', movil.matches ? root.classList.contains('nav-open') : !root.classList.contains('nav-collapsed'));
    }
    btn.addEventListener('click', function () {
        if (movil.matches) {
            root.classList.toggle('nav-open');
        } else {
            root.classList.toggle('nav-collapsed');
            try { localStorage.setItem('nav', root.classList.contains('nav-collapsed') ? 'collapsed' : 'expanded'); } catch (e) {}
        }
        sync();
    });
    document.getElementById('scrim').addEventListener('click', function () { root.classList.remove('nav-open'); sync(); });
    document.addEventListener('keydown', function (e) {
        if (e.key === 'Escape' && root.classList.contains('nav-open')) { root.classList.remove('nav-open'); sync(); btn.focus(); }
    });
    movil.addEventListener('change', function () { root.classList.remove('nav-open'); sync(); });

    // Grupos del primer nivel (Cotizaciones): abrir / cerrar el segundo nivel
    document.querySelectorAll('.has-sub > button').forEach(function (b) {
        b.addEventListener('click', function () {
            var li = b.parentElement, abierto = !li.classList.contains('open');
            li.classList.toggle('open', abierto);
            b.setAttribute('aria-expanded', abierto);
        });
    });
    sync();
})();

// Tablas de renglones: <table data-items> con un <template> de fila (índice __i__), botón [data-agregar="#tabla"],
// botón .i-del por fila. Cálculo opcional: inputs [data-cant] y [data-precio] → celda/input [data-subtotal];
// total en [data-total="#tabla"]. Un <select> con opciones data-precio / data-unidad propone esos valores en la fila.
(function () {
    // Las opciones del <select> también llevan data-precio / data-unidad: los campos de la fila se buscan excluyendo <option>.
    const CAMPO = a => '[' + a + ']:not(option)';
    const num = v => parseFloat(String(v).replace(',', '.')) || 0;
    const fmt = v => v.toLocaleString('es-AR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    document.querySelectorAll('table[data-items]').forEach(function (tabla) {
        const tb = tabla.tBodies[0], tpl = tabla.querySelector('template');
        let n = tb.rows.length + 1000;
        function recalcular() {
            let total = 0;
            [...tb.rows].forEach(tr => {
                const c = tr.querySelector(CAMPO('data-cant')), p = tr.querySelector(CAMPO('data-precio')), s = tr.querySelector(CAMPO('data-subtotal'));
                if (c && p && s) {
                    const st = num(c.value) * num(p.value); total += st;
                    if (s.tagName === 'INPUT') s.value = st.toFixed(2); else s.textContent = fmt(st);
                }
            });
            document.querySelectorAll('[data-total="#' + tabla.id + '"]').forEach(el => {
                if (el.tagName === 'INPUT') el.value = total.toFixed(2); else el.textContent = fmt(total);
            });
            tabla.dispatchEvent(new CustomEvent('items:total', { detail: total }));
        }
        function enlazar(tr) {
            tr.querySelector('.i-del')?.addEventListener('click', () => { tr.remove(); recalcular(); });
            tr.querySelectorAll('select').forEach(sel => sel.addEventListener('change', () => {
                const o = sel.selectedOptions[0]; if (!o) return;
                const p = tr.querySelector(CAMPO('data-precio')), u = tr.querySelector(CAMPO('data-unidad'));
                if (o.dataset.precio !== undefined && p && (!p.value || num(p.value) === 0)) p.value = o.dataset.precio;
                if (o.dataset.unidad !== undefined && u) { if (u.tagName === 'INPUT') u.value = o.dataset.unidad; else u.textContent = o.dataset.unidad; }
                recalcular();
            }));
        }
        [...tb.rows].forEach(enlazar);
        tabla.addEventListener('input', recalcular);
        document.querySelectorAll('[data-agregar="#' + tabla.id + '"]').forEach(b => b.addEventListener('click', () => {
            const frag = tpl.content.cloneNode(true);
            frag.querySelectorAll('[name]').forEach(el => { el.name = el.name.replace(/__i__/g, n); });
            n++;
            const tr = frag.querySelector('tr'); tb.appendChild(frag); enlazar(tr); recalcular();
            tr.querySelector('select, input:not([type=hidden])')?.focus();
        }));
        recalcular();
    });
})();

// Formularios con grillas grandes: <form data-grilla="items"> envía items[..][..] como un solo campo items_json
// (PHP limita la cantidad de campos por formulario: max_input_vars).
document.querySelectorAll('form[data-grilla]').forEach(function (f) {
    f.addEventListener('submit', function () {
        const pref = f.dataset.grilla, datos = {};
        f.querySelectorAll('[name^="' + pref + '["]').forEach(function (el) {
            if (el.disabled || ((el.type === 'checkbox' || el.type === 'radio') && !el.checked)) return;
            const claves = el.name.slice(pref.length).match(/\[([^\]]*)\]/g).map(k => k.slice(1, -1));
            let o = datos;
            claves.forEach((k, i) => { if (i === claves.length - 1) o[k] = el.value; else o = (o[k] = o[k] || {}); });
            el.dataset.nombre = el.name; el.removeAttribute('name');
        });
        let h = f.querySelector('input[name="' + pref + '_json"]');
        if (!h) { h = document.createElement('input'); h.type = 'hidden'; h.name = pref + '_json'; f.appendChild(h); }
        h.value = JSON.stringify(datos);
        // Si el envío se cancela (p. ej. confirm), se restauran los nombres
        setTimeout(() => f.querySelectorAll('[data-nombre]').forEach(el => { el.name = el.dataset.nombre; }), 0);
    });
});
</script>
<script src="{{ asset('js/calendario.js') }}?v={{ filemtime(public_path('js/calendario.js')) }}"></script>
<script src="{{ asset('js/confirmar.js') }}?v={{ filemtime(public_path('js/confirmar.js')) }}"></script>
@stack('scripts')
</body>
</html>
