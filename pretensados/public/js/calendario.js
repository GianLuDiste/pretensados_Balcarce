/* =====================================================================
   Calendario propio para TODOS los <input type="date"> y <input type="month">.
   - El input sigue siendo el nativo: mismo name, value (AAAA-MM-DD / AAAA-MM), required, min, max y evento change.
     Por eso no hay que tocar ninguna vista ni controlador; también funciona con filas agregadas por JS.
   - Se abre al hacer clic en el campo (o Alt+↓ / F4). Con el calendario abierto:
       ← → ↑ ↓ mueven el día · RePág / AvPág cambian el mes · Enter elige · Esc cierra.
   - Para dejar un campo con el calendario del navegador: data-calendario="nativo".
   ===================================================================== */
(function () {
    'use strict';
    const MESES = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];
    const MESES_C = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic'];
    const DIAS = ['Lu', 'Ma', 'Mi', 'Ju', 'Vi', 'Sá', 'Do'];
    const SELECTOR = 'input[type=date]:not([data-calendario=nativo]), input[type=month]:not([data-calendario=nativo])';

    const pad = n => String(n).padStart(2, '0');
    const aIso = d => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
    const aIsoMes = d => d.getFullYear() + '-' + pad(d.getMonth() + 1);
    const leer = s => { const m = /^(\d{4})-(\d{2})(?:-(\d{2}))?$/.exec(s || ''); return m ? new Date(+m[1], +m[2] - 1, +(m[3] || 1)) : null; };
    const mismoDia = (a, b) => a && b && a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth() && a.getDate() === b.getDate();
    const sumarDias = (d, n) => new Date(d.getFullYear(), d.getMonth(), d.getDate() + n);
    const sumarMeses = (d, n) => { const r = new Date(d.getFullYear(), d.getMonth() + n, 1); r.setDate(Math.min(d.getDate(), new Date(r.getFullYear(), r.getMonth() + 1, 0).getDate())); return r; };

    const ico = p => '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="' + p + '"/></svg>';

    let pop = null, input = null, vista = 'dias', cursor = null, esMes = false;
    let elTit, elTitTxt, elTitFlecha, elDias, elGrilla, elHoy, elBorrar, botonesDias, botonesGrilla, repetir = null;

    // Todo el calendario se arma UNA vez; después solo se actualizan textos y clases (ver dibujar()).
    function crear() {
        pop = document.createElement('div');
        pop.className = 'cal';
        pop.setAttribute('role', 'dialog');
        pop.setAttribute('aria-label', 'Elegir fecha');
        pop.hidden = true;
        pop.innerHTML =
            '<div class="cal-cab">' +
                '<button type="button" class="cal-nav" data-nav="-1" aria-label="Anterior">' + ico('M15 18l-6-6 6-6') + '</button>' +
                '<button type="button" class="cal-tit" data-subir><span></span>' + ico('M6 9l6 6 6-6') + '</button>' +
                '<button type="button" class="cal-nav" data-nav="1" aria-label="Siguiente">' + ico('M9 6l6 6-6 6') + '</button>' +
            '</div>' +
            '<div class="cal-vista-dias"><div class="cal-sem">' + DIAS.map(d => '<span>' + d + '</span>').join('') + '</div>' +
                '<div class="cal-dias">' + '<button type="button" class="cal-d"></button>'.repeat(42) + '</div></div>' +
            '<div class="cal-grilla">' + '<button type="button" class="cal-c"></button>'.repeat(12) + '</div>' +
            '<div class="cal-pie"><button type="button" class="cal-link" data-hoy></button>' +
                '<button type="button" class="cal-link suave" data-borrar>Borrar</button></div>';
        elTit = pop.querySelector('.cal-tit');
        elTitTxt = elTit.querySelector('span');
        elTitFlecha = elTit.querySelector('svg');
        elDias = pop.querySelector('.cal-vista-dias');
        elGrilla = pop.querySelector('.cal-grilla');
        elHoy = pop.querySelector('[data-hoy]');
        elBorrar = pop.querySelector('[data-borrar]');
        botonesDias = [...pop.querySelectorAll('.cal-d')];
        botonesGrilla = [...pop.querySelectorAll('.cal-c')];
        document.body.appendChild(pop);
        pop.addEventListener('mousedown', e => e.preventDefault());   // el foco queda en el input
        pop.addEventListener('click', onClickPop);

        // Flechas: cada apretada cuenta en el momento (pointerdown); dejándola apretada sigue avanzando mes a mes
        pop.addEventListener('pointerdown', e => {
            const b = e.target.closest('[data-nav]');
            if (!b || e.button !== 0) return;
            e.preventDefault();
            const n = +b.dataset.nav;
            navegar(n);
            pararRepeticion();
            repetir = setTimeout(function seguir() { navegar(n); repetir = setTimeout(seguir, 140); }, 450);
        });
        ['pointerup', 'pointerleave', 'pointercancel'].forEach(ev => pop.addEventListener(ev, pararRepeticion));
        pop.addEventListener('pointerout', e => { if (e.target.closest('[data-nav]')) pararRepeticion(); });   // se fue de la flecha
    }
    function pararRepeticion() { if (repetir) { clearTimeout(repetir); repetir = null; } }

    function navegar(n) {
        if (!input) return;
        cursor = vista === 'dias' ? sumarMeses(cursor, n) : new Date(cursor.getFullYear() + n * (vista === 'meses' ? 1 : 12), cursor.getMonth(), 1);
        render();
    }

    // ---------- límites (min / max) ----------
    function limite(attr) { return leer(input.getAttribute(attr)); }
    function fueraDeRango(d, unidad) {
        const min = limite('min'), max = limite('max');
        if (unidad === 'dia') return (min && d < min) || (max && d > max);
        if (unidad === 'mes') {
            const fin = new Date(d.getFullYear(), d.getMonth() + 1, 0);
            return (min && fin < new Date(min.getFullYear(), min.getMonth(), 1)) || (max && d > max);
        }
        return (min && d.getFullYear() < min.getFullYear()) || (max && d.getFullYear() > max.getFullYear());
    }

    // ---------- dibujo ----------
    // Los botones (42 días, 12 meses/años) se crean una sola vez y en cada cambio solo se actualiza lo que cambió:
    // dibujar es tan barato que se hace en el mismo clic, y el mes que se ve siempre acompaña al clic.
    function render() { if (input) dibujar(); }
    const renderYa = render;
    function poner(b, txt, cls, dis) {   // toca el DOM solo si algo cambió
        if (b.textContent !== txt) b.textContent = txt;
        if (b.className !== cls) b.className = cls;
        if (b.disabled !== dis) b.disabled = dis;
    }

    function dibujar() {
        const sel = leer(input.value), hoy = new Date();
        const y = cursor.getFullYear(), m = cursor.getMonth();
        let titulo;
        elDias.hidden = vista !== 'dias';
        elGrilla.hidden = vista === 'dias';

        if (vista === 'dias') {
            titulo = MESES[m] + ' ' + y;
            const corrimiento = (new Date(y, m, 1).getDay() + 6) % 7;   // semana desde el lunes
            botonesDias.forEach((b, i) => {
                const d = new Date(y, m, 1 - corrimiento + i);
                let cls = 'cal-d';
                if (d.getMonth() !== m) cls += ' fuera';
                if (mismoDia(d, hoy)) cls += ' hoy';
                if (mismoDia(d, sel)) cls += ' sel';
                if (mismoDia(d, cursor)) cls += ' cursor';
                poner(b, String(d.getDate()), cls, !!fueraDeRango(d, 'dia'));
                b.dataset.v = aIso(d);
            });
        } else if (vista === 'meses') {
            titulo = String(y);
            botonesGrilla.forEach((b, i) => {
                let cls = 'cal-c';
                if (y === hoy.getFullYear() && i === hoy.getMonth()) cls += ' hoy';
                if (sel && y === sel.getFullYear() && i === sel.getMonth()) cls += ' sel';
                if (i === m) cls += ' cursor';
                poner(b, MESES_C[i], cls, !!fueraDeRango(new Date(y, i, 1), 'mes'));
                b.dataset.tipo = 'mes';
                b.dataset.n = i;
            });
        } else {
            const desde = y - (y % 12);
            titulo = desde + ' – ' + (desde + 11);
            botonesGrilla.forEach((b, i) => {
                const a = desde + i;
                let cls = 'cal-c';
                if (a === hoy.getFullYear()) cls += ' hoy';
                if (sel && a === sel.getFullYear()) cls += ' sel';
                if (a === y) cls += ' cursor';
                poner(b, String(a), cls, !!fueraDeRango(new Date(a, 0, 1), 'anio'));
                b.dataset.tipo = 'anio';
                b.dataset.n = a;
            });
        }

        if (elTitTxt.textContent !== titulo) elTitTxt.textContent = titulo;
        elTit.disabled = vista === 'anios';
        elTitFlecha.style.display = vista === 'anios' ? 'none' : '';
        elHoy.textContent = esMes ? 'Este mes' : 'Hoy';
        elBorrar.hidden = !!input.required || !input.value;
    }

    // ---------- abrir / cerrar ----------
    function abrir(el) {
        if (el.disabled || el.readOnly) return;
        if (!pop) crear();
        input = el;
        esMes = el.type === 'month';
        vista = esMes ? 'meses' : 'dias';
        cursor = leer(el.value) || (function () { const h = new Date(); return new Date(h.getFullYear(), h.getMonth(), h.getDate()); })();
        renderYa();   // al abrir, dibujado ya (para medir su tamaño y ubicarlo)
        pop.hidden = false;
        posicionar();
        requestAnimationFrame(() => pop.classList.add('abierto'));
        el.setAttribute('aria-expanded', 'true');
    }
    function cerrar() {
        if (!pop || pop.hidden) return;
        pararRepeticion();
        pop.hidden = true;
        pop.classList.remove('abierto');
        input && input.setAttribute('aria-expanded', 'false');
        input = null;
    }
    function posicionar() {
        const r = input.getBoundingClientRect(), w = pop.offsetWidth, h = pop.offsetHeight, m = 6;
        let top = r.bottom + m, left = r.left;
        if (top + h > window.innerHeight - 8 && r.top - h - m > 8) top = r.top - h - m;   // no entra abajo: va arriba
        left = Math.max(8, Math.min(left, window.innerWidth - w - 8));
        pop.style.top = top + 'px';
        pop.style.left = left + 'px';
    }

    function elegir(valor) {
        input.value = valor;
        input.dispatchEvent(new Event('input', { bubbles: true }));
        input.dispatchEvent(new Event('change', { bubbles: true }));
        const el = input;
        cerrar();
        el.focus();
    }

    // ---------- clics dentro del calendario ----------
    function onClickPop(e) {
        const b = e.target.closest('button');
        if (!b || b.disabled) return;
        if (b.dataset.v) return elegir(b.dataset.v);
        if (b.dataset.nav) {
            // Con el mouse ya se movió en el pointerdown; acá solo cuenta una activación sin mouse (e.detail === 0)
            if (e.detail === 0) navegar(+b.dataset.nav);
            return;
        } else if ('subir' in b.dataset) {
            vista = vista === 'dias' ? 'meses' : 'anios';
        } else if (b.dataset.tipo === 'mes') {
            cursor = new Date(cursor.getFullYear(), +b.dataset.n, 1);
            if (esMes) return elegir(aIsoMes(cursor));
            vista = 'dias';
        } else if (b.dataset.tipo === 'anio') {
            cursor = new Date(+b.dataset.n, cursor.getMonth(), 1);
            vista = 'meses';
        } else if ('hoy' in b.dataset) {
            const h = new Date();
            return elegir(esMes ? aIsoMes(h) : aIso(h));
        } else if ('borrar' in b.dataset) {
            return elegir('');
        }
        render();
    }

    // ---------- eventos globales ----------
    document.addEventListener('click', function (e) {
        const el = e.target.closest && e.target.closest(SELECTOR);
        if (el) { e.preventDefault(); if (el !== input) abrir(el); return; }
        // e.target.isConnected: un botón del calendario que se acaba de redibujar (cambio de mes) ya no está en la página, pero no es un clic afuera
        if (pop && e.target.isConnected && !pop.contains(e.target)) cerrar();
    });

    document.addEventListener('keydown', function (e) {
        const el = e.target.closest && e.target.closest(SELECTOR);
        if (!el) return;
        const abierto = pop && !pop.hidden && input === el;
        if (!abierto) {
            if ((e.altKey && e.key === 'ArrowDown') || e.key === 'F4') { e.preventDefault(); abrir(el); }
            return;
        }
        if (e.key === 'Escape') { e.preventDefault(); cerrar(); return; }
        if (e.key === 'Tab') { cerrar(); return; }
        const paso = esMes || vista !== 'dias'
            ? { ArrowLeft: -1, ArrowRight: 1, ArrowUp: -3, ArrowDown: 3 }
            : { ArrowLeft: -1, ArrowRight: 1, ArrowUp: -7, ArrowDown: 7 };
        if (e.key in paso) {
            e.preventDefault();
            if (vista === 'dias') cursor = sumarDias(cursor, paso[e.key]);
            else if (vista === 'meses') cursor = new Date(cursor.getFullYear(), cursor.getMonth() + paso[e.key], 1);
            else cursor = new Date(cursor.getFullYear() + paso[e.key], cursor.getMonth(), 1);
        } else if (e.key === 'PageUp' || e.key === 'PageDown') {
            e.preventDefault();
            const n = e.key === 'PageUp' ? -1 : 1;
            cursor = vista === 'dias' ? sumarMeses(cursor, n) : new Date(cursor.getFullYear() + n * (vista === 'meses' ? 1 : 12), cursor.getMonth(), 1);
        } else if (e.key === 'Enter') {
            e.preventDefault();
            if (vista === 'dias') { if (!fueraDeRango(cursor, 'dia')) elegir(aIso(cursor)); return; }
            if (vista === 'meses') { if (esMes) { elegir(aIsoMes(cursor)); return; } vista = 'dias'; }
            else vista = 'meses';
        } else {
            return;   // cualquier otra tecla: se escribe la fecha a mano en el input
        }
        render();
    });

    // Si escriben la fecha a mano con el calendario abierto, el calendario la sigue
    document.addEventListener('input', function (e) {
        if (!pop || pop.hidden || e.target !== input) return;
        const d = leer(input.value);
        if (d) { cursor = d; render(); }
    });

    window.addEventListener('resize', cerrar);
    document.addEventListener('scroll', function (e) { if (pop && !pop.hidden && !pop.contains(e.target)) posicionar(); }, true);
})();
