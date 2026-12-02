/* =====================================================================
   Confirmación propia (reemplaza al confirm() del navegador).
   Uso en las vistas:
     <button data-confirmar="¿Confirma borrar la orden 123?">Eliminar</button>   botón o link
     <form data-confirmar="¿Confirma …?">                                          al enviar el formulario
     data-confirmar-si="selector"   pregunta solo si ese selector encuentra algo (p. ej. un checkbox tildado)
   El botón de aceptar lleva el texto del botón que se apretó (Eliminar, Grabar…); si es .danger, va en rojo.
   Se cierra con Cancelar, con Esc o haciendo clic afuera. Mientras está abierta, la pantalla de atrás no recibe clics.
   ===================================================================== */
(function () {
    'use strict';
    const ICO_OK = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="12" r="9"/><path d="M12 8v5M12 16.5v.01"/></svg>';
    const ICO_PELIGRO = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 7h16M10 11v6M14 11v6M6 7l1 12a2 2 0 0 0 2 2h6a2 2 0 0 0 2-2l1-12M9 7V4h6v3"/></svg>';

    let dlg = null, resolver = null, apretoAfuera = false;

    function crear() {
        dlg = document.createElement('dialog');
        dlg.className = 'confirmar';
        dlg.setAttribute('aria-labelledby', 'conf-titulo');
        dlg.setAttribute('aria-describedby', 'conf-msg');
        dlg.innerHTML =
            '<form method="dialog">' +
                '<div class="conf-cuerpo"><div class="conf-ico"></div>' +
                    '<div><h2 class="conf-titulo" id="conf-titulo"></h2><p class="conf-msg" id="conf-msg"></p></div></div>' +
                '<div class="conf-pie">' +
                    '<button type="submit" value="no" class="btn sec" data-no>Cancelar</button>' +
                    '<button type="submit" value="si" class="btn" data-si></button>' +
                '</div>' +
            '</form>';
        document.body.appendChild(dlg);

        // Clic afuera = el clic cae en el propio <dialog> (su fondo). Se exige que empiece Y termine afuera,
        // para no cerrarla si alguien arrastra el mouse desde adentro (p. ej. al seleccionar texto).
        dlg.addEventListener('mousedown', e => { apretoAfuera = e.target === dlg; });
        dlg.addEventListener('click', e => { if (e.target === dlg && apretoAfuera) dlg.close('no'); apretoAfuera = false; });
        dlg.addEventListener('close', () => {
            const r = resolver; resolver = null;
            if (r) r(dlg.returnValue === 'si');
        });
    }

    /** Muestra la confirmación. Devuelve una promesa con true (aceptó) o false. */
    function preguntar(mensaje, origen) {
        if (!dlg) crear();
        if (resolver) return Promise.resolve(false);   // ya hay una abierta
        const peligro = !!(origen && origen.classList && origen.classList.contains('danger'));
        let etiqueta = (origen && origen.tagName !== 'FORM' ? (origen.value && origen.tagName === 'INPUT' ? origen.value : origen.textContent) : '').trim();
        if (!etiqueta || etiqueta.length > 30) etiqueta = 'Aceptar';

        dlg.classList.toggle('peligro', peligro);
        dlg.querySelector('.conf-ico').innerHTML = peligro ? ICO_PELIGRO : ICO_OK;
        dlg.querySelector('.conf-titulo').textContent = peligro ? etiqueta : 'Confirmar';
        dlg.querySelector('.conf-msg').textContent = mensaje;
        const si = dlg.querySelector('[data-si]');
        si.textContent = etiqueta;
        si.className = 'btn' + (peligro ? ' peligro-lleno' : '');
        dlg.returnValue = '';

        return new Promise(res => {
            resolver = res;
            dlg.showModal();
            // Para borrar, el foco arranca en Cancelar (un Enter sin querer no borra nada)
            (peligro ? dlg.querySelector('[data-no]') : si).focus();
        });
    }
    window.confirmar = preguntar;

    // Botones y links con data-confirmar
    document.addEventListener('click', function (e) {
        const el = e.target.closest && e.target.closest('[data-confirmar]:not(form)');
        if (!el) return;
        if (el.dataset.confirmado) { delete el.dataset.confirmado; return; }   // ya aceptado: sigue normal
        if (el.dataset.confirmarSi && !document.querySelector(el.dataset.confirmarSi)) return;
        // Si el formulario tiene errores, primero que el navegador los muestre (no tiene sentido preguntar)
        const f = el.form;
        if (f && el.type === 'submit' && !f.noValidate && !el.formNoValidate && !f.checkValidity()) return;
        e.preventDefault();
        e.stopImmediatePropagation();
        preguntar(el.dataset.confirmar, el).then(ok => {
            if (!ok) return;
            el.dataset.confirmado = '1';
            el.click();
        });
    }, true);

    // Formularios con data-confirmar
    document.addEventListener('submit', function (e) {
        const f = e.target;
        if (!f.matches('form[data-confirmar]')) return;
        if (f.dataset.confirmado) { delete f.dataset.confirmado; return; }
        if (f.dataset.confirmarSi && !document.querySelector(f.dataset.confirmarSi)) return;
        e.preventDefault();
        e.stopImmediatePropagation();
        const boton = e.submitter || null;
        preguntar(f.dataset.confirmar, boton || f).then(ok => {
            if (!ok) return;
            f.dataset.confirmado = '1';
            boton ? f.requestSubmit(boton) : f.requestSubmit();
        });
    }, true);
})();
