<?php

namespace App\Http\Controllers;

use Illuminate\Http\Request;

abstract class Controller
{
    /**
     * Grillas grandes (cientos de artículos): el formulario con data-grilla="items" las envía como un único
     * campo items_json (ver layouts/app) para no chocar con max_input_vars de PHP. Acá se vuelven a armar
     * como items[...] para validar normalmente.
     */
    protected function grilla(Request $r, string $campo = 'items'): void
    {
        if ($r->filled("{$campo}_json")) {
            $datos = json_decode((string) $r->input("{$campo}_json"), true);
            $r->merge([$campo => is_array($datos) ? $datos : []]);
            $r->offsetUnset("{$campo}_json");
        }
    }
}
