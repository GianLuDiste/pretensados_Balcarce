<?php

namespace App\Informes\Tablas;

/** Sobres de proveedores (SobresP.frm: combinación con SobresP.doc). */
class SobresProveedores extends SobresClientes
{
    public string $codigo = 'tab-sobres-proveedores';
    public string $titulo = 'Sobres de proveedores';
    public string $vb = 'SobresP.frm';
    protected string $tabla = 'proveedores';
}
