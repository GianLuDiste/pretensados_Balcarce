<?php

namespace App\Informes\Personal;

/** Talles de ropa del personal (Princ.tal_Click → reporte emptalle.rpt). */
class Talles extends ListadoPersonal
{
    public string $codigo = 'per-inf-talles';
    public string $titulo = 'Talles del personal';
    public string $vb = 'emptalle.rpt';
    public bool $vertical = true;
    protected bool $talles = true;
}
