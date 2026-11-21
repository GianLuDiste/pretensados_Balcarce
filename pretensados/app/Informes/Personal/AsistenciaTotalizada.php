<?php

namespace App\Informes\Personal;

/** Asistencia por empleado totalizada, con los días hábiles del período (InfAsistT.frm). */
class AsistenciaTotalizada extends AsistenciaEmpleado
{
    public string $codigo = 'per-inf-asist-total';
    public string $titulo = 'Asistencia por empleado (totalizado)';
    public string $vb = 'InfAsistT.frm';
    protected bool $totalizado = true;
}
