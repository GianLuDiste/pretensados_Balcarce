<?php

namespace App\Informes\Pedidos;

/** Informes › Entregas pendientes por fecha de entrega (InfEntM.frm). */
class EntregasPendientesFecha extends ArticulosPendientes
{
    public string $codigo = 'ped-inf-entregas-pdtes-fecha';
    public string $titulo = 'Entregas pendientes por fecha';
    public string $vb = 'InfEntM.frm';
    public bool $automatico = false;
    protected string $agruparPor = 'entrega';

    public function filtros(): array
    {
        return [
            'desde' => ['tipo' => 'fecha', 'label' => 'Entrega desde'],
            'hasta' => ['tipo' => 'fecha', 'label' => 'Entrega hasta'],
        ] + parent::filtros();
    }
}
