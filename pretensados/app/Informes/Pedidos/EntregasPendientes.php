<?php

namespace App\Informes\Pedidos;

/** Informes › Entregas pendientes, por cliente (infartp.frm, "Entregas Pdtes"). */
class EntregasPendientes extends ArticulosPendientes
{
    public string $codigo = 'ped-inf-entregas-pdtes';
    public string $titulo = 'Entregas pendientes';
    public string $vb = 'infartp.frm';
    public bool $automatico = false;
}
