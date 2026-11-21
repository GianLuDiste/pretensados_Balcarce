<?php

use Illuminate\Database\Migrations\Migration;
use Illuminate\Database\Schema\Blueprint;
use Illuminate\Support\Facades\Schema;

/**
 * Pedido del cliente (relevamiento): "Hacer que las cotizaciones se conviertan en OC, tomando el número de OC del cliente.
 * Incluir fecha" y "Consultas › Órdenes de compra: quedan marcadas en las cotizaciones".
 * La orden de compra guarda de qué cotización (número y versión) salió.
 */
return new class extends Migration
{
    public function up(): void
    {
        Schema::table('ordenes compra', function (Blueprint $t) {
            if (! Schema::hasColumn('ordenes compra', 'Nro_Cotizacion')) {
                $t->integer('Nro_Cotizacion')->nullable();
                $t->integer('Version_Cotizacion')->nullable();
                $t->index(['Nro_Cotizacion', 'Version_Cotizacion'], 'oc_cotizacion');
            }
        });
    }

    public function down(): void
    {
        Schema::table('ordenes compra', function (Blueprint $t) {
            $t->dropIndex('oc_cotizacion');
            $t->dropColumn(['Nro_Cotizacion', 'Version_Cotizacion']);
        });
    }
};
