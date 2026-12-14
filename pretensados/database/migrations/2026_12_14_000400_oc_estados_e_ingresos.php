<?php

use Illuminate\Database\Migrations\Migration;
use Illuminate\Database\Schema\Blueprint;
use Illuminate\Support\Facades\Schema;

/**
 * Órdenes de compra a proveedores con materia prima del maestro, estado y recepción por Ingreso de materia prima:
 *   oc_items.IdMaterial                 material de cada renglón (las OC anteriores quedan en NULL, con su descripción libre)
 *   remitos prv.IdOC                    OC desde la que se generó el ingreso
 *   remitos prv items.Nro_Renglon_OC    renglón de la OC que recibe
 *   remitos prv items.Cant_Recibida     cantidad exacta recibida (CANTIDAD se graba redondeada, como en el VB)
 * Las tablas son del sistema VB (en las pruebas automáticas no existen al migrar: se saltean).
 * oc.IdStatus ya existe (1 = emitida en el VB): 1 Pendiente, 6 Recibida Parcial, 2 Recibida Total, 0 Anulada (App\Support\EstadoOc).
 */
return new class extends Migration
{
    public function up(): void
    {
        if (Schema::hasTable('oc_items') && ! Schema::hasColumn('oc_items', 'IdMaterial')) {
            Schema::table('oc_items', function (Blueprint $t) {
                $t->integer('IdMaterial')->nullable();
            });
        }
        if (Schema::hasTable('remitos prv') && ! Schema::hasColumn('remitos prv', 'IdOC')) {
            Schema::table('remitos prv', function (Blueprint $t) {
                $t->integer('IdOC')->nullable();
                $t->index('IdOC', 'remitos_prv_idoc');
            });
        }
        if (Schema::hasTable('remitos prv items') && ! Schema::hasColumn('remitos prv items', 'Nro_Renglon_OC')) {
            Schema::table('remitos prv items', function (Blueprint $t) {
                $t->smallInteger('Nro_Renglon_OC')->nullable();
                $t->decimal('Cant_Recibida', 14, 4)->nullable();
            });
        }
    }

    public function down(): void
    {
        Schema::table('remitos prv items', fn (Blueprint $t) => $t->dropColumn(['Nro_Renglon_OC', 'Cant_Recibida']));
        Schema::table('remitos prv', function (Blueprint $t) {
            $t->dropIndex('remitos_prv_idoc');
            $t->dropColumn('IdOC');
        });
        Schema::table('oc_items', fn (Blueprint $t) => $t->dropColumn('IdMaterial'));
    }
};
