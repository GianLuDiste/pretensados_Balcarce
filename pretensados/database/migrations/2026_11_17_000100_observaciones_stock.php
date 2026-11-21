<?php

use Illuminate\Database\Migrations\Migration;
use Illuminate\Database\Schema\Blueprint;
use Illuminate\Support\Facades\DB;
use Illuminate\Support\Facades\Schema;

/**
 * Pedido del cliente (relevamiento): "Ajustes de stock: que se puedan hacer observaciones"
 * y "ver de hacer una pantalla de entrega de mercadería".
 *   - Observaciones en stock ajustes, stock_art_mov y stock_mp_mov
 *   - Motivo de stock M = Entrega de mercadería (egreso)
 * Las tablas son MyISAM: agregar columnas nullable no altera los datos existentes.
 */
return new class extends Migration
{
    public function up(): void
    {
        foreach (['stock ajustes', 'stock_art_mov', 'stock_mp_mov'] as $t) {
            if (! Schema::hasColumn($t, 'Observaciones')) {
                Schema::table($t, fn (Blueprint $b) => $b->string('Observaciones', 255)->nullable());
            }
        }
        if (! DB::table('motivos_stock')->where('IdMotivo', 'M')->exists()) {
            DB::table('motivos_stock')->insert(['IdMotivo' => 'M', 'Descripcion' => 'Entrega de mercadería', 'Sentido' => 'S', 'Visible' => 'N']);
        }
    }

    public function down(): void
    {
        DB::table('motivos_stock')->where('IdMotivo', 'M')->delete();
        foreach (['stock ajustes', 'stock_art_mov', 'stock_mp_mov'] as $t) {
            if (Schema::hasColumn($t, 'Observaciones')) {
                Schema::table($t, fn (Blueprint $b) => $b->dropColumn('Observaciones'));
            }
        }
    }
};
