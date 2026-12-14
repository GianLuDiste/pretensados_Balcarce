<?php

use Illuminate\Database\Migrations\Migration;
use Illuminate\Support\Facades\DB;

/**
 * Por ahora no se trabaja con remitos: se deshabilitan sus funciones (no aparecen en el menú, sus rutas dan 404
 * y no se asignan en perfiles). El código queda; para volver a usarlas:
 *   UPDATE accesos SET habilitado = 1 WHERE codigo IN ('ped-remitos', ...);
 * Mientras 'ped-remitos' esté deshabilitado, la OC tampoco muestra lo entregado ni los remitos.
 */
return new class extends Migration
{
    public const CODIGOS = [
        'ped-remitos', 'ped-remitos-estado', 'ped-devoluciones',
        'ped-con-remitos', 'ped-con-rem-no-fact', 'ped-inf-entregas',
    ];

    public function up(): void
    {
        DB::table('accesos')->whereIn('codigo', self::CODIGOS)->update(['habilitado' => false]);
    }

    public function down(): void
    {
        DB::table('accesos')->whereIn('codigo', self::CODIGOS)->update(['habilitado' => true]);
    }
};
