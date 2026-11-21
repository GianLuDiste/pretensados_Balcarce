<?php

use App\Support\Catalogo;
use Illuminate\Database\Migrations\Migration;
use Illuminate\Database\Schema\Blueprint;
use Illuminate\Support\Facades\DB;
use Illuminate\Support\Facades\Schema;

/**
 * accesos.habilitado: si la funcionalidad está habilitada en el programa.
 * Una función no habilitada no la puede usar nadie (ni el Administrador) y no aparece en el menú ni en los perfiles.
 * Solo se cambia desde la base de datos (lo deciden los desarrolladores):
 *   UPDATE accesos SET habilitado = 1 WHERE codigo = 'fac-facturas';
 * Al crear la columna quedan deshabilitadas las funciones del catálogo que todavía no tienen pantalla.
 */
return new class extends Migration
{
    public function up(): void
    {
        Schema::table('accesos', function (Blueprint $t) {
            $t->boolean('habilitado')->default(true)->after('solo_consulta');
        });

        $sinPantalla = array_values(array_filter(Catalogo::codigos(), fn ($c) => ! Catalogo::disponible($c)));
        if ($sinPantalla) {
            DB::table('accesos')->whereIn('codigo', $sinPantalla)->update(['habilitado' => false]);
        }
    }

    public function down(): void
    {
        Schema::table('accesos', function (Blueprint $t) {
            $t->dropColumn('habilitado');
        });
    }
};
