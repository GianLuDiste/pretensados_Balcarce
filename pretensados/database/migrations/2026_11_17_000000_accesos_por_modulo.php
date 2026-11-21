<?php

use App\Models\Acceso;
use Illuminate\Database\Migrations\Migration;
use Illuminate\Database\Schema\Blueprint;
use Illuminate\Support\Facades\Schema;

/**
 * Un acceso por cada funcionalidad del sistema VB (App\Support\Catalogo), agrupados por módulo.
 *   modulo         módulo del menú (pedidos, facturacion, ...)
 *   grupo          subtítulo dentro del módulo (Consultas, Informes, ...)
 *   solo_consulta  consultas e informes: no tienen nivel M
 */
return new class extends Migration
{
    public function up(): void
    {
        Schema::table('accesos', function (Blueprint $t) {
            $t->string('modulo', 50)->nullable()->after('codigo');
            $t->string('grupo', 50)->nullable()->after('modulo');
            $t->boolean('solo_consulta')->default(false)->after('descripcion');
        });

        Acceso::sincronizarCatalogo();
    }

    public function down(): void
    {
        Schema::table('accesos', function (Blueprint $t) {
            $t->dropColumn(['modulo', 'grupo', 'solo_consulta']);
        });
    }
};
