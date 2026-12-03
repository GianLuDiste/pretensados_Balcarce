<?php

namespace Tests\Concerns;

use App\Models\Acceso;
use App\Models\Perfil;
use App\Models\User;
use Illuminate\Database\Schema\Blueprint;
use Illuminate\Foundation\Testing\RefreshDatabase;
use Illuminate\Support\Facades\Schema;

/**
 * Base de pruebas en SQLite en memoria.
 * Las tablas del sistema VB no tienen migraciones (ya existen en MySQL): acá se crea un esquema mínimo
 * con las columnas que usa la app, antes de correr las migraciones (algunas alteran tablas legacy).
 */
trait BaseLegacy
{
    use RefreshDatabase;

    protected function beforeRefreshingDatabase(): void
    {
        // Acceso cachea los habilitados en una propiedad estática: se limpia entre tests.
        (fn () => self::$habilitadosCache = null)->call(new Acceso());

        $this->crearTablasLegacy();
    }

    private function crearTablasLegacy(): void
    {
        $tabla = function (string $nombre, callable $columnas) {
            if (! Schema::hasTable($nombre)) {
                Schema::create($nombre, $columnas);
            }
        };

        // Tablas que alteran las migraciones de la app.
        $tabla('cotizaciones_items', function (Blueprint $t) {
            $t->integer('Nro_Cotizacion');
            $t->integer('Version');
        });
        foreach (['stock ajustes', 'stock_art_mov', 'stock_mp_mov'] as $n) {
            $tabla($n, fn (Blueprint $t) => $t->integer('Id')->nullable());
        }
        $tabla('motivos_stock', function (Blueprint $t) {
            $t->string('IdMotivo', 1)->primary();
            $t->string('Descripcion', 50);
            $t->string('Sentido', 1);
            $t->string('Visible', 1);
        });

        // Clientes y sus tablas de referencia.
        foreach (['ciudades', 'provincias', 'iva'] as $n) {
            $tabla($n, function (Blueprint $t) {
                $t->integer('CODIGO')->primary();
                $t->string('DESCRIPCION', 50);
            });
        }
        $tabla('clientes', function (Blueprint $t) {
            $t->increments('CODIGO');
            $t->string('RAZON-SOCIAL', 100);
            $t->string('DIRECCION', 50)->nullable();
            $t->string('TELEFONO', 20)->nullable();
            $t->string('FAX', 20)->nullable();
            $t->integer('LOCALIDAD')->nullable();
            $t->integer('COD-POSTAL')->nullable();
            $t->integer('PROVINCIA')->nullable();
            $t->integer('IVA')->nullable();
            $t->string('CUIT', 20)->nullable();
            $t->string('CONTACTO', 50)->nullable();
            $t->string('E-MAIL', 50)->nullable();
            $t->string('IdStatus', 1)->nullable();
        });

        // Tablas con movimientos de clientes (Cliente::REFERENCIAS).
        $tabla('cotizaciones', fn (Blueprint $t) => $t->integer('IdCliente'));
        foreach (['facturas', 'remitos', 'ordenes compra', 'cta cte', 'movimientos'] as $n) {
            $tabla($n, fn (Blueprint $t) => $t->integer('CLIENTE'));
        }
    }

    /** Usuario activo con los perfiles indicados (por nombre). Sin perfiles = sin accesos. */
    protected function usuario(string ...$perfiles): User
    {
        static $n = 0;
        $n++;

        $u = User::create([
            'name' => "Usuario {$n}", 'username' => "usuario{$n}", 'email' => "usuario{$n}@example.test",
            'password' => 'secreto123', 'activo' => true,
        ]);
        $u->perfiles()->attach(Perfil::whereIn('nombre', $perfiles)->pluck('id'));

        return $u;
    }

    /** Perfil nuevo con un único acceso en el nivel indicado. */
    protected function perfilCon(string $codigo, string $nivel): string
    {
        $p = Perfil::create(['nombre' => "Perfil {$codigo} {$nivel}"]);
        $p->accesos()->attach(Acceso::where('codigo', $codigo)->value('id'), ['nivel' => $nivel]);

        return $p->nombre;
    }
}
