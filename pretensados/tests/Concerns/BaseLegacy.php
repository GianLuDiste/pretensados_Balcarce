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
        foreach (['facturas', 'cta cte', 'movimientos'] as $n) {
            $tabla($n, fn (Blueprint $t) => $t->integer('CLIENTE'));
        }

        // Artículos, formas de pago y cotizaciones.
        $tabla('articulos', function (Blueprint $t) {
            $t->integer('CODIGO')->primary();
            $t->string('IDENTIFICACION', 30)->nullable();
            $t->string('DESCRIPCION', 100)->nullable();
            $t->decimal('COSTO', 14, 4)->nullable();
        });
        $tabla('formas de pago', function (Blueprint $t) {
            $t->integer('CODIGO')->primary();
            $t->string('DESCRIPCION', 50);
        });
        $tabla('cotizaciones', function (Blueprint $t) {
            $t->integer('Nro_Cotizacion')->nullable();
            $t->integer('Version')->nullable();
            $t->dateTime('Fecha')->nullable();
            $t->integer('IdCliente');
            $t->integer('IdForma_Pago')->nullable();
            $t->string('IdStatus', 2)->nullable();
        });
        Schema::table('cotizaciones_items', function (Blueprint $t) {
            if (! Schema::hasColumn('cotizaciones_items', 'Articulo')) {
                $t->integer('Articulo')->nullable();
                $t->integer('Cantidad')->nullable();
                $t->decimal('Pcio_unit', 14, 4)->nullable();
            }
        });

        // Órdenes de compra de clientes (OrdenCompraController). Nro_Cotizacion/Version_Cotizacion los agrega una migración.
        $tabla('ordenes compra', function (Blueprint $t) {
            $t->integer('NRO-INT')->nullable();
            $t->string('NUMERO', 50)->nullable();
            $t->dateTime('FECHA')->nullable();
            $t->integer('CLIENTE');
            $t->integer('FORMA-PAGO')->nullable();
            $t->dateTime('FEC-ENT')->nullable();
            $t->string('ESTADO', 2)->nullable();
            $t->decimal('IMP-TOTAL', 14, 2)->nullable();
        });
        $tabla('contador oc', fn (Blueprint $t) => $t->integer('ULTIMO'));
        $tabla('oc vtos', function (Blueprint $t) {
            $t->increments('ID');
            $t->integer('NRO-OC');
            $t->integer('ARTICULO');
            $t->integer('DESTINO')->nullable();
            $t->dateTime('FEC-VTO')->nullable();
            $t->integer('CANTIDAD');
            $t->decimal('IMP-UNIT', 14, 4);
            $t->decimal('IMP-TOTAL', 14, 2);
            $t->integer('CANT-ENT')->default(0);
            $t->decimal('Cant_devuelta', 14, 2)->default(0);
            $t->decimal('Cant_original', 14, 2)->default(0);
        });
        $tabla('oc items', function (Blueprint $t) {
            $t->integer('NRO-OC');
            $t->integer('ARTICULO');
            $t->integer('DESTINO')->nullable();
            $t->integer('CANTIDAD');
            $t->decimal('IMP-UNIT', 14, 4);
            $t->decimal('IMP-TOTAL', 14, 2);
            $t->integer('CANT-ENT')->default(0);
            $t->decimal('Cant_devuelta', 14, 2)->default(0);
            $t->decimal('Cant_original', 14, 2)->default(0);
        });

        // Remitos (solo lo que lee la consulta de OC).
        $tabla('remitos', function (Blueprint $t) {
            $t->integer('NRO-INT')->nullable();
            $t->integer('NUMERO')->nullable();
            $t->dateTime('FECHA')->nullable();
            $t->string('ESTADO', 2)->nullable();
            $t->integer('CLIENTE');
        });
        $tabla('remitos items', function (Blueprint $t) {
            $t->integer('NRO-REM');
            $t->integer('NRO-OC')->nullable();
            $t->integer('IdItem_OC')->nullable();
            $t->integer('ARTICULO')->nullable();
            $t->decimal('CANTIDAD', 14, 2)->nullable();
            $t->decimal('Cant_devuelta', 14, 2)->nullable();
        });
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
