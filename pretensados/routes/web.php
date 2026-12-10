<?php

use App\Http\Controllers\AccesoController;
use App\Http\Controllers\Auth\LoginController;
use App\Http\Controllers\Auth\PasswordResetController;
use App\Http\Controllers\ClienteController;
use App\Http\Controllers\CotizacionController;
use App\Http\Controllers\InformeController;
use App\Http\Controllers\ObraController;
use App\Http\Controllers\Compras\OrdenCompraProveedorController;
use App\Http\Controllers\Costos\ComputoController;
use App\Http\Controllers\Costos\CostosController;
use App\Http\Controllers\Materiales\IngresoMateriaPrimaController;
use App\Http\Controllers\Materiales\StockMateriaPrimaController;
use App\Http\Controllers\Pedidos\OrdenCompraController;
use App\Http\Controllers\Pedidos\RemitoController;
use App\Http\Controllers\PerfilController;
use App\Http\Controllers\Personal\AsistenciaController;
use App\Http\Controllers\Produccion\ArticuloController;
use App\Http\Controllers\Produccion\CostoListaController;
use App\Http\Controllers\Produccion\ProduccionDiariaController;
use App\Http\Controllers\Produccion\StockArticuloController;
use App\Informes\Registro;
use App\Http\Controllers\SeguimientoCotizacionController;
use App\Http\Controllers\TablaController;
use App\Http\Controllers\UserController;
use App\Support\TablasSimples;
use Illuminate\Support\Facades\Route;

// ---------- Acceso (solo para quien NO inició sesión) ----------
Route::middleware('guest')->group(function () {
    Route::get('/login',  [LoginController::class, 'show'])->name('login');
    Route::post('/login', [LoginController::class, 'login'])->name('login.attempt');

    Route::get('/olvide-mi-clave',          [PasswordResetController::class, 'formOlvide'])->name('password.request');
    Route::post('/olvide-mi-clave',         [PasswordResetController::class, 'enviarEnlace'])->name('password.email');
    Route::get('/restablecer-clave/{token}', [PasswordResetController::class, 'formRestablecer'])->name('password.reset');
    Route::post('/restablecer-clave',       [PasswordResetController::class, 'restablecer'])->name('password.update');
});

// ---------- Todo lo demás exige sesión iniciada ----------
Route::middleware('auth')->group(function () {
    Route::post('/logout', [LoginController::class, 'logout'])->name('logout');
    Route::view('/', 'home')->name('home');   // pantalla principal tras el login

    // Seguridad: cada opción del menú es un acceso (tabla accesos).
    //   acceso:codigo     → consulta: ver, buscar e imprimir
    //   acceso:codigo,M   → modificación: alta, cambios y baja
    Route::prefix('cotizaciones')->name('cotizaciones.')
        ->where(['nro' => '[0-9]+', 'ver' => '[0-9]+'])
        ->middleware('acceso:cotizaciones')
        ->group(function () {
            Route::get('/',                          [CotizacionController::class, 'index'])->name('index');
            Route::get('/nueva',                     [CotizacionController::class, 'create'])->name('create')->middleware('acceso:cotizaciones,M');
            Route::post('/',                         [CotizacionController::class, 'store'])->name('store')->middleware('acceso:cotizaciones,M');
            Route::get('/{nro}/{ver}',               [CotizacionController::class, 'edit'])->name('edit');
            Route::put('/{nro}/{ver}',               [CotizacionController::class, 'update'])->name('update')->middleware('acceso:cotizaciones,M');
            Route::delete('/{nro}/{ver}',            [CotizacionController::class, 'destroy'])->name('destroy')->middleware('acceso:cotizaciones,M');
            Route::get('/{nro}/{ver}/nueva-version', [CotizacionController::class, 'newVersion'])->name('newVersion')->middleware('acceso:cotizaciones,M');
            Route::get('/{nro}/{ver}/imprimir',      [CotizacionController::class, 'imprimir'])->name('print');
        });

    Route::prefix('cotizaciones/seguimiento')->name('cot-seguimiento.')->whereNumber(['nro', 'ver'])->middleware('acceso:cot-seguimiento')->group(function () {
        Route::get('/',            [SeguimientoCotizacionController::class, 'index'])->name('index');
        Route::put('/{nro}/{ver}', [SeguimientoCotizacionController::class, 'update'])->name('update')->middleware('acceso:cot-seguimiento,M');
    });

    Route::get('/articulos/{articulo}/precio', [CotizacionController::class, 'precioArticulo'])
        ->whereNumber('articulo')->name('articulos.precio')->middleware('acceso:cotizaciones');

    // ---------- Clientes (Clientes.frm) ----------
    Route::prefix('clientes')->name('clientes.')
        ->whereNumber('cliente')
        ->middleware('acceso:clientes')
        ->group(function () {
            Route::get('/',             [ClienteController::class, 'index'])->name('index');
            Route::get('/nuevo',        [ClienteController::class, 'create'])->name('create')->middleware('acceso:clientes,M');
            Route::post('/',            [ClienteController::class, 'store'])->name('store')->middleware('acceso:clientes,M');
            Route::get('/imprimir',     [ClienteController::class, 'imprimir'])->name('print');
            Route::get('/csv',          [ClienteController::class, 'csv'])->name('csv');
            Route::get('/{cliente}',    [ClienteController::class, 'edit'])->name('edit');
            Route::put('/{cliente}',    [ClienteController::class, 'update'])->name('update')->middleware('acceso:clientes,M');
            Route::delete('/{cliente}', [ClienteController::class, 'destroy'])->name('destroy')->middleware('acceso:clientes,M');
        });

    // ---------- ABM simples (App\Support\TablasSimples): Tablas, tipos de artículo/material, proveedores ----------
    foreach (TablasSimples::todas() as $codigo => $def) {
        Route::prefix($def['url'] ?? TablasSimples::url($codigo))->name("{$codigo}.")
            ->where(['id' => '[^/]+'])
            ->middleware("acceso:{$codigo}")
            ->group(function () use ($codigo, $def) {
                Route::get('/',          [TablaController::class, 'index'])->name('index')->defaults('tabla', $codigo);
                if ($def['alta'] ?? true) {
                    Route::get('/nuevo', [TablaController::class, 'create'])->name('create')->defaults('tabla', $codigo)->middleware("acceso:{$codigo},M");
                    Route::post('/',     [TablaController::class, 'store'])->name('store')->defaults('tabla', $codigo)->middleware("acceso:{$codigo},M");
                }
                Route::get('/imprimir',  [TablaController::class, 'imprimir'])->name('print')->defaults('tabla', $codigo);
                Route::get('/{id}',      [TablaController::class, 'edit'])->name('edit')->defaults('tabla', $codigo);
                Route::put('/{id}',      [TablaController::class, 'update'])->name('update')->defaults('tabla', $codigo)->middleware("acceso:{$codigo},M");
                if ($def['baja'] ?? true) {
                    Route::delete('/{id}', [TablaController::class, 'destroy'])->name('destroy')->defaults('tabla', $codigo)->middleware("acceso:{$codigo},M");
                }
            });
    }

    // ---------- Pedidos ----------
    Route::prefix('pedidos/ordenes-compra')->name('ped-oc.')->whereNumber(['nro', 'ver'])->middleware('acceso:ped-oc')->group(function () {
        Route::get('/',                                [OrdenCompraController::class, 'index'])->name('index');
        Route::get('/nueva',                           [OrdenCompraController::class, 'create'])->name('create')->middleware('acceso:ped-oc,M');
        Route::get('/desde-cotizacion/{nro}/{ver}',    [OrdenCompraController::class, 'desdeCotizacion'])->name('desdeCotizacion')->middleware('acceso:ped-oc,M');
        Route::post('/',                               [OrdenCompraController::class, 'store'])->name('store')->middleware('acceso:ped-oc,M');
        Route::get('/{nro}',                           [OrdenCompraController::class, 'edit'])->name('edit');
        Route::put('/{nro}',                           [OrdenCompraController::class, 'update'])->name('update')->middleware('acceso:ped-oc,M');
        Route::delete('/{nro}',                        [OrdenCompraController::class, 'destroy'])->name('destroy')->middleware('acceso:ped-oc,M');
    });
    Route::prefix('pedidos/remitos')->name('ped-remitos.')->whereNumber('nro')->middleware('acceso:ped-remitos')->group(function () {
        Route::get('/',               [RemitoController::class, 'index'])->name('index');
        Route::get('/nuevo',          [RemitoController::class, 'create'])->name('create')->middleware('acceso:ped-remitos,M');
        Route::post('/',              [RemitoController::class, 'store'])->name('store')->middleware('acceso:ped-remitos,M');
        Route::get('/{nro}',          [RemitoController::class, 'edit'])->name('edit');
        Route::put('/{nro}',          [RemitoController::class, 'update'])->name('update')->middleware('acceso:ped-remitos,M');
        Route::delete('/{nro}',       [RemitoController::class, 'destroy'])->name('destroy')->middleware('acceso:ped-remitos,M');
        Route::get('/{nro}/imprimir', [RemitoController::class, 'imprimir'])->name('print');
    });
    Route::prefix('pedidos/consultas/remitos')->name('ped-con-remitos.')->whereNumber('nro')->middleware('acceso:ped-con-remitos')->group(function () {
        Route::get('/',      [RemitoController::class, 'consulta'])->name('index');
        Route::get('/{nro}', [RemitoController::class, 'show'])->name('show');
    });
    Route::prefix('pedidos/remitos-estado')->name('ped-remitos-estado.')->whereNumber('nro')->middleware('acceso:ped-remitos-estado')->group(function () {
        Route::get('/',      [RemitoController::class, 'estados'])->name('index');
        Route::put('/{nro}', [RemitoController::class, 'cambiarEstado'])->name('update')->middleware('acceso:ped-remitos-estado,M');
    });
    Route::prefix('pedidos/devoluciones')->name('ped-devoluciones.')->middleware('acceso:ped-devoluciones')->group(function () {
        Route::get('/',  [RemitoController::class, 'devolucion'])->name('index');
        Route::post('/', [RemitoController::class, 'grabarDevolucion'])->name('store')->middleware('acceso:ped-devoluciones,M');
    });
    Route::prefix('pedidos/consultas/ordenes-compra')->name('ped-con-oc.')->whereNumber('nro')->middleware('acceso:ped-con-oc')->group(function () {
        Route::get('/',      [OrdenCompraController::class, 'consulta'])->name('index');
        Route::get('/{nro}', [OrdenCompraController::class, 'show'])->name('show');
    });

    // ---------- Compras (OC a proveedores) ----------
    Route::prefix('compras/ordenes')->name('cmp-oc.')->whereNumber('id')->middleware('acceso:cmp-oc')->group(function () {
        Route::get('/',              [OrdenCompraProveedorController::class, 'index'])->name('index');
        Route::get('/nueva',         [OrdenCompraProveedorController::class, 'create'])->name('create')->middleware('acceso:cmp-oc,M');
        Route::post('/',             [OrdenCompraProveedorController::class, 'store'])->name('store')->middleware('acceso:cmp-oc,M');
        Route::get('/{id}',          [OrdenCompraProveedorController::class, 'edit'])->name('edit');
        Route::put('/{id}',          [OrdenCompraProveedorController::class, 'update'])->name('update')->middleware('acceso:cmp-oc,M');
        Route::delete('/{id}',       [OrdenCompraProveedorController::class, 'destroy'])->name('destroy')->middleware('acceso:cmp-oc,M');
        Route::get('/{id}/imprimir', [OrdenCompraProveedorController::class, 'imprimir'])->name('print');
    });
    Route::prefix('compras/consulta')->name('cmp-con-oc.')->whereNumber('id')->middleware('acceso:cmp-con-oc')->group(function () {
        Route::get('/',              [OrdenCompraProveedorController::class, 'consulta'])->name('index');
        Route::get('/{id}/imprimir', [OrdenCompraProveedorController::class, 'imprimir'])->name('print');
    });

    // ---------- Sistema Costos ----------
    Route::prefix('costos/clasificar')->name('cos-clasificar.')->middleware('acceso:cos-clasificar')->group(function () {
        Route::get('/',  [CostosController::class, 'clasificar'])->name('index');
        Route::post('/', [CostosController::class, 'grabarClasificacion'])->name('store')->middleware('acceso:cos-clasificar,M');
    });
    Route::prefix('costos/mano-obra')->name('cos-mano-obra.')->middleware('acceso:cos-mano-obra')->group(function () {
        Route::get('/',  [CostosController::class, 'manoObra'])->name('index');
        Route::post('/', [CostosController::class, 'grabarManoObra'])->name('store')->middleware('acceso:cos-mano-obra,M');
    });
    Route::prefix('costos/mano-obra-global')->name('cos-mano-obra-global.')->middleware('acceso:cos-mano-obra-global')->group(function () {
        Route::get('/',  [CostosController::class, 'global'])->name('index');
        Route::post('/', [CostosController::class, 'grabarGlobal'])->name('store')->middleware('acceso:cos-mano-obra-global,M');
    });
    Route::prefix('costos/materiales')->name('cos-materiales.')->whereNumber('id')->middleware('acceso:cos-materiales')->group(function () {
        Route::get('/',        [CostosController::class, 'materiales'])->name('index');
        Route::get('/nuevo',   [CostosController::class, 'material'])->name('create')->middleware('acceso:cos-materiales,M');
        Route::post('/',       [CostosController::class, 'grabarMaterial'])->name('store')->middleware('acceso:cos-materiales,M');
        Route::get('/{id}',    [CostosController::class, 'material'])->name('edit');
        Route::put('/{id}',    [CostosController::class, 'grabarMaterial'])->name('update')->middleware('acceso:cos-materiales,M');
        Route::delete('/{id}', [CostosController::class, 'borrarMaterial'])->name('destroy')->middleware('acceso:cos-materiales,M');
    });
    // Cómputo: una entrada de menú por grupo (accesos del relevamiento); el permiso de cada familia se valida en el controlador
    foreach (['cos-computo' => 'postes', 'cos-computo-columnas' => 'columnas', 'cos-computo-vinculos' => 'vinculos', 'cos-computo-hormigon' => 'hormigon'] as $cod => $fam) {
        if ($cod !== 'cos-computo') {
            Route::get("costos/computo-grupo/{$fam}", fn () => redirect()->route('cos-computo.index', $fam))->name("{$cod}.index")->middleware("acceso:{$cod}");
        }
    }
    Route::prefix('costos/computo')->name('cos-computo.')
        ->where(['art' => '[0-9]+', 'familia' => implode('|', array_keys(\App\Services\ComputoCostos::FAMILIAS))])->group(function () {
            Route::get('/{familia?}',              fn (?string $familia = null) => $familia
                ? app(ComputoController::class)->index($familia) : redirect()->route('cos-computo.index', 'postes'))->name('index');
            Route::get('/{familia}/{art}',          [ComputoController::class, 'edit'])->name('edit');
            Route::put('/{familia}/{art}',          [ComputoController::class, 'update'])->name('update');
            Route::get('/{familia}/{art}/imprimir', [ComputoController::class, 'imprimir'])->name('print');
        });

    // ---------- Producción ----------
    // Artículos + costos (Articulos.frm y LCostos.frm): el costo vigente y "Actualizar costos" viven en la misma pantalla
    Route::prefix('produccion/articulos')->name('pro-articulos.')->whereNumber(['id', 'lista'])->middleware('acceso:pro-articulos')->group(function () {
        Route::get('/',                        [ArticuloController::class, 'index'])->name('index');
        Route::get('/nuevo',                   [ArticuloController::class, 'create'])->name('create')->middleware('acceso:pro-articulos,M');
        Route::post('/',                       [ArticuloController::class, 'store'])->name('store')->middleware('acceso:pro-articulos,M');
        Route::get('/imprimir',                [ArticuloController::class, 'imprimir'])->name('print');
        Route::get('/costos/nueva',            [CostoListaController::class, 'create'])->name('costos.create')->middleware('acceso:pro-articulos,M');
        Route::post('/costos',                 [CostoListaController::class, 'store'])->name('costos.store')->middleware('acceso:pro-articulos,M');
        Route::get('/costos/{lista}',          [CostoListaController::class, 'show'])->name('costos.show');
        Route::put('/costos/{lista}',          [CostoListaController::class, 'update'])->name('costos.update')->middleware('acceso:pro-articulos,M');
        Route::post('/costos/{lista}/recalcular', [CostoListaController::class, 'recalcular'])->name('costos.recalcular')->middleware('acceso:pro-articulos,M');
        Route::delete('/costos/{lista}',       [CostoListaController::class, 'destroy'])->name('costos.destroy')->middleware('acceso:pro-articulos,M');
        Route::get('/costos/{lista}/imprimir', [CostoListaController::class, 'imprimir'])->name('costos.print');
        Route::get('/{id}',                    [ArticuloController::class, 'edit'])->name('edit');
        Route::put('/{id}',                    [ArticuloController::class, 'update'])->name('update')->middleware('acceso:pro-articulos,M');
        Route::delete('/{id}',                 [ArticuloController::class, 'destroy'])->name('destroy')->middleware('acceso:pro-articulos,M');
    });
    Route::prefix('produccion/ajustes-stock')->name('pro-ajustes-stock.')->middleware('acceso:pro-ajustes-stock')->group(function () {
        Route::get('/',         [StockArticuloController::class, 'ajustes'])->name('index');
        Route::post('/',        [StockArticuloController::class, 'grabarAjustes'])->name('store')->middleware('acceso:pro-ajustes-stock,M');
        Route::get('/imprimir', [StockArticuloController::class, 'imprimirAjustes'])->name('print');
    });
    Route::prefix('produccion/movimientos-stock')->name('pro-movimientos.')->middleware('acceso:pro-movimientos')->group(function () {
        Route::get('/',  [StockArticuloController::class, 'movimiento'])->name('index');
        Route::post('/', [StockArticuloController::class, 'grabarMovimiento'])->name('store')->middleware('acceso:pro-movimientos,M');
    });
    Route::prefix('produccion/entregas')->name('pro-entregas.')->middleware('acceso:pro-entregas')->group(function () {
        Route::get('/',  [StockArticuloController::class, 'entrega'])->name('index');
        Route::post('/', [StockArticuloController::class, 'grabarEntrega'])->name('store')->middleware('acceso:pro-entregas,M');
    });
    Route::prefix('produccion/diaria')->name('pro-produccion.')->middleware('acceso:pro-produccion')->group(function () {
        Route::get('/',  [ProduccionDiariaController::class, 'index'])->name('index');
        Route::post('/', [ProduccionDiariaController::class, 'store'])->name('store')->middleware('acceso:pro-produccion,M');
    });

    // ---------- Materiales ----------
    Route::prefix('materiales/ingresos')->name('mat-ingreso.')->whereNumber('nro')->middleware('acceso:mat-ingreso')->group(function () {
        Route::get('/',         [IngresoMateriaPrimaController::class, 'index'])->name('index');
        Route::get('/nuevo',    [IngresoMateriaPrimaController::class, 'create'])->name('create')->middleware('acceso:mat-ingreso,M');
        Route::post('/',        [IngresoMateriaPrimaController::class, 'store'])->name('store')->middleware('acceso:mat-ingreso,M');
        Route::get('/imprimir', [IngresoMateriaPrimaController::class, 'imprimir'])->name('print');
        Route::get('/{nro}',    [IngresoMateriaPrimaController::class, 'edit'])->name('edit');
        Route::put('/{nro}',    [IngresoMateriaPrimaController::class, 'update'])->name('update')->middleware('acceso:mat-ingreso,M');
        Route::delete('/{nro}', [IngresoMateriaPrimaController::class, 'destroy'])->name('destroy')->middleware('acceso:mat-ingreso,M');
    });
    Route::prefix('materiales/ajustes-stock')->name('mat-ajustes-stock.')->middleware('acceso:mat-ajustes-stock')->group(function () {
        Route::get('/',         [StockMateriaPrimaController::class, 'index'])->name('index');
        Route::post('/',        [StockMateriaPrimaController::class, 'store'])->name('store')->middleware('acceso:mat-ajustes-stock,M');
        Route::get('/imprimir', [StockMateriaPrimaController::class, 'imprimir'])->name('print');
    });

    // ---------- Personal ----------
    Route::prefix('personal/asistencia')->name('per-asistencia.')->middleware('acceso:per-asistencia')->group(function () {
        Route::get('/',  [AsistenciaController::class, 'index'])->name('index');
        Route::post('/', [AsistenciaController::class, 'store'])->name('store')->middleware('acceso:per-asistencia,M');
    });

    // ---------- Informes (App\Informes\*): pantalla, impresión y CSV ----------
    foreach (array_keys(Registro::todos()) as $codigo) {
        Route::prefix(Registro::url($codigo))->name("{$codigo}.")->middleware("acceso:{$codigo}")
            ->group(function () use ($codigo) {
                Route::get('/',         [InformeController::class, 'show'])->name('index')->defaults('informe', $codigo);
                Route::get('/imprimir', [InformeController::class, 'imprimir'])->name('print')->defaults('informe', $codigo);
                Route::get('/csv',      [InformeController::class, 'csv'])->name('csv')->defaults('informe', $codigo);
            });
    }

    // ---------- Obras ----------
    Route::prefix('obras/costo-mano-obra')->name('obr-costo-mo.')->middleware('acceso:obr-costo-mo')->group(function () {
        Route::get('/',  [ObraController::class, 'costoMo'])->name('index');
        Route::post('/', [ObraController::class, 'grabarCostoMo'])->name('store')->middleware('acceso:obr-costo-mo,M');
    });
    Route::prefix('obras/mano-obra')->name('obr-carga-mo.')->middleware('acceso:obr-carga-mo')->group(function () {
        Route::get('/',  [ObraController::class, 'cargaMo'])->name('index');
        Route::post('/', [ObraController::class, 'grabarCargaMo'])->name('store')->middleware('acceso:obr-carga-mo,M');
    });
    Route::prefix('obras/remitos')->name('obr-remitos.')->whereNumber('nro')->middleware('acceso:obr-remitos')->group(function () {
        Route::get('/',         [ObraController::class, 'remitos'])->name('index');
        Route::get('/nuevo',    [ObraController::class, 'remito'])->name('create')->middleware('acceso:obr-remitos,M');
        Route::post('/',        [ObraController::class, 'grabarRemito'])->name('store')->middleware('acceso:obr-remitos,M');
        Route::get('/{nro}',    [ObraController::class, 'remito'])->name('edit');
        Route::put('/{nro}',    [ObraController::class, 'grabarRemito'])->name('update')->middleware('acceso:obr-remitos,M');
        Route::delete('/{nro}', [ObraController::class, 'borrarRemito'])->name('destroy')->middleware('acceso:obr-remitos,M');
    });

    // ---------- Seguridad: usuarios, perfiles y accesos ----------
    $abm = function (string $prefijo, string $param, string $controller) {
        Route::prefix($prefijo)->name("{$prefijo}.")
            ->whereNumber($param)
            ->middleware("acceso:{$prefijo}")
            ->group(function () use ($prefijo, $param, $controller) {
                Route::get('/',              [$controller, 'index'])->name('index');
                Route::get('/nuevo',         [$controller, 'create'])->name('create')->middleware("acceso:{$prefijo},M");
                Route::post('/',             [$controller, 'store'])->name('store')->middleware("acceso:{$prefijo},M");
                Route::get("/{{$param}}",    [$controller, 'edit'])->name('edit');
                Route::put("/{{$param}}",    [$controller, 'update'])->name('update')->middleware("acceso:{$prefijo},M");
                Route::delete("/{{$param}}", [$controller, 'destroy'])->name('destroy')->middleware("acceso:{$prefijo},M");
            });
    };
    $abm('usuarios', 'usuario', UserController::class);
    $abm('perfiles', 'perfil',  PerfilController::class);
    $abm('accesos',  'acceso',  AccesoController::class);
});
