<?php

namespace Tests\Feature;

use App\Http\Controllers\Pedidos\OrdenCompraController;
use App\Models\User;
use Illuminate\Support\Facades\DB;
use Tests\Concerns\BaseLegacy;
use Tests\TestCase;

/**
 * Pedidos › Órdenes de compra (OrdenC.frm) y Consultas › Órdenes de compra (BusqOC.frm).
 * La numeración de los comentarios sigue la pestaña "Checklist Pedidos" del doc "Checklist de Testing".
 */
class OrdenCompraTest extends TestCase
{
    use BaseLegacy;

    private User $operador;   // ped-oc en M + ped-con-oc
    private User $consulta;   // ped-oc en C + ped-con-oc

    protected function setUp(): void
    {
        parent::setUp();

        DB::table('ciudades')->insert([['CODIGO' => 1, 'DESCRIPCION' => 'BALCARCE'], ['CODIGO' => 2, 'DESCRIPCION' => 'MAR DEL PLATA']]);
        DB::table('provincias')->insert(['CODIGO' => 1, 'DESCRIPCION' => 'BUENOS AIRES']);
        DB::table('iva')->insert(['CODIGO' => 1, 'DESCRIPCION' => 'RESP. INSCRIPTO']);
        DB::table('clientes')->insert([
            ['CODIGO' => 1, 'RAZON-SOCIAL' => 'HORMIGONES DEL SUR SA', 'LOCALIDAD' => 2, 'PROVINCIA' => 1, 'IVA' => 1, 'CUIT' => '30-1', 'DIRECCION' => 'RUTA 226', 'TELEFONO' => '123'],
            ['CODIGO' => 2, 'RAZON-SOCIAL' => 'CONSTRUCTORA NORTE SRL', 'LOCALIDAD' => 1, 'PROVINCIA' => 1, 'IVA' => 1, 'CUIT' => null, 'DIRECCION' => null, 'TELEFONO' => null],
        ]);
        DB::table('formas de pago')->insert([['CODIGO' => 1, 'DESCRIPCION' => 'CONTADO'], ['CODIGO' => 2, 'DESCRIPCION' => '30 DÍAS']]);
        DB::table('articulos')->insert([
            ['CODIGO' => 10, 'IDENTIFICACION' => 'VIG-6', 'DESCRIPCION' => 'VIGUETA 6 M', 'COSTO' => 100],
            ['CODIGO' => 20, 'IDENTIFICACION' => 'COL-9', 'DESCRIPCION' => 'COLUMNA 9 M', 'COSTO' => 200],
        ]);
        DB::table('contador oc')->insert(['ULTIMO' => 100]);

        $this->operador = $this->usuario($this->perfilCon('ped-oc', 'M'), $this->perfilCon('ped-con-oc', 'C'));
        $this->consulta = $this->usuario($this->perfilCon('ped-oc', 'C'), 'Perfil ped-con-oc C');
    }

    // ---------------- Ayudas ----------------

    private function datos(array $cambios = [], ?array $items = null): array
    {
        return $cambios + [
            'cliente' => 1, 'numero' => 'OC-4512', 'fecha' => '2026-12-01', 'fecha_entrega' => '2026-12-20', 'forma_pago' => 1,
            'items' => $items ?? [
                ['articulo' => 10, 'destino' => 2, 'fecha' => '2026-12-20', 'cantidad' => 10, 'precio' => '1500.50'],
                ['articulo' => 20, 'destino' => 2, 'fecha' => '2026-12-22', 'cantidad' => 3, 'precio' => '8000'],
            ],
        ];
    }

    /** Crea una OC por la pantalla y devuelve su Nº interno. */
    private function crearOc(array $cambios = [], ?array $items = null): int
    {
        $this->actingAs($this->operador)->post(route('ped-oc.store'), $this->datos($cambios, $items))->assertSessionHasNoErrors();
        session()->forget('ok');   // que el mensaje "grabada" no aparezca en la próxima página que mira el test

        return (int) DB::table('ordenes compra')->max('NRO-INT');
    }

    private function oc(int $nro): ?object
    {
        return DB::table('ordenes compra')->where('NRO-INT', $nro)->first();
    }

    private function renglones(int $nro)
    {
        return DB::table('oc vtos')->where('NRO-OC', $nro)->orderBy('ID')->get();
    }

    /** Simula un remito: marca unidades entregadas en un renglón y recalcula como lo hace RemitoController. */
    private function entregar(int $idRenglon, int $cantidad): void
    {
        $v = DB::table('oc vtos')->where('ID', $idRenglon)->first();
        DB::table('oc vtos')->where('ID', $idRenglon)->update(['CANT-ENT' => $cantidad]);
        DB::table('remitos')->insert(['NRO-INT' => 500 + $idRenglon, 'NUMERO' => 7000 + $idRenglon, 'FECHA' => '2026-12-05', 'ESTADO' => 'P', 'CLIENTE' => 1]);
        DB::table('remitos items')->insert(['NRO-REM' => 500 + $idRenglon, 'NRO-OC' => $v->{'NRO-OC'}, 'IdItem_OC' => $idRenglon,
            'ARTICULO' => $v->ARTICULO, 'CANTIDAD' => $cantidad, 'Cant_devuelta' => 0]);
        OrdenCompraController::totalizar($v->{'NRO-OC'});
    }

    /** Ítems de la OC tal como los manda el formulario al modificar (con su id). */
    private function itemsDelForm(int $nro, array $cambiosPorIndice = []): array
    {
        return $this->renglones($nro)->values()->map(fn ($r, $i) => ($cambiosPorIndice[$i] ?? []) + [
            'id' => $r->ID, 'articulo' => $r->ARTICULO, 'destino' => $r->DESTINO, 'fecha' => substr((string) $r->{'FEC-VTO'}, 0, 10),
            'cantidad' => $r->CANTIDAD, 'precio' => $r->{'IMP-UNIT'},
        ])->all();
    }

    private function cotizacion(int $nro = 55, int $ver = 2, string $estado = 'P'): void
    {
        DB::table('cotizaciones')->insert(['Nro_Cotizacion' => $nro, 'Version' => $ver, 'Fecha' => '2026-11-20', 'IdCliente' => 1, 'IdForma_Pago' => 2, 'IdStatus' => $estado]);
        DB::table('cotizaciones_items')->insert([
            ['Nro_Cotizacion' => $nro, 'Version' => $ver, 'Item' => 1, 'Articulo' => 10, 'Cantidad' => 40, 'Pcio_unit' => 1234.5],
            ['Nro_Cotizacion' => $nro, 'Version' => $ver, 'Item' => 2, 'Articulo' => 20, 'Cantidad' => 6, 'Pcio_unit' => 9000],
        ]);
    }

    // ---------------- 1. Alta manual ----------------

    /** 1.1 */
    public function test_la_pantalla_de_alta_propone_la_fecha_de_hoy(): void
    {
        $this->actingAs($this->operador)->get(route('ped-oc.create'))
            ->assertOk()->assertSee('name="fecha" value="' . now()->toDateString() . '"', false);
    }

    /** 1.2: los datos del cliente que muestra el JS vienen en la página. */
    public function test_el_alta_trae_los_datos_del_cliente_para_mostrarlos(): void
    {
        $this->actingAs($this->operador)->get(route('ped-oc.create'))
            ->assertSee('data-loc="2" data-info="RUTA 226 · Tel. 123 · RESP. INSCRIPTO · CUIT 30-1"', false);
    }

    /** 1.4, 1.6, 1.7 */
    public function test_alta_graba_pendiente_con_el_siguiente_numero_y_los_totales(): void
    {
        $r = $this->actingAs($this->operador)->post(route('ped-oc.store'), $this->datos(['numero' => '  OC-4512  ']));

        $r->assertRedirect(route('ped-oc.edit', 101))
            ->assertSessionHas('ok', 'Orden de compra Nº interno 101 (OC del cliente OC-4512) grabada.');
        $this->assertSame(101, (int) DB::table('contador oc')->value('ULTIMO'));

        $oc = $this->oc(101);
        $this->assertSame('P', $oc->ESTADO);
        $this->assertSame('OC-4512', $oc->NUMERO, 'El Nº de OC se guarda sin espacios.');
        $this->assertEquals(1, $oc->CLIENTE);
        $this->assertEquals(39005.00, (float) $oc->{'IMP-TOTAL'});   // 10 × 1500,50 + 3 × 8000

        $v = $this->renglones(101);
        $this->assertCount(2, $v);
        $this->assertEquals(15005.00, (float) $v[0]->{'IMP-TOTAL'});
        $this->assertEquals(24000.00, (float) $v[1]->{'IMP-TOTAL'});
        $this->assertEquals(0, $v[0]->{'CANT-ENT'});
    }

    /** 1.7 */
    public function test_numeros_internos_correlativos(): void
    {
        $this->crearOc();
        $this->crearOc(['numero' => 'OC-2']);

        $this->assertSame([101, 102], DB::table('ordenes compra')->orderBy('NRO-INT')->pluck('NRO-INT')->map(fn ($n) => (int) $n)->all());
    }

    public function test_alta_totaliza_por_articulo(): void
    {
        $nro = $this->crearOc([], [
            ['articulo' => 10, 'destino' => 2, 'fecha' => '2026-12-20', 'cantidad' => 10, 'precio' => 100],
            ['articulo' => 10, 'destino' => 2, 'fecha' => '2026-12-27', 'cantidad' => 5, 'precio' => 100],
            ['articulo' => 20, 'destino' => 1, 'fecha' => '2026-12-27', 'cantidad' => 2, 'precio' => 50],
        ]);

        $items = DB::table('oc items')->where('NRO-OC', $nro)->orderBy('ARTICULO')->get();
        $this->assertCount(2, $items);
        $this->assertEquals([10, 15, 1500.0], [$items[0]->ARTICULO, $items[0]->CANTIDAD, (float) $items[0]->{'IMP-TOTAL'}]);
        $this->assertEquals([20, 2, 100.0], [$items[1]->ARTICULO, $items[1]->CANTIDAD, (float) $items[1]->{'IMP-TOTAL'}]);
    }

    public function test_destino_cero_se_graba_como_sin_destino(): void
    {
        $nro = $this->crearOc([], [['articulo' => 10, 'destino' => '0', 'fecha' => '2026-12-20', 'cantidad' => 1, 'precio' => 1]]);

        $this->assertEquals(0, $this->renglones($nro)[0]->DESTINO);
    }

    // ---------------- 2. Validaciones ----------------

    /** 2.1 */
    public function test_cabecera_obligatoria(): void
    {
        $this->actingAs($this->operador)
            ->post(route('ped-oc.store'), $this->datos(['cliente' => '', 'numero' => '', 'forma_pago' => '', 'fecha' => '']))
            ->assertSessionHasErrors(['cliente', 'numero', 'forma_pago', 'fecha']);

        $this->assertSame(0, DB::table('ordenes compra')->count());
        $this->assertSame(100, (int) DB::table('contador oc')->value('ULTIMO'), 'Un error no debe consumir número.');
    }

    public function test_cliente_y_condicion_de_pago_deben_existir(): void
    {
        $this->actingAs($this->operador)
            ->post(route('ped-oc.store'), $this->datos(['cliente' => 99, 'forma_pago' => 99]))
            ->assertSessionHasErrors(['cliente', 'forma_pago']);
    }

    /** 2.2 */
    public function test_sin_renglones(): void
    {
        $this->actingAs($this->operador)
            ->post(route('ped-oc.store'), $this->datos([], []))
            ->assertSessionHasErrors(['items' => 'No hay artículos cargados.']);

        $this->assertSame(0, DB::table('ordenes compra')->count());
    }

    /** 2.3 */
    public function test_renglones_invalidos(): void
    {
        $this->actingAs($this->operador)
            ->post(route('ped-oc.store'), $this->datos([], [
                ['articulo' => '', 'destino' => 2, 'fecha' => '2026-12-20', 'cantidad' => 1, 'precio' => 1],
                ['articulo' => 99, 'destino' => 2, 'fecha' => '2026-12-20', 'cantidad' => 1, 'precio' => 1],
                ['articulo' => 10, 'destino' => 2, 'fecha' => '2026-12-20', 'cantidad' => 0, 'precio' => 1],
                ['articulo' => 10, 'destino' => 2, 'fecha' => '2026-12-20', 'cantidad' => 1, 'precio' => -5],
                ['articulo' => 10, 'destino' => 99, 'fecha' => '2026-12-20', 'cantidad' => 1, 'precio' => 1],
            ]))
            ->assertSessionHasErrors(['items.0.articulo', 'items.1.articulo', 'items.2.cantidad', 'items.3.precio', 'items.4.destino']);

        $this->assertSame(0, DB::table('ordenes compra')->count());
    }

    /** 2.3: hoy la fecha de entrega del renglón es opcional (ver resumen: la checklist decía que debía dar error). */
    public function test_renglon_sin_fecha_de_entrega_se_acepta(): void
    {
        $nro = $this->crearOc(['fecha_entrega' => ''], [['articulo' => 10, 'destino' => 2, 'fecha' => '', 'cantidad' => 1, 'precio' => 1]]);

        $this->assertNull($this->renglones($nro)[0]->{'FEC-VTO'});
    }

    /** 2.4 */
    public function test_numero_de_oc_de_mas_de_50_caracteres(): void
    {
        $this->actingAs($this->operador)
            ->post(route('ped-oc.store'), $this->datos(['numero' => str_repeat('9', 51)]))
            ->assertSessionHasErrors('numero');
    }

    /** 2.5 */
    public function test_despues_de_un_error_se_conserva_lo_cargado(): void
    {
        $datos = $this->datos(['numero' => '']);
        $this->actingAs($this->operador)->from(route('ped-oc.create'))->post(route('ped-oc.store'), $datos)
            ->assertRedirect(route('ped-oc.create'))
            ->assertSessionHasInput('cliente', 1)
            ->assertSessionHasInput('items', $datos['items']);

        $this->get(route('ped-oc.create'))->assertSee('value="1500.50"', false);
    }

    // ---------------- 3. Desde una cotización ----------------

    /** 3.1, 3.2 */
    public function test_generar_desde_cotizacion_trae_cliente_condicion_y_articulos(): void
    {
        $this->cotizacion();

        $r = $this->actingAs($this->operador)->get(route('ped-oc.desdeCotizacion', [55, 2]))->assertOk();

        $r->assertSee('<option value="1" data-loc', false)
          ->assertSee('Generada desde la cotización', false)
          ->assertSee('55/2')
          ->assertSee('<option value="2" selected>30 DÍAS</option>', false)
          ->assertSee('name="nro_cotizacion" value="55"', false)
          ->assertSee('name="version_cotizacion" value="2"', false)
          ->assertSee('value="40"', false)->assertSee('value="1234.5"', false)
          ->assertSee('value="6"', false)->assertSee('value="9000"', false)
          ->assertSee('Marcar la cotización como Adjudicada Total');
        // Destino de cada renglón = localidad del cliente (Mar del Plata, código 2)
        $this->assertSame(2, substr_count($r->getContent(), '<option value="2" selected>MAR DEL PLATA</option>'));
        $this->assertMatchesRegularExpression('/name="cliente".*?<option value="1"[^>]*selected/s', $r->getContent());
    }

    public function test_cotizacion_inexistente_da_404(): void
    {
        $this->actingAs($this->operador)->get(route('ped-oc.desdeCotizacion', [999, 1]))->assertNotFound();
    }

    /** 3.3, 3.5 */
    public function test_al_guardar_con_adjudicar_la_cotizacion_queda_adjudicada_total(): void
    {
        $this->cotizacion();
        $nro = $this->crearOc(['nro_cotizacion' => 55, 'version_cotizacion' => 2, 'adjudicar' => '1']);

        $this->assertSame('AT', DB::table('cotizaciones')->where('Nro_Cotizacion', 55)->value('IdStatus'));
        $oc = $this->oc($nro);
        $this->assertEquals([55, 2], [$oc->Nro_Cotizacion, $oc->Version_Cotizacion]);

        $this->get(route('ped-oc.index'))->assertSee('55/2');
        $this->assertCount(1, OrdenCompraController::deCotizacion(55, 2));
    }

    /** 3.4 */
    public function test_sin_adjudicar_la_cotizacion_no_cambia(): void
    {
        $this->cotizacion();
        $this->crearOc(['nro_cotizacion' => 55, 'version_cotizacion' => 2, 'adjudicar' => '0']);

        $this->assertSame('P', DB::table('cotizaciones')->where('Nro_Cotizacion', 55)->value('IdStatus'));
    }

    public function test_adjudica_solo_la_version_de_la_oc(): void
    {
        $this->cotizacion(55, 1);
        $this->cotizacion(55, 2);
        $this->crearOc(['nro_cotizacion' => 55, 'version_cotizacion' => 2, 'adjudicar' => '1']);

        $this->assertSame('P', DB::table('cotizaciones')->where('Nro_Cotizacion', 55)->where('Version', 1)->value('IdStatus'));
        $this->assertSame('AT', DB::table('cotizaciones')->where('Nro_Cotizacion', 55)->where('Version', 2)->value('IdStatus'));
    }

    // ---------------- 4. Modificación ----------------

    /** 4.1 */
    public function test_modificar_cabecera_y_renglones_recalcula_el_total(): void
    {
        $nro = $this->crearOc();
        $items = $this->itemsDelForm($nro, [0 => ['cantidad' => 20, 'precio' => 100]]);
        unset($items[1]);                                                              // quita el segundo renglón
        $items[] = ['articulo' => 20, 'destino' => 1, 'fecha' => '2026-12-30', 'cantidad' => 1, 'precio' => 50];   // agrega uno

        $this->put(route('ped-oc.update', $nro), $this->datos(['numero' => 'OC-NUEVA', 'cliente' => 2, 'forma_pago' => 2], array_values($items)))
            ->assertRedirect(route('ped-oc.edit', $nro))->assertSessionHas('ok', "Orden de compra Nº interno {$nro} actualizada.");

        $oc = $this->oc($nro);
        $this->assertEquals(['OC-NUEVA', 2, 2], [$oc->NUMERO, $oc->CLIENTE, $oc->{'FORMA-PAGO'}]);
        $this->assertEquals(2050.00, (float) $oc->{'IMP-TOTAL'});
        $v = $this->renglones($nro);
        $this->assertCount(2, $v);
        $this->assertEquals([20, 20], [$v[0]->CANTIDAD, $v[1]->ARTICULO]);
    }

    /** 4.4: al modificar se conservan los ID de los renglones y lo entregado. */
    public function test_modificar_conserva_los_renglones_y_lo_entregado(): void
    {
        $nro = $this->crearOc();
        $v = $this->renglones($nro);
        $this->entregar($v[0]->ID, 4);

        $this->put(route('ped-oc.update', $nro), $this->datos([], $this->itemsDelForm($nro, [0 => ['cantidad' => 12]])))
            ->assertSessionHasNoErrors();

        $despues = $this->renglones($nro);
        $this->assertEquals($v->pluck('ID')->all(), $despues->pluck('ID')->all());
        $this->assertEquals(4, $despues[0]->{'CANT-ENT'});
        $this->assertEquals(12, $despues[0]->CANTIDAD);
        $this->assertSame('EP', $this->oc($nro)->ESTADO);
        // El remito sigue apuntando al renglón
        $this->assertTrue(DB::table('remitos items')->where('IdItem_OC', $v[0]->ID)->exists());
    }

    /** 4.3 */
    public function test_no_se_puede_pedir_menos_de_lo_entregado(): void
    {
        $nro = $this->crearOc();
        $this->entregar($this->renglones($nro)[0]->ID, 4);

        $this->put(route('ped-oc.update', $nro), $this->datos([], $this->itemsDelForm($nro, [0 => ['cantidad' => 3]])))
            ->assertSessionHasErrors(['items' => 'Artículo VIG-6: la cantidad no puede ser menor que lo entregado. Ya se entregaron 4 unidades, así que tiene que ser 4 o más.']);

        $this->assertEquals(10, $this->renglones($nro)[0]->CANTIDAD);
    }

    public function test_se_puede_pedir_exactamente_lo_entregado(): void
    {
        $nro = $this->crearOc();
        $this->entregar($this->renglones($nro)[0]->ID, 4);

        $this->put(route('ped-oc.update', $nro), $this->datos([], $this->itemsDelForm($nro, [0 => ['cantidad' => 4]])))
            ->assertSessionHasNoErrors();
    }

    /** 4.2 (lado servidor): un renglón con entregas no se puede quitar. */
    public function test_no_se_puede_quitar_un_renglon_con_entregas(): void
    {
        $nro = $this->crearOc();
        $this->entregar($this->renglones($nro)[0]->ID, 4);
        $items = $this->itemsDelForm($nro);
        unset($items[0]);

        $this->put(route('ped-oc.update', $nro), $this->datos([], array_values($items)))
            ->assertSessionHasErrors(['items' => 'El artículo VIG-6 ya tiene 4 unidades entregadas: no se puede quitar de la orden.']);

        $this->assertCount(2, $this->renglones($nro));
    }

    /** 4.2 (pantalla): el renglón entregado no tiene ✕ y su artículo no se puede cambiar. */
    public function test_el_formulario_bloquea_el_renglon_entregado(): void
    {
        $nro = $this->crearOc();
        $this->entregar($this->renglones($nro)[0]->ID, 4);

        $html = $this->get(route('ped-oc.edit', $nro))->assertOk()->getContent();
        // Renglón sin entregas + el molde oculto (<template>) para renglones nuevos; el entregado no tiene ✕.
        $this->assertSame(2, substr_count($html, 'class="ico-btn peligro i-del"'), 'Solo el renglón sin entregas tiene ✕.');
        $this->assertStringContainsString('style="pointer-events:none" tabindex="-1"', $html);
        $this->assertStringContainsString('min="4"', $html);
    }

    public function test_oc_inexistente_da_404(): void
    {
        $this->actingAs($this->operador);
        $this->get(route('ped-oc.edit', 999))->assertNotFound();
        $this->put(route('ped-oc.update', 999), $this->datos())->assertNotFound();
        $this->delete(route('ped-oc.destroy', 999))->assertNotFound();
        $this->get(route('ped-con-oc.show', 999))->assertNotFound();
    }

    // ---------------- 5. Eliminar y estados ----------------

    /** 5.1, 5.2 */
    public function test_eliminar_pendiente_vuelve_al_listado_con_los_filtros(): void
    {
        $nro = $this->crearOc();
        $this->get(route('ped-oc.index', ['cliente' => 1, 'estado' => 'P']))->assertOk();

        $this->get(route('ped-oc.edit', $nro))->assertSee('¿Confirma borrar la orden OC-4512?');
        $this->delete(route('ped-oc.destroy', $nro))
            ->assertRedirect(route('ped-oc.index', ['cliente' => 1, 'estado' => 'P']))
            ->assertSessionHas('ok', "Orden de compra Nº interno {$nro} eliminada.");

        $this->assertNull($this->oc($nro));
        $this->assertSame(0, DB::table('oc vtos')->where('NRO-OC', $nro)->count());
        $this->assertSame(0, DB::table('oc items')->where('NRO-OC', $nro)->count());
    }

    /** 5.3 */
    public function test_no_se_elimina_una_oc_con_entregas(): void
    {
        $nro = $this->crearOc();
        $this->entregar($this->renglones($nro)[0]->ID, 1);

        $this->get(route('ped-oc.edit', $nro))->assertDontSee('¿Confirma borrar la orden');
        $this->from(route('ped-oc.edit', $nro))->delete(route('ped-oc.destroy', $nro))
            ->assertRedirect(route('ped-oc.edit', $nro))
            ->assertSessionHasErrors(['oc' => 'La orden tiene artículos entregados. No puede eliminarse.']);

        $this->assertNotNull($this->oc($nro));
    }

    /** 5.4 */
    public function test_estado_segun_lo_entregado(): void
    {
        $nro = $this->crearOc();   // 10 + 3 unidades
        $v = $this->renglones($nro);
        $this->assertSame('P', $this->oc($nro)->ESTADO);

        $this->entregar($v[0]->ID, 10);
        $this->assertSame('EP', $this->oc($nro)->ESTADO);

        $this->entregar($v[1]->ID, 3);
        $this->assertSame('ET', $this->oc($nro)->ESTADO);
    }

    // ---------------- 6. Listado y Consultas › Órdenes de compra ----------------

    private function variasOc(): array
    {
        $this->cotizacion(77, 1);
        return [
            'a' => $this->crearOc(['numero' => 'ABC-1001', 'cliente' => 1, 'fecha' => '2026-10-05']),
            'b' => $this->crearOc(['numero' => 'XYZ-2002', 'cliente' => 2, 'fecha' => '2026-11-15', 'nro_cotizacion' => 77, 'version_cotizacion' => 1]),
            'c' => $this->crearOc(['numero' => 'ABC-3003', 'cliente' => 2, 'fecha' => '2026-12-01']),
        ];
    }

    /** 6.1, 6.2 */
    public function test_busca_por_numero_parcial_numero_interno_y_cotizacion(): void
    {
        $n = $this->variasOc();

        foreach (['ped-oc', 'ped-con-oc'] as $ruta) {
            $this->get(route("{$ruta}.index", ['q' => '1001']))->assertSee('ABC-1001')->assertDontSee('XYZ-2002')->assertDontSee('ABC-3003');
            $this->get(route("{$ruta}.index", ['q' => 'ABC']))->assertSee('ABC-1001')->assertSee('ABC-3003')->assertDontSee('XYZ-2002');
            $this->get(route("{$ruta}.index", ['q' => (string) $n['c']]))->assertSee('ABC-3003')->assertDontSee('ABC-1001');
            $this->get(route("{$ruta}.index", ['q' => '77']))->assertSee('XYZ-2002')->assertDontSee('ABC-3003');
        }
    }

    /** 6.3 */
    public function test_filtra_por_cliente_estado_y_fechas_combinados(): void
    {
        $n = $this->variasOc();
        $this->entregar($this->renglones($n['c'])[0]->ID, 1);   // c queda EP

        $this->get(route('ped-oc.index', ['cliente' => 2]))->assertSee('XYZ-2002')->assertSee('ABC-3003')->assertDontSee('ABC-1001');
        $this->get(route('ped-oc.index', ['estado' => 'EP']))->assertSee('ABC-3003')->assertDontSee('XYZ-2002');
        $this->get(route('ped-oc.index', ['desde' => '2026-11-01', 'hasta' => '2026-11-30']))->assertSee('XYZ-2002')->assertDontSee('ABC-1001')->assertDontSee('ABC-3003');
        $this->get(route('ped-oc.index', ['cliente' => 2, 'estado' => 'P', 'desde' => '2026-11-01']))
            ->assertSee('XYZ-2002')->assertDontSee('ABC-3003')->assertDontSee('ABC-1001');
    }

    public function test_filtros_invalidos_dan_error(): void
    {
        $this->actingAs($this->operador)->get(route('ped-oc.index', ['estado' => 'X', 'desde' => 'ayer']))
            ->assertSessionHasErrors(['estado', 'desde']);
    }

    /** 6.5 */
    public function test_busqueda_sin_resultados(): void
    {
        $this->actingAs($this->operador)->get(route('ped-con-oc.index', ['q' => 'NADA']))
            ->assertSee('No hay órdenes de compra para esa búsqueda.');
    }

    /** 6.6 */
    public function test_pagina_de_a_25_y_conserva_los_filtros(): void
    {
        foreach (range(1, 26) as $i) {
            $this->crearOc(['numero' => sprintf('PAG-%02d', $i)]);
        }

        $this->get(route('ped-oc.index', ['cliente' => 1]))->assertSee('PAG-26')->assertSee('PAG-02')->assertDontSee('PAG-01<', false)
            ->assertSee(e(route('ped-oc.index', ['cliente' => 1, 'page' => 2])), false);
        $this->get(route('ped-oc.index', ['cliente' => 1, 'page' => 2]))->assertSee('PAG-01');
    }

    /** 6.7 */
    public function test_la_consulta_es_solo_lectura(): void
    {
        $nro = $this->crearOc();

        $this->get(route('ped-con-oc.index'))->assertOk()
            ->assertDontSee(route('ped-oc.create'))
            ->assertSee(route('ped-con-oc.show', $nro))
            ->assertDontSee(route('ped-oc.edit', $nro));
    }

    /** 6.8, 6.9 */
    public function test_el_detalle_muestra_pedido_entregado_pendiente_y_remitos(): void
    {
        $nro = $this->crearOc();
        $v = $this->renglones($nro);
        $this->entregar($v[0]->ID, 4);
        DB::table('remitos items')->where('IdItem_OC', $v[0]->ID)->update(['Cant_devuelta' => 1]);

        $html = $this->get(route('ped-con-oc.show', $nro))->assertOk()
            ->assertSee('Orden de compra OC-4512')->assertSee('HORMIGONES DEL SUR SA')->assertSee('CONTADO')
            ->assertSee('Entregada parcialmente')->assertSee('$ 39.005,00')
            ->assertSeeInOrder(['VIG-6', 'MAR DEL PLATA', '20/12/2026', '10', '4', '6'])
            ->assertSeeInOrder(['05/12/2026', (string) (7000 + $v[0]->ID), 'VIG-6', '4', '1'])
            ->getContent();
        $this->assertSame(2, substr_count($html, 'class="num tag-err"'), 'Pendientes > 0 resaltados.');
    }

    // ---------------- 7. Permisos ----------------

    /** 7.1, 7.2, 7.3 */
    public function test_nivel_consulta_no_modifica(): void
    {
        $nro = $this->crearOc();
        $this->cotizacion();
        $this->actingAs($this->consulta);

        $this->get(route('ped-oc.index'))->assertOk()->assertDontSee(route('ped-oc.create'));
        $this->get(route('ped-oc.edit', $nro))->assertOk()
            ->assertSee('<fieldset class="plano" disabled', false)
            ->assertDontSee('>Guardar</button>', false)->assertDontSee('¿Confirma borrar la orden')
            ->assertSee('>Volver</a>', false);

        $this->get(route('ped-oc.create'))->assertForbidden();
        $this->get(route('ped-oc.desdeCotizacion', [55, 2]))->assertForbidden();
        $this->post(route('ped-oc.store'), $this->datos())->assertForbidden();
        $this->put(route('ped-oc.update', $nro), $this->datos(['numero' => 'CAMBIADA']))->assertForbidden();
        $this->delete(route('ped-oc.destroy', $nro))->assertForbidden();

        $this->assertSame('OC-4512', $this->oc($nro)->NUMERO);
        $this->assertSame(1, DB::table('ordenes compra')->count());
    }

    /** 7.4 */
    public function test_nivel_consulta_usa_la_consulta(): void
    {
        $nro = $this->crearOc();

        $this->actingAs($this->consulta)->get(route('ped-con-oc.index'))->assertOk()->assertSee('OC-4512');
        $this->get(route('ped-con-oc.show', $nro))->assertOk();
    }

    /** 7.5, 7.6 */
    public function test_sin_acceso(): void
    {
        $nro = $this->crearOc();
        $this->actingAs($this->usuario());

        $this->get(route('home'))->assertOk()->assertDontSee(route('ped-oc.index'))->assertDontSee(route('ped-con-oc.index'));
        $this->get('/pedidos/ordenes-compra')->assertForbidden();
        $this->get('/pedidos/consultas/ordenes-compra')->assertForbidden();
        $this->get(route('ped-con-oc.show', $nro))->assertForbidden();
    }

    /** 7.7 */
    public function test_funcion_deshabilitada_da_404_incluso_al_administrador(): void
    {
        DB::table('accesos')->where('codigo', 'ped-oc')->update(['habilitado' => false]);
        $this->actingAs($this->usuario('Administrador'));

        $this->get(route('home'))->assertOk()->assertDontSee(route('ped-oc.index'))->assertSee(route('ped-con-oc.index'));
        $this->get('/pedidos/ordenes-compra')->assertNotFound();
        $this->get('/pedidos/ordenes-compra/nueva')->assertNotFound();
    }
}
