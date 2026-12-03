<?php

namespace Tests\Feature;

use App\Models\Acceso;
use App\Models\Cliente;
use App\Models\User;
use Illuminate\Support\Facades\DB;
use PHPUnit\Framework\Attributes\DataProvider;
use Tests\Concerns\BaseLegacy;
use Tests\TestCase;

/** ABM de clientes (Clientes.frm, con el cambio de estado de StCltes.frm y el listado de InfCltes.frm): permisos, búsqueda, alta, modificación, estado, baja e impresión. */
class ClienteTest extends TestCase
{
    use BaseLegacy;

    private User $operador;   // nivel M en clientes
    private User $consulta;   // nivel C en clientes

    protected function setUp(): void
    {
        parent::setUp();

        DB::table('ciudades')->insert([['CODIGO' => 1, 'DESCRIPCION' => 'BALCARCE'], ['CODIGO' => 2, 'DESCRIPCION' => 'MAR DEL PLATA']]);
        DB::table('provincias')->insert(['CODIGO' => 1, 'DESCRIPCION' => 'BUENOS AIRES']);
        DB::table('iva')->insert([['CODIGO' => 1, 'DESCRIPCION' => 'RESP. INSCRIPTO'], ['CODIGO' => 2, 'DESCRIPCION' => 'MONOTRIBUTO']]);

        $this->operador = $this->usuario('Operador comercial');
        $this->consulta = $this->usuario('Consulta comercial');
    }

    private function cliente(array $datos = []): Cliente
    {
        $c = new Cliente();
        $c->forceFill($datos + [
            'RAZON-SOCIAL' => 'CLIENTE DE PRUEBA', 'LOCALIDAD' => 1, 'PROVINCIA' => 1, 'IVA' => 1, 'IdStatus' => 'N',
        ])->save();

        return $c;
    }

    private function datosValidos(array $cambios = []): array
    {
        return $cambios + [
            'razon_social' => 'Hormigones del Sur SA', 'direccion' => 'Ruta 226 km 60', 'telefono' => '2266-123456',
            'localidad' => 1, 'cod_postal' => 7620, 'provincia' => 1, 'iva' => 1,
            'cuit' => '30-12345678-9', 'contacto' => 'Juan Pérez', 'email' => 'compras@hds.test', 'estado' => 'N',
        ];
    }

    // ---------------- Seguridad ----------------

    public function test_sin_sesion_redirige_al_login(): void
    {
        $this->get(route('clientes.index'))->assertRedirect(route('login'));
    }

    public function test_usuario_sin_acceso_recibe_403(): void
    {
        $this->actingAs($this->usuario())->get(route('clientes.index'))->assertForbidden();
    }

    public function test_usuario_inactivo_recibe_403(): void
    {
        $this->operador->update(['activo' => false]);

        $this->actingAs($this->operador)->get(route('clientes.index'))->assertForbidden();
    }

    public function test_consulta_puede_ver_pero_no_modificar(): void
    {
        $c = $this->cliente();
        $this->actingAs($this->consulta);

        $this->get(route('clientes.index'))->assertOk()->assertDontSee(route('clientes.create'));
        $this->get(route('clientes.edit', $c))->assertOk();
        $this->get(route('clientes.print'))->assertOk();

        $this->get(route('clientes.create'))->assertForbidden();
        $this->post(route('clientes.store'), $this->datosValidos())->assertForbidden();
        $this->put(route('clientes.update', $c), $this->datosValidos())->assertForbidden();
        $this->delete(route('clientes.destroy', $c))->assertForbidden();

        $this->assertSame(1, Cliente::count());
        $this->assertSame('CLIENTE DE PRUEBA', $c->fresh()->razon_social);
    }

    public function test_administrador_puede_modificar(): void
    {
        $this->actingAs($this->usuario('Administrador'))
            ->get(route('clientes.create'))->assertOk();
    }

    // ---------------- Consulta ----------------

    public function test_listado_ordenado_por_razon_social(): void
    {
        $this->cliente(['RAZON-SOCIAL' => 'ZETA SRL']);
        $this->cliente(['RAZON-SOCIAL' => 'ALFA SA']);

        $this->actingAs($this->operador)->get(route('clientes.index'))
            ->assertOk()->assertSeeInOrder(['ALFA SA', 'ZETA SRL'])->assertSee(route('clientes.create'));
    }

    public function test_busca_por_razon_social_cuit_contacto_y_codigo(): void
    {
        $a = $this->cliente(['RAZON-SOCIAL' => 'ALFA SA', 'CUIT' => '30-11111111-1', 'CONTACTO' => 'Marta']);
        $this->cliente(['RAZON-SOCIAL' => 'BETA SRL', 'CUIT' => '30-22222222-2', 'CONTACTO' => 'Pedro']);
        $this->actingAs($this->consulta);

        foreach (['alfa', '11111111', 'Marta', (string) $a->CODIGO] as $q) {
            $this->get(route('clientes.index', ['q' => $q]))
                ->assertOk()->assertSee('ALFA SA')->assertDontSee('BETA SRL');
        }

        $this->get(route('clientes.index', ['q' => 'inexistente']))->assertSee('No hay clientes para esa búsqueda.');
    }

    public function test_filtra_por_localidad(): void
    {
        $this->cliente(['RAZON-SOCIAL' => 'DE BALCARCE', 'LOCALIDAD' => 1]);
        $this->cliente(['RAZON-SOCIAL' => 'DE MAR DEL PLATA', 'LOCALIDAD' => 2]);

        $this->actingAs($this->consulta)->get(route('clientes.index', ['localidad' => 2]))
            ->assertSee('DE MAR DEL PLATA')->assertDontSee('DE BALCARCE');
    }

    public function test_pagina_de_a_25(): void
    {
        foreach (range(1, 26) as $i) {
            $this->cliente(['RAZON-SOCIAL' => sprintf('CLIENTE %02d', $i)]);
        }

        $this->actingAs($this->consulta)->get(route('clientes.index'))
            ->assertSee('CLIENTE 25')->assertDontSee('CLIENTE 26');
        $this->get(route('clientes.index', ['page' => 2]))->assertSee('CLIENTE 26');
    }

    public function test_cliente_inexistente_o_codigo_no_numerico_da_404(): void
    {
        $this->actingAs($this->consulta);

        $this->get('/clientes/999')->assertNotFound();
        $this->get('/clientes/abc')->assertNotFound();
    }

    public function test_imprimir_respeta_el_filtro(): void
    {
        $this->cliente(['RAZON-SOCIAL' => 'DE BALCARCE', 'LOCALIDAD' => 1]);
        $this->cliente(['RAZON-SOCIAL' => 'DE MAR DEL PLATA', 'LOCALIDAD' => 2]);

        $this->actingAs($this->consulta)->get(route('clientes.print', ['localidad' => 1]))
            ->assertOk()->assertSee('DE BALCARCE')->assertDontSee('DE MAR DEL PLATA');
    }

    // ---------------- Alta ----------------

    public function test_alta_guarda_en_mayusculas_y_estado_normal(): void
    {
        $r = $this->actingAs($this->operador)->post(route('clientes.store'), $this->datosValidos(['razon_social' => '  Hormigones del Sur SA  ']));

        $c = Cliente::sole();
        $r->assertRedirect(route('clientes.edit', $c))->assertSessionHas('ok');
        $this->assertSame('HORMIGONES DEL SUR SA', $c->razon_social);
        $this->assertSame('N', $c->IdStatus);
        $this->assertSame('compras@hds.test', $c->email);
        $this->assertEquals(7620, $c->cod_postal);
        $this->assertEquals(1, $c->LOCALIDAD);
    }

    public function test_alta_sin_codigo_postal_guarda_cero(): void
    {
        $this->actingAs($this->operador)->post(route('clientes.store'), $this->datosValidos(['cod_postal' => '']));

        $this->assertEquals(0, Cliente::sole()->cod_postal);
    }

    public function test_alta_valida_campos_obligatorios(): void
    {
        $this->actingAs($this->operador)->post(route('clientes.store'), [])
            ->assertSessionHasErrors(['razon_social', 'localidad', 'provincia', 'iva']);

        $this->assertSame(0, Cliente::count());
    }

    public function test_alta_valida_que_existan_localidad_provincia_e_iva(): void
    {
        $this->actingAs($this->operador)
            ->post(route('clientes.store'), $this->datosValidos(['localidad' => 99, 'provincia' => 99, 'iva' => 99]))
            ->assertSessionHasErrors(['localidad', 'provincia', 'iva']);
    }

    public function test_alta_valida_largos_maximos(): void
    {
        $this->actingAs($this->operador)
            ->post(route('clientes.store'), $this->datosValidos([
                'razon_social' => str_repeat('A', 101), 'direccion' => str_repeat('A', 51), 'telefono' => str_repeat('1', 21),
                'cuit' => str_repeat('1', 21), 'contacto' => str_repeat('A', 51), 'email' => str_repeat('a', 51),
            ]))
            ->assertSessionHasErrors(['razon_social', 'direccion', 'telefono', 'cuit', 'contacto', 'email']);
    }

    public function test_alta_rechaza_razon_social_repetida_sin_importar_mayusculas(): void
    {
        $this->cliente(['RAZON-SOCIAL' => 'HORMIGONES DEL SUR SA']);

        $this->actingAs($this->operador)
            ->post(route('clientes.store'), $this->datosValidos(['razon_social' => 'hormigones del sur sa']))
            ->assertSessionHasErrors(['razon_social' => 'Ya existe un cliente con esa razón social.']);

        $this->assertSame(1, Cliente::count());
    }

    // ---------------- Modificación ----------------

    public function test_modificacion_actualiza_datos(): void
    {
        $c = $this->cliente(['RAZON-SOCIAL' => 'VIEJO NOMBRE', 'IdStatus' => 'M']);

        $this->actingAs($this->operador)
            ->put(route('clientes.update', $c), $this->datosValidos(['razon_social' => 'nuevo nombre', 'localidad' => 2, 'iva' => 2, 'estado' => 'M']))
            ->assertRedirect(route('clientes.edit', $c))->assertSessionHas('ok');

        $c->refresh();
        $this->assertSame('NUEVO NOMBRE', $c->razon_social);
        $this->assertEquals(2, $c->LOCALIDAD);
        $this->assertEquals(2, $c->IVA);
        $this->assertSame('M', $c->IdStatus);
    }

    public function test_modificacion_permite_conservar_su_propia_razon_social(): void
    {
        $c = $this->cliente(['RAZON-SOCIAL' => 'HORMIGONES DEL SUR SA']);

        $this->actingAs($this->operador)
            ->put(route('clientes.update', $c), $this->datosValidos())
            ->assertSessionHasNoErrors();
    }

    public function test_modificacion_rechaza_razon_social_de_otro_cliente(): void
    {
        $this->cliente(['RAZON-SOCIAL' => 'OTRO CLIENTE']);
        $c = $this->cliente(['RAZON-SOCIAL' => 'MI CLIENTE']);

        $this->actingAs($this->operador)
            ->put(route('clientes.update', $c), $this->datosValidos(['razon_social' => 'Otro Cliente']))
            ->assertSessionHasErrors('razon_social');

        $this->assertSame('MI CLIENTE', $c->fresh()->razon_social);
    }

    public function test_formulario_de_edicion_muestra_los_datos(): void
    {
        $c = $this->cliente(['RAZON-SOCIAL' => 'ALFA SA', 'E-MAIL' => 'alfa@test.test', 'COD-POSTAL' => 7620]);

        $this->actingAs($this->operador)->get(route('clientes.edit', $c))
            ->assertOk()->assertSee("Cliente {$c->CODIGO}")->assertSee('ALFA SA')->assertSee('alfa@test.test')->assertSee('7620');
    }

    // ---------------- Estado (ex StCltes.frm) ----------------

    public function test_cambia_el_estado_desde_la_ficha(): void
    {
        $c = $this->cliente(['RAZON-SOCIAL' => 'HORMIGONES DEL SUR SA']);

        $this->actingAs($this->operador)
            ->put(route('clientes.update', $c), $this->datosValidos(['estado' => 'J']))
            ->assertSessionHasNoErrors();

        $this->assertSame('J', $c->fresh()->IdStatus);
    }

    public function test_alta_con_estado_elegido(): void
    {
        $this->actingAs($this->operador)->post(route('clientes.store'), $this->datosValidos(['estado' => 'M']));

        $this->assertSame('M', Cliente::sole()->IdStatus);
    }

    public function test_estado_obligatorio_y_valido(): void
    {
        $c = $this->cliente();
        $this->actingAs($this->operador);

        $this->put(route('clientes.update', $c), $this->datosValidos(['estado' => 'X']))->assertSessionHasErrors('estado');
        $this->put(route('clientes.update', $c), $this->datosValidos(['estado' => '']))->assertSessionHasErrors('estado');

        $this->assertSame('N', $c->fresh()->IdStatus);
    }

    public function test_la_ficha_muestra_el_estado_y_sin_estado_es_normal(): void
    {
        $moroso = $this->cliente(['RAZON-SOCIAL' => 'A', 'IdStatus' => 'M']);
        $sinEstado = $this->cliente(['RAZON-SOCIAL' => 'B', 'IdStatus' => null]);
        $this->actingAs($this->operador);

        $this->get(route('clientes.edit', $moroso))->assertSee('<option value="M" selected', false);
        $this->get(route('clientes.edit', $sinEstado))->assertSee('<option value="N" selected', false);
        $this->get(route('clientes.create'))->assertSee('<option value="N" selected', false);
    }

    public function test_consulta_no_puede_cambiar_el_estado(): void
    {
        $c = $this->cliente();

        $this->actingAs($this->consulta)
            ->put(route('clientes.update', $c), $this->datosValidos(['estado' => 'B']))
            ->assertForbidden();

        $this->assertSame('N', $c->fresh()->IdStatus);
    }

    public function test_filtra_por_estado_y_normal_incluye_sin_estado(): void
    {
        $this->cliente(['RAZON-SOCIAL' => 'CLIENTE NORMAL', 'IdStatus' => 'N']);
        $this->cliente(['RAZON-SOCIAL' => 'CLIENTE SIN ESTADO', 'IdStatus' => null]);
        $this->cliente(['RAZON-SOCIAL' => 'CLIENTE MOROSO', 'IdStatus' => 'M']);
        $this->actingAs($this->consulta);

        $this->get(route('clientes.index', ['estado' => 'N']))
            ->assertSee('CLIENTE NORMAL')->assertSee('CLIENTE SIN ESTADO')->assertDontSee('CLIENTE MOROSO');
        $this->get(route('clientes.index', ['estado' => 'M']))
            ->assertSee('CLIENTE MOROSO')->assertDontSee('CLIENTE NORMAL');
        $this->get(route('clientes.index', ['estado' => 'X']))
            ->assertSee('CLIENTE MOROSO')->assertSee('CLIENTE NORMAL');   // estado desconocido: se ignora
    }

    public function test_filtra_solo_con_movimientos(): void
    {
        $conRemito = $this->cliente(['RAZON-SOCIAL' => 'CON REMITO']);
        $conOc = $this->cliente(['RAZON-SOCIAL' => 'CON OC']);
        $conCtaCte = $this->cliente(['RAZON-SOCIAL' => 'CON CTA CTE']);
        $soloCotiz = $this->cliente(['RAZON-SOCIAL' => 'SOLO COTIZACION']);
        $this->cliente(['RAZON-SOCIAL' => 'SIN NADA']);
        DB::table('remitos')->insert(['CLIENTE' => $conRemito->CODIGO]);
        DB::table('ordenes compra')->insert(['CLIENTE' => $conOc->CODIGO]);
        DB::table('cta cte')->insert(['CLIENTE' => $conCtaCte->CODIGO]);
        DB::table('cotizaciones')->insert(['IdCliente' => $soloCotiz->CODIGO]);

        $this->actingAs($this->consulta)->get(route('clientes.index', ['con_mov' => 1]))
            ->assertSee(['CON REMITO', 'CON OC', 'CON CTA CTE'])
            ->assertDontSee('SOLO COTIZACION')->assertDontSee('SIN NADA');
    }

    public function test_imprimir_con_todos_los_filtros(): void
    {
        $si = $this->cliente(['RAZON-SOCIAL' => 'MOROSO CON MOV', 'IdStatus' => 'M', 'LOCALIDAD' => 1]);
        $this->cliente(['RAZON-SOCIAL' => 'MOROSO SIN MOV', 'IdStatus' => 'M', 'LOCALIDAD' => 1]);
        $otra = $this->cliente(['RAZON-SOCIAL' => 'NORMAL CON MOV', 'IdStatus' => 'N', 'LOCALIDAD' => 1]);
        DB::table('remitos')->insert([['CLIENTE' => $si->CODIGO], ['CLIENTE' => $otra->CODIGO]]);

        $this->actingAs($this->consulta)
            ->get(route('clientes.print', ['q' => 'moroso', 'localidad' => 1, 'estado' => 'M', 'con_mov' => 1]))
            ->assertOk()
            ->assertSee('MOROSO CON MOV')->assertDontSee('MOROSO SIN MOV')->assertDontSee('NORMAL CON MOV')
            ->assertSee('Búsqueda: moroso · Localidad: BALCARCE · Estado: Moroso · Solo con movimientos');
    }

    public function test_csv_con_los_filtros_de_la_grilla(): void
    {
        $si = $this->cliente(['RAZON-SOCIAL' => 'MOROSO ÑANDÚ SA', 'IdStatus' => 'M', 'CUIT' => '30-1', 'E-MAIL' => 'a@b.test', 'COD-POSTAL' => 7620]);
        $this->cliente(['RAZON-SOCIAL' => 'NORMAL SRL', 'IdStatus' => 'N']);

        $r = $this->actingAs($this->consulta)->get(route('clientes.csv', ['estado' => 'M']));

        $r->assertOk()->assertDownload('listado-clientes-' . now()->format('Ymd') . '.csv');
        $this->assertStringContainsString('text/csv', $r->headers->get('Content-Type'));
        $csv = $r->streamedContent();
        $this->assertStringStartsWith("\xEF\xBB\xBF", $csv, 'Falta el BOM para que Excel lea los acentos.');
        $lineas = array_values(array_filter(explode("\n", substr($csv, 3))));
        $this->assertCount(2, $lineas, 'Encabezado + 1 cliente.');
        $this->assertSame('Código;"Razón social";Dirección;Localidad;CP;Provincia;Teléfono;Fax;CUIT;IVA;Contacto;E-mail;Estado', $lineas[0]);
        $this->assertSame("{$si->CODIGO};\"MOROSO ÑANDÚ SA\";;BALCARCE;7620;\"BUENOS AIRES\";;;30-1;\"RESP. INSCRIPTO\";;a@b.test;Moroso", $lineas[1]);
    }

    public function test_csv_requiere_acceso(): void
    {
        $this->actingAs($this->usuario())->get(route('clientes.csv'))->assertForbidden();
    }

    public function test_la_impresion_tiene_el_boton_csv_con_los_mismos_filtros(): void
    {
        $this->actingAs($this->consulta)
            ->get(route('clientes.print', ['q' => 'abc', 'estado' => 'B', 'otro' => 'x']))
            ->assertSee('Descargar CSV')
            ->assertSee(e(route('clientes.csv', ['q' => 'abc', 'estado' => 'B'])), false);
    }

    public function test_el_boton_imprimir_lleva_los_filtros_de_la_grilla(): void
    {
        $this->actingAs($this->consulta)
            ->get(route('clientes.index', ['q' => 'abc', 'localidad' => 2, 'estado' => 'B', 'con_mov' => 1, 'page' => 1]))
            ->assertSee(e(route('clientes.print', ['q' => 'abc', 'localidad' => 2, 'estado' => 'B', 'con_mov' => 1])), false);
    }

    public function test_ya_no_existen_las_opciones_de_estado_y_listado(): void
    {
        $admin = $this->usuario('Administrador');

        $this->assertFalse(Acceso::whereIn('codigo', ['fac-clientes-estado', 'fac-clientes-listado'])->exists());
        $this->actingAs($admin)->get('/clientes-estado')->assertNotFound();
        $this->get('/informes/facturacion/clientes-listado')->assertNotFound();
        $this->get(route('home'))->assertOk()
            ->assertSee(route('clientes.index'))   // el menú de Clientes se muestra...
            ->assertDontSee('Cambio de estado de clientes')->assertDontSee('Listado de clientes');   // ...pero sin las opciones viejas
    }

    // ---------------- Baja ----------------

    public function test_baja_de_cliente_sin_movimientos_vuelve_a_la_ultima_consulta(): void
    {
        $c = $this->cliente();
        $this->actingAs($this->operador);

        $this->get(route('clientes.index', ['q' => 'prueba', 'page' => 1]))->assertOk();
        $this->delete(route('clientes.destroy', $c))
            ->assertRedirect(route('clientes.index', ['q' => 'prueba', 'page' => 1]))
            ->assertSessionHas('ok');

        $this->assertNull(Cliente::find($c->CODIGO));
    }

    public function test_la_confirmacion_de_borrado_incluye_el_cuit_si_tiene(): void
    {
        $conCuit = $this->cliente(['RAZON-SOCIAL' => 'CON CUIT', 'CUIT' => '30-12345678-9']);
        $sinCuit = $this->cliente(['RAZON-SOCIAL' => 'SIN CUIT', 'CUIT' => '  ']);
        $this->actingAs($this->operador);

        $this->get(route('clientes.edit', $conCuit))
            ->assertSee("¿Confirma el borrado del cliente {$conCuit->CODIGO} - CON CUIT (CUIT 30-12345678-9)?", false);
        $this->get(route('clientes.edit', $sinCuit))
            ->assertSee("¿Confirma el borrado del cliente {$sinCuit->CODIGO} - SIN CUIT?", false);
    }

    public static function tablasConMovimientos(): array
    {
        return collect(Cliente::REFERENCIAS)->map(fn ($col, $tabla) => [$tabla, $col])->all();
    }

    #[DataProvider('tablasConMovimientos')]
    public function test_no_borra_cliente_con_movimientos(string $tabla, string $columna): void
    {
        $c = $this->cliente();
        DB::table($tabla)->insert([$columna => $c->CODIGO]);

        $this->actingAs($this->operador)
            ->from(route('clientes.edit', $c))
            ->delete(route('clientes.destroy', $c))
            ->assertRedirect(route('clientes.edit', $c))
            ->assertSessionHasErrors(['cliente' => "No puede eliminarse: el cliente tiene registros en {$tabla}."]);

        $this->assertNotNull(Cliente::find($c->CODIGO));
    }

    public function test_movimientos_de_otro_cliente_no_impiden_la_baja(): void
    {
        $c = $this->cliente(['RAZON-SOCIAL' => 'A']);
        $otro = $this->cliente(['RAZON-SOCIAL' => 'B']);
        DB::table('facturas')->insert(['CLIENTE' => $otro->CODIGO]);

        $this->assertNull($c->tablaConMovimientos());
        $this->assertSame('facturas', $otro->tablaConMovimientos());
    }
}
