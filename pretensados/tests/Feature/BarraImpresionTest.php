<?php

namespace Tests\Feature;

use App\Informes\Tablas\SobresClientes;
use Illuminate\Support\Facades\DB;
use Illuminate\Support\Facades\View;
use Tests\Concerns\BaseLegacy;
use Tests\TestCase;

/** Barra de acciones de las páginas de impresión: estilos comunes (css/print.css) y botones con la estética de la app. */
class BarraImpresionTest extends TestCase
{
    use BaseLegacy;

    protected function setUp(): void
    {
        parent::setUp();
        DB::table('ciudades')->insert(['CODIGO' => 1, 'DESCRIPCION' => 'BALCARCE']);
        DB::table('clientes')->insert(['RAZON-SOCIAL' => 'ALFA SA', 'LOCALIDAD' => 1]);
        $this->actingAs($this->usuario('Administrador'));
    }

    private function assertBarra(string $html): void
    {
        $this->assertStringContainsString('css/print.css', $html);
        $this->assertStringContainsString('<div class="noprint">', $html);
        $this->assertMatchesRegularExpression('/<button class="btn" onclick="window.print\(\)">/', $html);
    }

    public function test_layout_generico_con_acciones_extra_y_cerrar(): void
    {
        $dir = sys_get_temp_dir() . '/vistas-prueba-' . getmypid();
        @mkdir($dir);
        file_put_contents("{$dir}/pagina.blade.php", <<<'B'
            @extends('layouts.print', ['titulo' => 'PRUEBA', 'volver' => '/volver'])
            @section('acciones')<a class="btn sec" href="/x.csv">Descargar CSV</a>@endsection
            @section('content') contenido @endsection
            B);
        View::addNamespace('prueba', $dir);
        $html = view('prueba::pagina')->render();

        $this->assertBarra($html);
        $this->assertStringContainsString('<a class="btn sec" href="/x.csv">Descargar CSV</a>', $html);
        $this->assertStringContainsString('<button class="btn sec" onclick="window.close()', $html);
    }

    public function test_informe_generico_tiene_descargar_csv_con_los_filtros(): void
    {
        $inf = new SobresClientes();
        $f = ['texto' => 'alfa', 'ciudad' => null];
        $html = view('informes.print', ['inf' => $inf, 'f' => $f, 'resultado' => $inf->resultado($f)])->render();

        $this->assertBarra($html);
        $this->assertStringContainsString(e(route('tab-sobres-clientes.csv', ['texto' => 'alfa'])), $html);
        $this->assertStringContainsString('ALFA SA', $html);
    }

    public function test_sobres(): void
    {
        $html = $this->get(route('tab-sobres-clientes.print'))->assertOk()->getContent();

        $this->assertMatchesRegularExpression('/<button class="btn" onclick="window.print\(\)">Imprimir<\/button>/', $html);
        $this->assertStringContainsString('css/print.css', $html);
        $this->assertStringContainsString('<span class="nota">1 sobres', $html);
    }

    public function test_listado_de_clientes(): void
    {
        $this->assertBarra($this->get(route('clientes.print'))->assertOk()->getContent());
    }
}
