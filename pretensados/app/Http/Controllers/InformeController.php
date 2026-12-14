<?php

namespace App\Http\Controllers;

use App\Informes\Informe;
use App\Informes\Registro;
use App\Informes\Resultado;
use Illuminate\Http\Request;

/** Pantalla, impresión y exportación de los informes (ver App\Informes\Informe). */
class InformeController extends Controller
{
    public function show(Request $r, string $informe)
    {
        $inf = Registro::crear($informe);
        $ver = $r->has('ver') || $inf->automatico;
        $f = $r->has('ver') ? $this->filtros($r, $inf) : $inf->defectos() + array_fill_keys(array_keys($inf->filtros()), null);

        $resultado = $ver ? $inf->resultado($f) : null;

        return view($inf->vista ?? 'informes.show', [
            'inf'       => $inf,
            'f'         => $f,
            'resultado' => $resultado,
            'paginas'   => $resultado?->paginar(25)->withQueryString(),   // solo la pantalla; impresión y CSV van completos
        ]);
    }

    public function imprimir(Request $r, string $informe)
    {
        $inf = Registro::crear($informe);
        $f = $this->filtros($r, $inf);

        return view($inf->vistaImpresion ?? 'informes.print', [
            'inf'       => $inf,
            'f'         => $f,
            'resultado' => $inf->resultado($f),
        ]);
    }

    /** Exportación a CSV (Excel en español: separador ";" y coma decimal). */
    public function csv(Request $r, string $informe)
    {
        $inf = Registro::crear($informe);
        $f = $this->filtros($r, $inf);
        $res = $inf->resultado($f);
        $cols = $res->columnas;

        return response()->streamDownload(function () use ($res, $cols) {
            $out = fopen('php://output', 'w');
            fwrite($out, "\xEF\xBB\xBF");
            fputcsv($out, array_column($cols, 'label'), ';');
            foreach ($res->filas as $fila) {
                fputcsv($out, array_map(fn ($k) => $this->valorCsv($fila[$k] ?? null, $cols[$k]['tipo']), array_keys($cols)), ';');
            }
            fclose($out);
        }, str($inf->titulo)->slug() . '-' . now()->format('Ymd') . '.csv', ['Content-Type' => 'text/csv; charset=UTF-8']);
    }

    private function valorCsv(mixed $v, string $tipo): string
    {
        if ($v === null) return '';
        if (Resultado::esNumerico($tipo)) return str_replace('.', ',', (string) round((float) $v, 4));

        return Resultado::formatear($v, $tipo);
    }

    private function filtros(Request $r, Informe $inf): array
    {
        $datos = $r->validate($inf->reglas(), [], collect($inf->filtros())->map(fn ($d) => mb_strtolower($d['label']))->all());
        foreach ($inf->filtros() as $k => $d) {
            if ($d['tipo'] === 'check') $datos[$k] = $r->boolean($k);
            $datos[$k] ??= null;
        }

        return $datos;
    }
}
