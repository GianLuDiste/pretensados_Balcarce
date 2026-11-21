<?php

namespace App\Services;

use App\Support\Formula;
use Illuminate\Support\Facades\DB;

/**
 * Cómputo de costos de artículos (Sistema Costos: frmComputo, frmPostes, frmAnclajes, ... frmHormElab).
 * Todos los formularios del VB tienen la misma estructura, cambia la familia:
 *   - tipo de artículo (ARTICULOS.IdTipo_Articulo) y las fórmulas de MATERIALES que usa (Formula_Costo_X / Formula_Pcio_X)
 *   - las dimensiones que se cargan (columnas: longitud, diámetros, trenzas...; accesorios: volumen y peso)
 * Cada artículo tiene dos cómputos: BASE y ÚLTIMO (sufijos _BASE / _ULT; insumos en ARTICULOS_INSUMOS y ARTICULOS_INSUMOS_ULT).
 * Totales (ARTICULOS_TOTALES): subtotal = Σ insumos; + % gastos generales, impuestos y amortización = subtotal 2;
 * + % imprevistos y beneficio = total; + flete = valor final.
 */
class ComputoCostos
{
    /** clave => [nombre, IdTipo_Articulo, sufijo de fórmula de cantidad, sufijo de fórmula de precio|null, columnas?, acceso, form VB] */
    public const FAMILIAS = [
        'columnas'     => ['Columnas', 1, '', null, true, 'cos-computo-columnas', 'frmComputo.frm'],
        'doble-t-9'    => ['Columnas Doble T-9', 21, 'DT9', null, true, 'cos-computo-columnas', 'frmDobleT9.frm'],
        'doble-t-10'   => ['Columnas Doble T-10', 21, 'DT10', null, true, 'cos-computo-columnas', 'frmDobleT10.frm'],
        'modulos'      => ['Módulos', 5, 'Modulos', null, false, 'cos-computo-columnas', 'frmModulos.frm'],
        'anclajes'     => ['Anclajes', 8, 'Anclajes', 'Anclajes', false, 'cos-computo', 'frmAnclajes.frm'],
        'barrales'     => ['Barrales', 10, 'Barrales', null, false, 'cos-computo', 'frmBarrales.frm'],
        'bases'        => ['Bases', 9, 'Bases', 'Bases', false, 'cos-computo', 'frmBases.frm'],
        'cenefas'      => ['Placas y cenefas', 2, 'Cenefas', 'Cenefas', false, 'cos-computo', 'frmCenefas.frm'],
        'crucetas'     => ['Crucetas de retención', 3, 'CrucRet', 'CrucRet', false, 'cos-computo', 'frmCrucRet.frm'],
        'dados'        => ['Dados', 11, 'Dados', 'Dados', false, 'cos-computo', 'frmDados.frm'],
        'lajas'        => ['Lajas', 12, 'Lajas', 'Lajas', false, 'cos-computo', 'frmLajas.frm'],
        'mensulas'     => ['Ménsulas', 4, 'Mensulas', 'Mensulas', false, 'cos-computo', 'frmMensulas.frm'],
        'mojones'      => ['Mojones', 13, 'Mojones', 'Mojones', false, 'cos-computo', 'frmMojones.frm'],
        'perfiles'     => ['Perfiles', 16, 'Perfil', 'Perfil', false, 'cos-computo', 'frmPerfiles.frm'],
        'pilares'      => ['Pilares', 15, 'Pilares', 'Pilares', false, 'cos-computo', 'frmPilares.frm'],
        'plataformas'  => ['Plataformas', 17, 'Plataf', 'Plataf', false, 'cos-computo', 'frmPlataf.frm'],
        'postes'       => ['Postes', 14, 'Postes', 'Postes', false, 'cos-computo', 'frmPostes.frm'],
        'tapas'        => ['Tapas de módulos', 6, 'TapaMod', 'TapaMod', false, 'cos-computo', 'frmTapaMod.frm'],
        'vigas'        => ['Vigas', 18, 'Vigas', 'Vigas', false, 'cos-computo', 'frmVigas.frm'],
        'vigas-puente' => ['Vigas puente', 19, 'VigasPte', 'VigasPte', false, 'cos-computo', 'frmVigasPte.frm'],
        'vinculos'     => ['Vínculos', 7, 'Vinculos', 'Vinculos', false, 'cos-computo-vinculos', 'frmVinculos.frm'],
        'hormigon'     => ['Hormigón elaborado', 20, 'Hormigon', 'Hormigon', false, 'cos-computo-hormigon', 'frmHormElab.frm'],
    ];

    /** Dimensiones de ARTICULOS_DIMENSIONES (sin sufijo) y su etiqueta. Las de accesorios son solo VOL_HORMIGON, PESO y FACTOR_PESO. */
    public const DIMENSIONES_COLUMNA = [
        'LONGITUD' => 'Longitud', 'ROTURA' => 'Rotura', 'DIAMETRO_CIMA' => 'Diámetro cima', 'FACTOR_DIAM' => 'Factor diámetro',
        'DIAMETRO_BASE' => 'Diámetro base', 'VOL_HORMIGON' => 'Volumen hormigón', 'FACTOR_PESO' => 'Factor peso', 'PESO' => 'Peso',
        'TRENZAS' => 'Trenzas', 'BLOQUETES' => 'Bloquetes', 'KGS_ESPIRAL' => 'Kgs. espiral',
    ];
    public const DIMENSIONES_ACCESORIO = ['VOL_HORMIGON' => 'Volumen hormigón', 'FACTOR_PESO' => 'Factor peso', 'PESO' => 'Peso'];

    public const PORCENTAJES = ['GGRALES_XUNI_PORC' => '% Gastos generales', 'IMPUESTOS_PORC' => '% Impuestos', 'AMORT_XUNI_PORC' => '% Amortización',
        'IMPREVISTOS_PORC' => '% Imprevistos', 'BENEFICIO_PORC' => '% Beneficio'];

    public static function familia(string $clave): array
    {
        $f = self::FAMILIAS[$clave] ?? abort(404);

        return ['clave' => $clave, 'nombre' => $f[0], 'tipo' => $f[1], 'f_cant' => 'Formula_Costo' . ($f[2] ? '_' . $f[2] : ''),
            'f_pcio' => $f[3] ? 'Formula_Pcio_' . $f[3] : null, 'columna' => $f[4], 'acceso' => $f[5], 'vb' => $f[6],
            'dims' => $f[4] ? self::DIMENSIONES_COLUMNA : self::DIMENSIONES_ACCESORIO];
    }

    /** Datos guardados de un artículo: ['base' => [...], 'ult' => [...], 'cp' => n]. */
    public static function cargar(array $fam, int $art): array
    {
        $dim = DB::table('articulos_dimensiones')->where('ARTICULO', $art)->first();
        $tot = DB::table('articulos_totales')->where('ARTICULO', $art)->first();
        $cp = (float) ($tot->CANTIDAD_PRODUCIDA ?? 1) ?: 1;
        $res = ['cp' => $cp];
        foreach (['base' => ['_BASE', 'articulos_insumos'], 'ult' => ['_ULT', 'articulos_insumos_ult']] as $k => [$suf, $tabla]) {
            $dims = [];
            foreach (array_keys($fam['dims']) as $d) {
                $dims[$d] = $dim ? (float) ($dim->{$d . $suf} ?? 0) : 0;
            }
            $insumos = DB::table("{$tabla} as i")->leftJoin('materiales as m', 'm.CODIGO', '=', 'i.MATERIAL')
                ->where('i.ARTICULO', $art)->get(['i.*', 'm.DESCRIPCION'])
                ->map(fn ($i) => ['material' => (int) $i->MATERIAL, 'descripcion' => $i->DESCRIPCION, 'cant_fe' => (float) $i->CANT_FE,
                    'metros_fe' => (float) $i->METROS_FE, 'cantidad' => (float) $i->CANTIDAD, 'unidad' => $i->IDUNIDAD,
                    'pcio_unit' => (float) $i->PCIO_UNIT, 'suma_peso' => $i->SUMA_PESO === 'S', 'es_mo' => $i->ES_MOBRA === 'S'])->all();
            $porc = [];
            foreach (array_keys(self::PORCENTAJES) as $p) {
                $porc[$p] = (float) ($tot->{$p . $suf} ?? 0);
            }
            $res[$k] = ['dims' => $dims, 'insumos' => $insumos, 'porc' => $porc, 'flete' => (float) ($tot->{'FLETE' . $suf} ?? 0)];
        }

        return $res;
    }

    /** Total de cada insumo: fórmula de precio de la familia o cantidad × precio (TraerInsumos del VB, con CANTIDAD_PRODUCIDA = $cp). */
    public static function calcular(array $fam, array $c, float $cp = 1): array
    {
        $formulas = self::formulas($fam, array_column($c['insumos'], 'material'));
        $sub = 0;
        $pesoInsumos = 0;
        foreach ($c['insumos'] as &$i) {
            $fp = $fam['f_pcio'] ? ($formulas[$i['material']]['pcio'] ?? null) : null;
            $v = $fp ? Formula::evaluar($fp, self::variables($c['dims'], $i, $cp) + ['CANTIDAD' => $i['cantidad'], 'PCIO_UNITARIO' => $i['pcio_unit']]) : null;
            $i['total'] = round($v ?? $i['cantidad'] * $i['pcio_unit'], 3);
            $i['f_cant'] = $formulas[$i['material']]['cant'] ?? null;
            $i['f_pcio'] = $fp;
            $sub += $i['total'];
            if ($i['suma_peso']) $pesoInsumos += $i['cantidad'];
        }
        unset($i);

        // Peso: columnas = volumen × factor; accesorios = además suman los insumos marcados "suma peso" (CalcularPeso)
        $c['dims']['PESO'] = round(($c['dims']['VOL_HORMIGON'] ?? 0) * ($c['dims']['FACTOR_PESO'] ?? 0) + ($fam['columna'] ? 0 : $pesoInsumos), 3);
        if ($fam['columna']) {   // Text1_Change: diámetro base = longitud × factor diámetro + diámetro cima
            $c['dims']['DIAMETRO_BASE'] = round(($c['dims']['LONGITUD'] ?? 0) * ($c['dims']['FACTOR_DIAM'] ?? 0) + ($c['dims']['DIAMETRO_CIMA'] ?? 0), 3);
        }

        $p = $c['porc'];
        $t = ['SUBTOTAL1' => round($sub, 3)];
        $t['GTOS_GRALES_XUNI'] = round($sub * $p['GGRALES_XUNI_PORC'] / 100, 3);
        $t['IMPUESTOS'] = round($sub * $p['IMPUESTOS_PORC'] / 100, 3);
        $t['AMORT_XUNI'] = round($sub * $p['AMORT_XUNI_PORC'] / 100, 3);
        $t['SUBTOTAL2'] = round($sub + $t['GTOS_GRALES_XUNI'] + $t['IMPUESTOS'] + $t['AMORT_XUNI'], 3);
        $t['IMPREVISTOS'] = round($t['SUBTOTAL2'] * $p['IMPREVISTOS_PORC'] / 100, 3);
        $t['BENEFICIO'] = round($t['SUBTOTAL2'] * $p['BENEFICIO_PORC'] / 100, 3);
        $t['TOTAL'] = round($t['SUBTOTAL2'] + $t['IMPREVISTOS'] + $t['BENEFICIO'], 3);
        $t['FLETE'] = round($c['flete'], 3);
        $t['VALOR_FINAL'] = round($t['TOTAL'] + $t['FLETE'], 3);
        $c['totales'] = $t;

        return $c;
    }

    /**
     * cmdRecalc_Click: aplica la fórmula de cantidad de cada material con las dimensiones y la cantidad producida.
     * Si $actualizarPrecios, toma además el precio de costo actual de cada material (MATERIALES.Pcio_Costo).
     */
    public static function recalcular(array $fam, array $c, float $cp, bool $actualizarPrecios = false): array
    {
        $formulas = self::formulas($fam, array_column($c['insumos'], 'material'));
        $precios = $actualizarPrecios ? DB::table('materiales')->pluck('Pcio_Costo', 'CODIGO') : collect();
        foreach ($c['insumos'] as &$i) {
            if ($actualizarPrecios && ! $i['es_mo'] && isset($precios[$i['material']])) {
                $i['pcio_unit'] = (float) $precios[$i['material']];
            }
            $fc = $formulas[$i['material']]['cant'] ?? null;
            if ($fc) {
                $vars = self::variables($c['dims'], $i, $cp);
                $vars['CANTIDAD'] = $i['cant_fe'] ?: $i['cantidad'];
                $v = Formula::evaluar($fc, $vars);
                if ($v !== null) $i['cantidad'] = round($v, 3);
            }
        }
        unset($i);

        return self::calcular($fam, $c, $cp);
    }

    /** Graba dimensiones, insumos (base y último) y totales (Guardar / GuardarInsumos / GuardarTotales del VB). */
    public static function guardar(array $fam, int $art, array $datos, float $cp): void
    {
        $dim = ['ARTICULO' => $art];
        $tot = ['ARTICULO' => $art, 'CANTIDAD_PRODUCIDA' => (int) round($cp)];
        foreach (['base' => ['_BASE', 'articulos_insumos'], 'ult' => ['_ULT', 'articulos_insumos_ult']] as $k => [$suf, $tabla]) {
            $c = $datos[$k];
            foreach ($c['dims'] as $d => $v) $dim[$d . $suf] = $v;
            foreach ($c['totales'] as $t => $v) $tot[$t . $suf] = $v;
            foreach ($c['porc'] as $p => $v) $tot[$p . $suf] = $v;
            $filas = array_map(fn ($i) => ['ARTICULO' => $art, 'MATERIAL' => $i['material'], 'CANT_FE' => (int) $i['cant_fe'],
                'METROS_FE' => $i['metros_fe'], 'CANTIDAD' => $i['cantidad'], 'IDUNIDAD' => $i['unidad'], 'PCIO_UNIT' => $i['pcio_unit'],
                'PCIO_TOTAL' => $i['total'], 'SUMA_PESO' => $i['suma_peso'] ? 'S' : 'N', 'ES_MOBRA' => $i['es_mo'] ? 'S' : 'N'], $c['insumos']);
            DB::table($tabla)->where('ARTICULO', $art)->delete();
            if ($filas) DB::table($tabla)->insert($filas);
        }
        DB::table('articulos_dimensiones')->updateOrInsert(['ARTICULO' => $art], $dim);
        DB::table('articulos_totales')->updateOrInsert(['ARTICULO' => $art], $tot);
    }

    private static function variables(array $dims, array $i, float $cp): array
    {
        return ['CANTIDAD_PRODUCIDA' => $cp, 'METROS' => $i['metros_fe'], 'VOLUMEN_HORMIGON' => $dims['VOL_HORMIGON'] ?? 0,
            'LONGITUD' => $dims['LONGITUD'] ?? 0, 'DIAMETRO_BASE' => $dims['DIAMETRO_BASE'] ?? 0, 'TRENZAS' => $dims['TRENZAS'] ?? 0,
            'KGS_ESPIRAL' => $dims['KGS_ESPIRAL'] ?? 0, 'BLOQUETES' => $dims['BLOQUETES'] ?? 0];
    }

    /** [material => ['cant' => fórmula de cantidad, 'pcio' => fórmula de precio]] para la familia. */
    private static function formulas(array $fam, array $materiales): array
    {
        if (! $materiales) return [];
        $cols = array_filter([$fam['f_cant'], $fam['f_pcio']]);

        return DB::table('materiales')->whereIn('CODIGO', array_unique($materiales))->get(array_merge(['CODIGO'], $cols))
            ->mapWithKeys(fn ($m) => [$m->CODIGO => ['cant' => $m->{$fam['f_cant']} ?: null, 'pcio' => $fam['f_pcio'] ? ($m->{$fam['f_pcio']} ?: null) : null]])
            ->all();
    }
}
