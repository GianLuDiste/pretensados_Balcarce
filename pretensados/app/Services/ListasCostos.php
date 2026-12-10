<?php

namespace App\Services;

use Illuminate\Support\Carbon;
use Illuminate\Support\Facades\DB;

/**
 * Listas de costos de artículos (COSTOS + COSTOS ITEMS, de LCostos.frm).
 *
 * Reglas de la pantalla de Artículos (que absorbió a Listas de costos):
 *   - Vigente: la lista con ACTIVA = 'S'. Su costo es "el costo" del artículo (ARTICULOS.COSTO es una copia).
 *   - En preparación: listas no activas creadas DESPUÉS de la vigente (código mayor). Se revisan y se activan.
 *   - Históricas: el resto (no activas y anteriores a la vigente). Solo se consultan.
 */
class ListasCostos
{
    private const MESES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO', 'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE'];

    public static function vigente(): ?object
    {
        return DB::table('costos')->where('ACTIVA', 'S')->orderByDesc('CODIGO')->first();
    }

    /** Listas en preparación, la más nueva primero. */
    public static function enPreparacion(): \Illuminate\Support\Collection
    {
        $vig = self::vigente();

        return DB::table('costos')->where(fn ($q) => $q->where('ACTIVA', '!=', 'S')->orWhereNull('ACTIVA'))
            ->when($vig, fn ($q) => $q->where('CODIGO', '>', $vig->CODIGO))
            ->orderByDesc('CODIGO')->get();
    }

    /** vigente | preparacion | historica */
    public static function estado(object $lista): string
    {
        if ($lista->ACTIVA === 'S') return 'vigente';
        $vig = self::vigente();

        return ! $vig || $lista->CODIGO > $vig->CODIGO ? 'preparacion' : 'historica';
    }

    /** [artículo => costo] de una lista. */
    public static function costos(int $lista, ?array $articulos = null): array
    {
        return DB::table('costos items')->where('LISTA', $lista)
            ->when($articulos !== null, fn ($q) => $q->whereIn('ARTICULO', $articulos ?: [0]))
            ->pluck('COSTO', 'ARTICULO')->map(fn ($c) => (float) $c)->all();
    }

    /** Graba el costo de un artículo en la lista vigente (y su copia en ARTICULOS). Sin lista vigente no hace nada. */
    public static function grabarCostoVigente(int $articulo, float $costo): bool
    {
        $vig = self::vigente();
        if (! $vig) return false;

        // COSTOS ITEMS no tiene clave: se reemplaza el renglón (un UPDATE sin cambios informa 0 filas en MySQL)
        DB::table('costos items')->where('LISTA', $vig->CODIGO)->where('ARTICULO', $articulo)->delete();
        DB::table('costos items')->insert(['LISTA' => $vig->CODIGO, 'ARTICULO' => $articulo, 'COSTO' => $costo]);
        DB::table('articulos')->where('CODIGO', $articulo)->update(['COSTO' => $costo, 'LISTA-ACT' => $vig->CODIGO]);

        return true;
    }

    /** Crea una lista no activa con esos costos (uno por artículo; los que falten quedan en 0). */
    public static function crear(string $nombre, array $costos): int
    {
        DB::table('contador lcostos')->increment('ULTIMO');
        $cod = (int) DB::table('contador lcostos')->value('ULTIMO');
        DB::table('costos')->insert(['CODIGO' => $cod, 'DESCRIPCION' => $nombre, 'FECHA' => now()->toDateString(), 'ACTIVA' => 'N']);
        self::reemplazarItems($cod, DB::table('articulos')->pluck('CODIGO')->mapWithKeys(fn ($a) => [$a => (float) ($costos[$a] ?? 0)])->all());

        return $cod;
    }

    /** Reemplaza todos los renglones de la lista. */
    public static function reemplazarItems(int $lista, array $costos): void
    {
        DB::table('costos items')->where('LISTA', $lista)->delete();
        foreach (array_chunk($costos, 200, true) as $parte) {
            $filas = [];
            foreach ($parte as $art => $c) {
                $filas[] = ['LISTA' => $lista, 'ARTICULO' => (int) $art, 'COSTO' => round((float) $c, 3)];
            }
            DB::table('costos items')->insert($filas);
        }
    }

    /** La lista pasa a ser la vigente: sus costos se copian a cada artículo (Grabo de LCostos.frm con "Activa"). */
    public static function activar(int $lista): void
    {
        DB::table('costos')->where('CODIGO', '!=', $lista)->update(['ACTIVA' => 'N']);
        DB::table('costos')->where('CODIGO', $lista)->update(['ACTIVA' => 'S']);
        foreach (self::costos($lista) as $art => $c) {
            DB::table('articulos')->where('CODIGO', $art)->update(['COSTO' => $c, 'LISTA-ACT' => $lista]);
        }
    }

    /** "2026 DICIEMBRE 001", "2026 DICIEMBRE 002"… (la numeración que usan en las listas reales). */
    public static function nombreSugerido(?Carbon $fecha = null): string
    {
        $fecha ??= now();
        $prefijo = $fecha->year . ' ' . self::MESES[$fecha->month - 1] . ' ';
        $n = DB::table('costos')->where('DESCRIPCION', 'like', $prefijo . '%')->count() + 1;
        do {
            $nombre = $prefijo . str_pad((string) $n++, 3, '0', STR_PAD_LEFT);
        } while (DB::table('costos')->where('DESCRIPCION', $nombre)->exists());

        return $nombre;
    }
}
