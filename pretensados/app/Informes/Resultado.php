<?php

namespace App\Informes;

use Illuminate\Pagination\LengthAwarePaginator;
use Illuminate\Support\Carbon;
use Illuminate\Support\Collection;

/**
 * Resultado tabular de un informe.
 *   columnas  [clave => [label, tipo (texto|fecha|importe|cantidad|entero|decimal|porc|barra), total (bool)]]
 *   filas     colección de arrays/objetos con esas claves
 *   agrupar   clave por la que se agrupa (encabezado + subtotal por grupo)
 *   resumen   [label => valor] que se muestra arriba (totales generales, saldos, etc.)
 *   notas     textos al pie
 */
class Resultado
{
    public Collection $filas;

    /** Claves de las filas de la página que se muestra (null = todas: impresión y CSV). */
    public ?array $enPagina = null;

    public function __construct(
        public array $columnas,
        iterable $filas,
        public ?string $agrupar = null,
        public array $resumen = [],
        public array $notas = [],
        public ?\Closure $tituloGrupo = null,
        public bool $totalGeneral = true,
    ) {
        $this->filas = collect($filas)->map(fn ($f) => (array) $f)->values();
        foreach ($this->columnas as $k => $c) {
            $this->columnas[$k] = $c + ['tipo' => 'texto', 'total' => false, 'label' => $k];
        }
    }

    public function hayTotales(): bool
    {
        return collect($this->columnas)->contains(fn ($c) => $c['total']);
    }

    public function totales(?Collection $filas = null): array
    {
        $filas ??= $this->filas;
        $t = [];
        foreach ($this->columnas as $k => $c) {
            if ($c['total']) $t[$k] = $filas->sum(fn ($f) => (float) ($f[$k] ?? 0));
        }

        return $t;
    }

    /**
     * Pagina la pantalla: deja marcadas las filas de la página actual. Los grupos, subtotales,
     * barras y el total general se siguen calculando sobre todas las filas.
     */
    public function paginar(int $porPagina = 25): LengthAwarePaginator
    {
        $pagina = LengthAwarePaginator::resolveCurrentPage();
        $claves = $this->filas->keys()->forPage($pagina, $porPagina);
        $this->enPagina = array_flip($claves->all());

        return new LengthAwarePaginator($claves, $this->filas->count(), $porPagina, $pagina, ['path' => LengthAwarePaginator::resolveCurrentPath()]);
    }

    /** Filas de $filas que se ven en la página actual. */
    public function visibles(Collection $filas): Collection
    {
        return $this->enPagina === null ? $filas : $filas->filter(fn ($f, $i) => isset($this->enPagina[$i]));
    }

    /** ¿La página actual incluye la última fila? (ahí va el total general). */
    public function muestraFinal(): bool
    {
        return $this->enPagina === null || ($this->filas->isNotEmpty() && isset($this->enPagina[$this->filas->keys()->last()]));
    }

    /** [titulo => filas] respetando el orden de las filas. */
    public function grupos(): Collection
    {
        if (! $this->agrupar) return collect(['' => $this->filas]);

        return $this->filas->groupBy(fn ($f) => $this->tituloGrupo ? ($this->tituloGrupo)($f) : ($f[$this->agrupar] ?? ''), true);
    }

    /** Columnas visibles (la de agrupación va como encabezado). */
    public function columnasVisibles(): array
    {
        return array_filter($this->columnas, fn ($c, $k) => $k !== $this->agrupar && empty($c['oculta']), ARRAY_FILTER_USE_BOTH);
    }

    public static function formatear(mixed $v, string $tipo): string
    {
        if ($v === null || $v === '') return '';

        return match ($tipo) {
            'fecha'    => Carbon::parse($v)->format('d/m/Y'),
            'importe'  => number_format((float) $v, 2, ',', '.'),
            'decimal'  => rtrim(rtrim(number_format((float) $v, 3, ',', '.'), '0'), ','),
            'cantidad' => number_format((float) $v, (float) $v == (int) $v ? 0 : 2, ',', '.'),
            'entero'   => number_format((int) $v, 0, ',', '.'),
            'porc'     => number_format((float) $v, 2, ',', '.') . ' %',
            default    => (string) $v,
        };
    }

    public static function esNumerico(string $tipo): bool
    {
        return in_array($tipo, ['importe', 'decimal', 'cantidad', 'entero', 'porc'], true);
    }
}
