<?php

namespace App\Informes;

use Illuminate\Support\Carbon;
use Illuminate\Support\Collection;
use Illuminate\Support\Facades\DB;
use Illuminate\Validation\Rule;

/**
 * Base de los informes (reemplazan los formularios Inf*.frm + reportes Crystal del VB).
 *
 * Cada informe define:
 *   filtros()   [clave => [tipo, label, requerido, defecto, opciones, ...]]
 *               tipos: fecha | mes (AAAA-MM) | texto | entero | select | radio | check
 *   resultado() Resultado con columnas, filas, agrupación y totales
 * La pantalla (informes.show), la impresión (informes.print) y el CSV son genéricos.
 * Un informe puede usar vistas propias sobrescribiendo $vista / $vistaImpresion.
 */
abstract class Informe
{
    /** Código de acceso (App\Support\Catalogo). */
    public string $codigo;
    public string $titulo;
    /** Formulario(s) del VB que reemplaza. */
    public string $vb = '';
    /** Texto de ayuda bajo el título. */
    public ?string $ayuda = null;
    /** true = se muestra el resultado al entrar, sin apretar "Ver" (informes livianos). */
    public bool $automatico = false;
    public bool $vertical = false;
    public ?string $vista = null;
    public ?string $vistaImpresion = null;

    abstract public function filtros(): array;

    abstract public function resultado(array $f): Resultado;

    /** Validación genérica según el tipo de cada filtro. */
    public function reglas(): array
    {
        $r = [];
        foreach ($this->filtros() as $k => $d) {
            $base = ! empty($d['requerido']) ? ['required'] : ['nullable'];
            $r[$k] = array_merge($base, match ($d['tipo']) {
                'fecha'  => ['date'],
                'mes'    => ['date_format:Y-m'],
                'entero' => ['integer'],
                'check'  => [],
                'select', 'radio' => isset($d['opciones']) && is_array($d['opciones']) ? [Rule::in(array_map('strval', array_keys($d['opciones'])))] : [],
                default  => ['string', 'max:100'],
            });
        }

        return $r;
    }

    /** Valores iniciales de los filtros. */
    public function defectos(): array
    {
        return collect($this->filtros())->map(fn ($d) => is_callable($d['defecto'] ?? null) ? $d['defecto']() : ($d['defecto'] ?? null))->all();
    }

    /** Descripción de los filtros aplicados (para el encabezado de la impresión). */
    public function descripcionFiltros(array $f): string
    {
        $partes = [];
        foreach ($this->filtros() as $k => $d) {
            $v = $f[$k] ?? null;
            if ($v === null || $v === '' || ($d['tipo'] === 'check' && ! $v)) continue;
            $txt = match ($d['tipo']) {
                'fecha'  => Carbon::parse($v)->format('d/m/Y'),
                'mes'    => Carbon::createFromFormat('Y-m', $v)->translatedFormat('F Y'),
                'check'  => 'Sí',
                'select', 'radio' => $this->opciones($k)[$v] ?? $v,
                default  => $v,
            };
            $partes[] = "{$d['label']}: {$txt}";
        }

        return implode(' · ', $partes);
    }

    /** Opciones de un filtro select/radio (array o closure que devuelve array). */
    public function opciones(string $clave): array
    {
        $o = $this->filtros()[$clave]['opciones'] ?? [];

        return is_callable($o) ? $o() : $o;
    }

    // ---------------- Ayudas para las subclases ----------------

    /** Primer y último día de un mes AAAA-MM. */
    protected static function rangoMes(string $mes): array
    {
        $d = Carbon::createFromFormat('Y-m-d', $mes . '-01')->startOfDay();

        return [$d->toDateString(), $d->copy()->endOfMonth()->toDateString()];
    }

    protected static function clientes(): \Closure
    {
        return fn () => DB::table('clientes')->orderBy('RAZON-SOCIAL')->pluck('RAZON-SOCIAL', 'CODIGO')->all();
    }

    protected static function proveedores(): \Closure
    {
        return fn () => DB::table('proveedores')->orderBy('RAZON-SOCIAL')->pluck('RAZON-SOCIAL', 'CODIGO')->all();
    }

    protected static function articulos(): \Closure
    {
        return fn () => DB::table('articulos')->orderBy('IDENTIFICACION')
            ->selectRaw("CODIGO, CONCAT(IDENTIFICACION, ' - ', COALESCE(DESCRIPCION, '')) AS t")->pluck('t', 'CODIGO')->all();
    }

    protected static function materiales(): \Closure
    {
        return fn () => DB::table('materiales')->orderBy('DESCRIPCION')->pluck('DESCRIPCION', 'CODIGO')->all();
    }

    protected static function empleados(bool $soloActivos = false): \Closure
    {
        return fn () => DB::table('empleados')->when($soloActivos, fn ($q) => $q->where(fn ($w) => $w->whereNull('BAJA')->orWhere('BAJA', '!=', 'S')))
            ->orderBy('DESCRIPCION')->pluck('DESCRIPCION', 'CODIGO')->all();
    }

    protected static function desdeMesActual(): array
    {
        return [
            'desde' => ['tipo' => 'fecha', 'label' => 'Desde fecha', 'requerido' => true, 'defecto' => fn () => now()->startOfMonth()->toDateString()],
            'hasta' => ['tipo' => 'fecha', 'label' => 'Hasta fecha', 'requerido' => true, 'defecto' => fn () => now()->toDateString()],
        ];
    }

    protected static function mesActual(string $label = 'Mes'): array
    {
        return ['mes' => ['tipo' => 'mes', 'label' => $label, 'requerido' => true, 'defecto' => fn () => now()->format('Y-m')]];
    }

    /** Rango desde/hasta ordenado (si vienen invertidas se acomodan). */
    protected static function rango(array $f): array
    {
        $d = $f['desde'] ?? null;
        $h = $f['hasta'] ?? null;
        if ($d && $h && $d > $h) [$d, $h] = [$h, $d];

        return [$d, $h];
    }

    protected static function col(Collection|array $filas): Collection
    {
        return $filas instanceof Collection ? $filas : collect($filas);
    }
}
