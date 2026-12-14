<?php

namespace App\Http\Controllers;

use App\Support\TablasSimples;
use Illuminate\Database\Query\Builder;
use Illuminate\Http\Request;
use Illuminate\Support\Facades\DB;
use Illuminate\Validation\Rule;

/**
 * ABM genérico de las tablas simples del VB (Ciudad.frm, Provinc.frm, iva.frm, carteras.frm, Proveed.frm, ...).
 * Cada ruta recibe el código de acceso en el parámetro por defecto "tabla" (ver routes/web.php).
 * Reemplaza: Combo1 + BCombo (búsqueda), TraigoDatos, ValidoDatos + Text1_KeyPress ("Ya existe !"), Grabo, borrado y cmdPrint.
 */
class TablaController extends Controller
{
    public function index(Request $r, string $tabla)
    {
        $def = TablasSimples::get($tabla);
        $r->session()->put("filtros.{$tabla}", $r->except(['sel', 'nuevo']));

        if (self::esFicha($def)) {
            return $this->indiceFicha($r, $def);
        }

        return view('tablas.index', [
            'def'    => $def,
            'filas'  => $this->consulta($def, $r)->paginate(25)->withQueryString(),
            'textos' => $this->textosOpciones($def),
        ]);
    }

    public function imprimir(Request $r, string $tabla)
    {
        $def = TablasSimples::get($tabla);

        return view('tablas.print', [
            'def'    => $def,
            'filas'  => $this->consulta($def, $r)->get(),
            'textos' => $this->textosOpciones($def),
        ]);
    }

    public function create(string $tabla)
    {
        $def = TablasSimples::get($tabla);
        if (self::esFicha($def)) {
            return $this->irAFicha($tabla, ['nuevo' => 1]);
        }
        $fila = (object) collect($def['campos'])->map(fn ($c) => $c['defecto'] ?? null)->all();

        return view('tablas.form', $this->datosVista($def, $fila, false));
    }

    public function store(Request $r, string $tabla)
    {
        $def = TablasSimples::get($tabla);
        $datos = $this->validar($r, $def, null);

        $datos = array_merge($datos, $def['fijos_alta'] ?? []);

        $id = DB::transaction(function () use ($def, $datos) {
            if (isset($def['contador'])) {
                // Numeración por tabla contador, como el VB (Contador("Ultimo") + 1)
                [$tc, $cc] = $def['contador'];
                DB::table($tc)->increment($cc);
                $datos[$def['pk']] = (int) DB::table($tc)->value($cc);
                DB::table($def['tabla'])->insert($datos);
                return $datos[$def['pk']];
            }
            if ($def['pk_manual']) {
                DB::table($def['tabla'])->insert($datos);
                return $datos[$def['pk']];
            }
            return DB::table($def['tabla'])->insertGetId($datos, $def['pk']);
        });
        $this->grabarDetalle($r, $def, $id);

        return redirect()->route("{$tabla}.edit", $id)->with('ok', ucfirst($def['singular']) . " {$id} {$def['txt']['creado']}.");
    }

    public function edit(string $id, string $tabla)
    {
        $def = TablasSimples::get($tabla);
        $fila = $this->buscar($def, $id);
        if (self::esFicha($def)) {
            return $this->irAFicha($tabla, ['sel' => $fila->{$def['pk']}]);
        }

        return view('tablas.form', $this->datosVista($def, $fila, true));
    }

    public function update(Request $r, string $id, string $tabla)
    {
        $def = TablasSimples::get($tabla);
        $fila = $this->buscar($def, $id);
        if (! $this->esEditable($def, $fila)) {
            return back()->withErrors(['fila' => $def['aviso_no_editable'] ?? 'Este registro no se puede modificar.']);
        }
        $datos = $this->validar($r, $def, $id);

        DB::transaction(fn () => DB::table($def['tabla'])->where($def['pk'], $id)->update($datos));
        $this->grabarDetalle($r, $def, $id);

        return redirect()->route("{$tabla}.edit", $id)->with('ok', ucfirst($def['singular']) . " {$id} {$def['txt']['actualizado']}.");
    }

    public function destroy(string $id, string $tabla)
    {
        $def = TablasSimples::get($tabla);
        $fila = $this->buscar($def, $id);
        if (! $this->esEditable($def, $fila)) {
            return back()->withErrors(['fila' => $def['aviso_no_editable'] ?? 'Este registro no se puede eliminar.']);
        }
        foreach ($def['referencias'] ?? [] as $t => $col) {
            if (DB::table($t)->where($col, $id)->exists()) {
                return back()->withErrors(['fila' => "No puede eliminarse: está en uso en {$t}."]);
            }
        }

        DB::table($def['tabla'])->where($def['pk'], $id)->delete();
        if (isset($def['detalle'])) {
            DB::table($def['detalle']['tabla'])->where($def['detalle']['fk'], $id)->delete();
        }

        return redirect(self::urlConsulta($tabla))->with('ok', ucfirst($def['singular']) . " {$id} {$def['txt']['eliminado']}.");
    }

    /** Renglones de detalle (ej.: hijos del empleado): se reemplazan completos. Se validan antes de borrar (MyISAM). */
    private function grabarDetalle(Request $r, array $def, string|int $id): void
    {
        if (! isset($def['detalle'])) return;
        $det = $def['detalle'];
        $filas = [];
        foreach ($r->input('detalle', []) as $fila) {
            if (! is_array($fila) || collect($fila)->filter(fn ($v) => $v !== null && $v !== '')->isEmpty()) continue;
            $f = [$det['fk'] => $id];
            foreach ($det['campos'] as $col => $c) {
                $v = $fila[$this->nombreCampo($col)] ?? null;
                $f[$col] = ($v === '' ? null : (($c['mayus'] ?? true) && is_string($v) ? mb_strtoupper(trim($v)) : $v));
            }
            $filas[] = $f;
        }
        DB::table($det['tabla'])->where($det['fk'], $id)->delete();
        if ($filas) DB::table($det['tabla'])->insert($filas);
    }

    public static function urlConsulta(string $tabla): string
    {
        return route("{$tabla}.index", session("filtros.{$tabla}", []));
    }

    // ------------------------- Vista lista + ficha -------------------------

    public static function esFicha(array $def): bool
    {
        return ($def['vista'] ?? null) === 'ficha';
    }

    /** Las tablas con ficha no tienen pantalla de edición propia: /nuevo y /{id} abren la ficha en la lista (con sus filtros). */
    private function irAFicha(string $tabla, array $param)
    {
        session()->reflash();   // conserva el "creado / actualizado" del store / update que redirigió acá

        return redirect()->route("{$tabla}.index", array_merge(session("filtros.{$tabla}", []), $param));
    }

    private function indiceFicha(Request $r, array $def)
    {
        $filas = $this->consulta($def, $r)->paginate(25)->withQueryString();
        $modifica = $r->user()->puedeModificar($def['codigo']);

        $sel = $r->filled('sel') ? DB::table($def['tabla'])->where($def['pk'], $r->query('sel'))->first() : null;
        $nuevo = ! $sel && $r->boolean('nuevo') && $modifica && ($def['alta'] ?? true);
        $fila = $sel ?? (object) collect($def['campos'])->map(fn ($c) => $c['defecto'] ?? null)->all();

        return view('tablas.ficha', $this->datosVista($def, $fila, (bool) $sel) + [
            'filas'    => $filas,
            'textos'   => $this->textosOpciones($def),
            'usos'     => $this->usos($def, $filas->pluck($def['pk'])->all()),
            'usoSel'   => $sel ? $this->usosDe($def, $sel->{$def['pk']}) : [],
            'abierta'  => $sel || $nuevo,
            'modifica' => $modifica,
        ]);
    }

    /** [id => cantidad de registros que lo usan] sumando todas las referencias de la tabla. */
    private function usos(array $def, array $ids): array
    {
        $usos = [];
        if (! $ids) return $usos;
        foreach ($def['referencias'] ?? [] as $t => $col) {
            $conteo = DB::table($t)->whereIn($col, $ids)->groupBy($col)
                ->select($col . ' as id')->selectRaw('count(*) as n')->pluck('n', 'id');
            foreach ($conteo as $id => $n) {
                $usos[$id] = ($usos[$id] ?? 0) + $n;
            }
        }

        return $usos;
    }

    /** [tabla => cantidad] de los registros que usan la fila elegida (solo las tablas donde se usa). */
    private function usosDe(array $def, string|int $id): array
    {
        return collect($def['referencias'] ?? [])
            ->map(fn ($col, $t) => DB::table($t)->where($col, $id)->count())
            ->filter()
            ->all();
    }

    // ------------------------------------------------------------------

    private function consulta(array $def, Request $r): Builder
    {
        $q = DB::table($def['tabla']);
        foreach ($def['filtros'] ?? [] as $col) {
            $v = (string) $r->query(strtolower($col));
            if ($v === '') continue;
            $op = $def['campos'][$col]['opciones'];
            if ($v === 'sin') {
                // sin valor o con un valor que no existe en la tabla de opciones (en el VB quedó 0)
                $q->where(fn ($w) => $w->whereNull($col)->orWhereNotIn($col, isset($op['tabla']) ? DB::table($op['tabla'])->select($op['valor']) : array_keys($op)));
            } else {
                $q->where($col, $v);
            }
        }

        return $q
            ->when($r->filled('q'), function ($q) use ($def, $r) {
                $t = '%' . $r->q . '%';
                $q->where(function ($w) use ($def, $t, $r) {
                    foreach ($def['buscar'] as $col) {
                        $w->orWhere($col, 'like', $t);
                    }
                    if (! $def['pk_manual'] && ctype_digit($r->q)) {
                        $w->orWhere($def['pk'], (int) $r->q);
                    }
                });
            })
            ->orderBy($def['orden']);
    }

    private function buscar(array $def, string $id): object
    {
        return DB::table($def['tabla'])->where($def['pk'], $id)->first() ?? abort(404);
    }

    private function esEditable(array $def, object $fila): bool
    {
        return ! isset($def['editable']) || ($def['editable'])($fila);
    }

    /** ValidoDatos() + Grabo(): devuelve [columna => valor] listo para grabar. */
    private function validar(Request $r, array $def, ?string $id): array
    {
        // Normaliza: trim, mayúsculas (UCase del VB) y formato con ceros (Format(x, "0000")).
        $entrada = [];
        $def['campos'] = array_filter($def['campos'], fn ($c) => empty($c['solo_lectura']));
        foreach ($def['campos'] as $col => $c) {
            $v = $r->input($this->nombreCampo($col));
            if (is_string($v)) {
                $v = trim($v);
                if ($c['mayus']) $v = mb_strtoupper($v);
            }
            $entrada[$col] = $v === '' ? null : $v;
        }

        $reglas = [];
        $nombres = [];
        if ($def['pk_manual'] && $id === null) {
            $campoPk = $this->nombreCampo($def['pk']);
            $reglas[$campoPk] = ['required', 'string', 'max:' . ($def['pk_max'] ?? 50), Rule::unique($def['tabla'], $def['pk'])];
            $nombres[$campoPk] = mb_strtolower($def['pk_label'] ?? 'código');
        }
        foreach ($def['campos'] as $col => $c) {
            $campo = $this->nombreCampo($col);
            $reglas[$campo] = $this->reglasCampo($def, $col, $c, $id);
            $nombres[$campo] = mb_strtolower($c['label']);
        }

        $datosValidar = collect($entrada)->mapWithKeys(fn ($v, $col) => [$this->nombreCampo($col) => $v])->all();
        if (isset($campoPk)) {
            $datosValidar[$campoPk] = mb_strtoupper(trim((string) $r->input($campoPk)));
        }
        validator($datosValidar, $reglas, [
            'unique' => 'Ya existe un registro con ese valor de :attribute.',
        ], $nombres)->validate();

        $datos = [];
        foreach ($def['campos'] as $col => $c) {
            $v = $entrada[$col];
            $datos[$col] = match ($c['tipo']) {
                'entero'  => $v === null ? ($c['defecto'] ?? null) : (isset($c['formato']) ? sprintf($c['formato'], (int) $v) : (int) $v),
                'decimal' => $v === null ? ($c['defecto'] ?? null) : (float) str_replace(',', '.', $v),
                'check'   => $r->boolean($this->nombreCampo($col)) ? 'S' : 'N',
                default   => $v,
            };
        }
        if (isset($campoPk)) {
            $datos[$def['pk']] = $datosValidar[$campoPk];
        }
        // Validaciones propias de la tabla y de los renglones de detalle
        $errores = isset($def['validar']) ? ($def['validar'])($datos) : [];
        foreach (($def['detalle']['campos'] ?? []) as $col => $c) {
            foreach ($r->input('detalle', []) as $n => $fila) {
                $v = is_array($fila) ? ($fila[$this->nombreCampo($col)] ?? null) : null;
                $vacia = ! is_array($fila) || collect($fila)->filter(fn ($x) => $x !== null && $x !== '')->isEmpty();
                if ($vacia) continue;
                if (! empty($c['requerido']) && ($v === null || $v === '')) $errores["detalle.$n"] = "{$def['detalle']['titulo']}: falta completar {$c['label']}.";
                if (($c['tipo'] ?? '') === 'fecha' && $v && strtotime($v) === false) $errores["detalle.$n"] = "{$def['detalle']['titulo']}: {$c['label']} no es una fecha válida.";
            }
        }
        if ($errores) throw \Illuminate\Validation\ValidationException::withMessages($errores);

        $datos = array_merge($datos, $def['fijos'] ?? []);
        foreach ($def['calculados'] ?? [] as $col => $fn) {
            $datos[$col] = $fn($datos);
        }

        return $datos;
    }

    private function reglasCampo(array $def, string $col, array $c, ?string $id): array
    {
        $r = [$c['requerido'] ? 'required' : 'nullable'];
        switch ($c['tipo']) {
            case 'entero':  $r[] = 'integer'; $r[] = 'min:0'; break;
            case 'decimal': $r[] = 'numeric'; break;
            case 'fecha':   $r[] = 'date'; break;
            case 'check':   return ['nullable'];
            case 'select':
                $op = $c['opciones'];
                $r[] = isset($op['tabla']) ? Rule::exists($op['tabla'], $op['valor']) : Rule::in(array_keys($op));
                break;
            default:
                $r[] = 'string';
                if ($c['max']) $r[] = 'max:' . $c['max'];
        }
        if ($c['unico']) {
            $u = Rule::unique($def['tabla'], $col);
            if ($id !== null) $u->ignore($id, $def['pk']);
            if (isset($c['formato'])) {
                // el valor se compara ya formateado (ej.: sucursal 1 → "0001")
                $r[] = function ($attr, $v, $fail) use ($def, $col, $c, $id) {
                    $q = DB::table($def['tabla'])->where($col, sprintf($c['formato'], (int) $v));
                    if ($id !== null) $q->where($def['pk'], '!=', $id);
                    if ($q->exists()) $fail("Ya existe un registro con ese valor de {$c['label']}.");
                };
            } else {
                $r[] = $u;
            }
        }

        return $r;
    }

    /** Los nombres de columna del VB tienen guiones y espacios: en el formulario van como c_<hash legible>. */
    private function nombreCampo(string $col): string
    {
        return 'c_' . preg_replace('/[^A-Za-z0-9_]/', '_', $col);
    }

    /** [columna => [valor => texto]] para mostrar los select en la grilla. */
    private function textosOpciones(array $def): array
    {
        $t = [];
        foreach ($def['campos'] as $col => $c) {
            if ($c['tipo'] === 'select') {
                $op = $c['opciones'];
                $t[$col] = isset($op['tabla'])
                    ? DB::table($op['tabla'])->orderBy($op['texto'])->pluck($op['texto'], $op['valor'])->all()
                    : $op;
            }
        }

        return $t;
    }

    private function datosVista(array $def, object $fila, bool $existe): array
    {
        return [
            'def'       => $def,
            'fila'      => $fila,
            'existe'    => $existe,
            'editable'  => ! $existe || $this->esEditable($def, $fila),
            'opciones'  => $this->textosOpciones($def),
            'volver'    => self::urlConsulta($def['codigo']),
            'detalle'   => $existe && isset($def['detalle'])
                ? DB::table($def['detalle']['tabla'])->where($def['detalle']['fk'], $fila->{$def['pk']})->orderBy($def['detalle']['orden'] ?? $def['detalle']['fk'])->get()
                : collect(),
            'campo'     => fn ($col) => $this->nombreCampo($col),
        ];
    }
}
