<?php

namespace App\Models;

use Illuminate\Database\Eloquent\Builder;
use Illuminate\Database\Eloquent\Casts\Attribute;
use Illuminate\Database\Eloquent\Model;
use Illuminate\Database\Eloquent\Relations\BelongsTo;
use Illuminate\Support\Facades\DB;

class Cliente extends Model
{
    protected $table = 'clientes';
    protected $primaryKey = 'CODIGO';
    public $incrementing = true;   // CODIGO es auto_increment en MySQL
    public $timestamps = false;

    /** CLIENTES.IdStatus (StCltes.frm del VB). NULL en la base se toma como Normal. */
    public const ESTADOS = ['N' => 'Normal', 'M' => 'Moroso', 'I' => 'Incobrable', 'B' => 'Baja', 'J' => 'En gestión judicial'];

    /** Estados con los que no se le pueden generar cotizaciones ni pedidos. */
    public const ESTADOS_SIN_OPERACIONES = ['B', 'I'];

    /** Tablas que referencian al cliente: si tiene filas en alguna, no se puede borrar. */
    public const REFERENCIAS = [
        'cotizaciones'    => 'IdCliente',
        'facturas'        => 'CLIENTE',
        'remitos'         => 'CLIENTE',
        'ordenes compra'  => 'CLIENTE',
        'cta cte'         => 'CLIENTE',
        'movimientos'     => 'CLIENTE',
    ];

    public function ciudad(): BelongsTo
    {
        return $this->belongsTo(Ciudad::class, 'LOCALIDAD', 'CODIGO');
    }

    // No puede llamarse provincia(): PHP no distingue mayúsculas y chocaría con la columna PROVINCIA.
    public function prov(): BelongsTo
    {
        return $this->belongsTo(Provincia::class, 'PROVINCIA', 'CODIGO');
    }

    public function condicionIva(): BelongsTo
    {
        return $this->belongsTo(CondicionIva::class, 'IVA', 'CODIGO');
    }

    /** Primera tabla donde el cliente tiene movimientos, o null si no tiene (Verifico() del VB). */
    public function tablaConMovimientos(): ?string
    {
        foreach (self::REFERENCIAS as $tabla => $columna) {
            if (DB::table($tabla)->where($columna, $this->CODIGO)->exists()) {
                return $tabla;
            }
        }

        return null;
    }

    /** Código de estado efectivo (NULL = Normal). */
    protected function estado(): Attribute { return Attribute::get(fn ($v, $a) => ($a['IdStatus'] ?? null) ?: 'N'); }

    /** Clientes con remitos, pedidos o cuenta corriente (opción "Informe Cltes con mov" de InfCltes.frm). */
    public function scopeConMovimientos(Builder $q): Builder
    {
        $codigo = $q->getModel()->qualifyColumn('CODIGO');

        return $q->where(fn ($w) => $w
            ->whereExists(fn ($e) => $e->from('cta cte')->whereColumn('cta cte.CLIENTE', $codigo))
            ->orWhereExists(fn ($e) => $e->from('remitos')->whereColumn('remitos.CLIENTE', $codigo))
            ->orWhereExists(fn ($e) => $e->from('ordenes compra')->whereColumn('ordenes compra.CLIENTE', $codigo)));
    }

    /**
     * Clientes a los que se les puede cotizar o tomar un pedido (no están en Baja ni Incobrables).
     * $incluir suma el cliente que ya tiene el documento que se está editando, para que siga en la lista.
     */
    public function scopeOperables(Builder $q, ?int $incluir = null): Builder
    {
        $status = $q->getModel()->qualifyColumn('IdStatus');

        return $q->where(fn ($w) => $w->whereNull($status)->orWhereNotIn($status, self::ESTADOS_SIN_OPERACIONES)
            ->when($incluir, fn ($w, $cod) => $w->orWhere($q->getModel()->qualifyColumn('CODIGO'), $cod)));
    }

    /** Mensaje de error si el cliente no admite cotizaciones ni pedidos; null si está habilitado o no existe. */
    public static function motivoSinOperaciones(mixed $codigo): ?string
    {
        $c = is_numeric($codigo) ? self::find((int) $codigo) : null;
        if (! $c || ! in_array($c->estado, self::ESTADOS_SIN_OPERACIONES, true)) {
            return null;
        }

        return "El cliente {$c->razon_social} está en estado " . self::ESTADOS[$c->estado]
            . ': no se le pueden generar cotizaciones ni pedidos.';
    }

    /** Filtro por estado: "N" incluye los que tienen IdStatus vacío. */
    public function scopeEnEstado(Builder $q, string $estado): Builder
    {
        return $estado === 'N'
            ? $q->where(fn ($w) => $w->whereNull('IdStatus')->orWhere('IdStatus', '')->orWhere('IdStatus', 'N'))
            : $q->where('IdStatus', $estado);
    }

    // Columnas con guion: se exponen como $cliente->razon_social, ->email, ->cod_postal
    protected function razonSocial(): Attribute { return Attribute::get(fn ($v, $a) => $a['RAZON-SOCIAL'] ?? null); }
    protected function email(): Attribute       { return Attribute::get(fn ($v, $a) => $a['E-MAIL'] ?? null); }
    protected function codPostal(): Attribute   { return Attribute::get(fn ($v, $a) => $a['COD-POSTAL'] ?? null); }
}
