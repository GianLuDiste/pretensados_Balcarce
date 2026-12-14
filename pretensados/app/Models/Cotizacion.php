<?php

namespace App\Models;

use Illuminate\Database\Eloquent\Builder;
use Illuminate\Database\Eloquent\Model;
use Illuminate\Database\Eloquent\Relations\BelongsTo;
use Illuminate\Support\Facades\DB;

/**
 * Tabla `cotizaciones`. PK compuesta (Nro_Cotizacion, Version).
 * Eloquent no soporta claves compuestas: se declara sin autoincremento y
 * toda lectura/escritura se hace filtrando por las dos columnas (ver buscar()).
 */
class Cotizacion extends Model
{
    protected $table = 'cotizaciones';
    protected $primaryKey = 'Nro_Cotizacion';
    public $incrementing = false;
    public $timestamps = false;
    protected $guarded = [];

    protected $casts = ['Fecha' => 'datetime'];

    public static function buscar(int $nro, int $ver): self
    {
        return static::where('Nro_Cotizacion', $nro)->where('Version', $ver)->firstOrFail();
    }

    /** Estados de una cotización adjudicada (Total / Parcial): ya no se modifica. */
    public const ESTADOS_ADJUDICADA = ['AT', 'AP'];

    /** Números de los pedidos de clientes generados desde ESTA versión. */
    public function numerosPedidos(): array
    {
        return DB::table('ordenes compra')->where('Nro_Cotizacion', $this->Nro_Cotizacion)
            ->where('Version_Cotizacion', $this->Version)->orderBy('NRO-INT')->pluck('NUMERO')->all();
    }

    /** Por qué no se puede modificar (tiene pedidos o está adjudicada); null si se puede. */
    public function motivoNoModificable(): ?string
    {
        if ($pedidos = $this->textoPedidos()) {
            return "La cotización {$this->Nro_Cotizacion}/{$this->Version} tiene {$pedidos}: no se puede modificar. "
                . 'Para cambiar la oferta, generá una nueva versión.';
        }
        if (in_array($this->IdStatus, self::ESTADOS_ADJUDICADA, true)) {
            $estado = CotizacionEstado::where('idStatus', $this->IdStatus)->value('estado') ?? $this->IdStatus;

            return "La cotización {$this->Nro_Cotizacion}/{$this->Version} está {$estado}: no se puede modificar. "
                . 'Para cambiar la oferta, generá una nueva versión.';
        }

        return null;
    }

    /** Por qué no se puede eliminar (tiene pedidos generados); null si se puede. */
    public function motivoNoEliminable(): ?string
    {
        $pedidos = $this->textoPedidos();

        return $pedidos ? "La cotización {$this->Nro_Cotizacion}/{$this->Version} tiene {$pedidos}: no se puede eliminar." : null;
    }

    /** "el pedido OC-1" / "los pedidos OC-1, OC-2", o null si no tiene. */
    private function textoPedidos(): ?string
    {
        $n = $this->numerosPedidos();

        return $n ? (count($n) === 1 ? 'el pedido ' : 'los pedidos ') . implode(', ', $n) : null;
    }

    /** Ítems de ESTA versión (no se usa hasMany porque la clave es compuesta). */
    public function items(): Builder
    {
        return CotizacionItem::query()
            ->where('Nro_Cotizacion', $this->Nro_Cotizacion)
            ->where('Version', $this->Version)
            ->orderBy('Item');
    }

    public function cliente(): BelongsTo     { return $this->belongsTo(Cliente::class, 'IdCliente', 'CODIGO'); }
    public function plazo(): BelongsTo       { return $this->belongsTo(Plazo::class, 'IdPlazo_Entrega', 'IdPlazo'); }
    public function formaPago(): BelongsTo   { return $this->belongsTo(FormaPago::class, 'IdForma_Pago', 'CODIGO'); }
    public function vigencia(): BelongsTo    { return $this->belongsTo(Vigencia::class, 'IdVigencia', 'IdVigencia'); }
    public function estado(): BelongsTo      { return $this->belongsTo(CotizacionEstado::class, 'IdStatus', 'idStatus'); }
}
