<?php

namespace App\Models;

use App\Support\Catalogo;
use Illuminate\Database\Eloquent\Model;
use Illuminate\Database\Eloquent\Relations\BelongsToMany;
use Illuminate\Support\Facades\DB;
use Illuminate\Support\Facades\Schema;

/** Unidad de función: una opción del menú. Cada perfil la tiene en nivel C (consulta) o M (modificación). */
class Acceso extends Model
{
    protected $table = 'accesos';
    // "habilitado" no es asignable a propósito: solo se cambia desde la base de datos (ver migración accesos_habilitado).
    protected $fillable = ['codigo', 'modulo', 'grupo', 'nombre', 'descripcion', 'solo_consulta', 'orden'];
    protected $casts = ['solo_consulta' => 'boolean', 'habilitado' => 'boolean'];

    /** Códigos de los accesos habilitados, una vez por request. */
    private static ?array $habilitadosCache = null;

    public const CONSULTA = 'C';
    public const MODIFICACION = 'M';
    public const NIVELES = [self::CONSULTA => 'Solo consulta', self::MODIFICACION => 'Modificación'];

    public function perfiles(): BelongsToMany
    {
        return $this->belongsToMany(Perfil::class, 'acceso_perfil')->withPivot('nivel');
    }

    /** Accesos que usa el código (rutas y menú, ver App\Support\Catalogo): no se pueden borrar ni cambiar de código. */
    public function esDelSistema(): bool
    {
        return $this->codigo !== null && Catalogo::item($this->codigo) !== null;
    }

    public function nombreModulo(): string
    {
        return Catalogo::modulos()[$this->modulo]['nombre'] ?? 'Otros';
    }

    /** ¿La función está habilitada en el programa? Un código que no existe en la tabla no está habilitado. */
    public static function estaHabilitado(string $codigo): bool
    {
        self::$habilitadosCache ??= static::where('habilitado', true)->whereNotNull('codigo')->pluck('codigo')->flip()->all();

        return isset(self::$habilitadosCache[$codigo]);
    }

    public static function ordenados()
    {
        return static::orderBy('orden')->orderBy('nombre')->get();
    }

    /** Accesos que se pueden asignar en perfiles: solo los habilitados. */
    public static function asignables()
    {
        return static::where('habilitado', true)->orderBy('orden')->orderBy('nombre')->get();
    }

    /**
     * Crea los accesos del catálogo que falten y actualiza módulo, grupo, orden y "solo consulta" de los existentes.
     * El nombre y la descripción de un acceso existente no se pisan (se pueden editar en el ABM de accesos).
     * Si un acceso pasa a ser de solo consulta, los perfiles que lo tenían en M quedan en C.
     * "habilitado" de un acceso existente nunca se toca; uno nuevo se crea habilitado solo si ya tiene pantalla.
     *
     * @return int cantidad de accesos creados
     */
    public static function sincronizarCatalogo(): int
    {
        $creados = 0;
        $conHabilitado = Schema::hasColumn('accesos', 'habilitado');   // las migraciones anteriores a la columna también sincronizan
        DB::transaction(function () use (&$creados, $conHabilitado) {
            foreach (Catalogo::items() as $it) {
                $datos = ['modulo' => $it['modulo'], 'grupo' => $it['grupo'], 'orden' => $it['orden'], 'solo_consulta' => $it['solo_consulta']];
                $a = static::where('codigo', $it['codigo'])->first();
                if ($a) {
                    $a->update($datos);
                } else {
                    $a = static::create($datos + ['codigo' => $it['codigo'], 'nombre' => $it['nombre'], 'descripcion' => $it['descripcion']]);
                    if ($conHabilitado) {
                        $a->forceFill(['habilitado' => Catalogo::disponible($it['codigo'])])->save();
                    }
                    $creados++;
                }
                if ($a->solo_consulta) {
                    DB::table('acceso_perfil')->where('acceso_id', $a->id)->where('nivel', self::MODIFICACION)
                        ->update(['nivel' => self::CONSULTA]);
                }
            }
        });

        return $creados;
    }
}
