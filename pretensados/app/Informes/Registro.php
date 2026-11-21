<?php

namespace App\Informes;

/** Descubre los informes (clases en app/Informes/<Modulo>/*.php) y los indexa por código de acceso. */
class Registro
{
    private static ?array $informes = null;

    /** @return array<string, class-string<Informe>> */
    public static function todos(): array
    {
        if (self::$informes !== null) return self::$informes;

        self::$informes = [];
        foreach (glob(app_path('Informes/*/*.php')) as $archivo) {
            $clase = 'App\\Informes\\' . basename(dirname($archivo)) . '\\' . basename($archivo, '.php');
            if (class_exists($clase) && is_subclass_of($clase, Informe::class) && ! (new \ReflectionClass($clase))->isAbstract()) {
                self::$informes[(new $clase())->codigo] = $clase;
            }
        }

        return self::$informes;
    }

    public static function crear(string $codigo): Informe
    {
        $clase = self::todos()[$codigo] ?? abort(404);

        return new $clase();
    }

    /** URL del informe: fac-inf-ctacte → informes/facturacion/ctacte */
    public static function url(string $codigo): string
    {
        $modulos = ['ped' => 'pedidos', 'obr' => 'obras', 'fac' => 'facturacion', 'prv' => 'proveedores', 'pro' => 'produccion',
            'mat' => 'materiales', 'per' => 'personal', 'tab' => 'tablas', 'cos' => 'costos', 'cmp' => 'compras'];
        $partes = explode('-', $codigo);
        $mod = $modulos[array_shift($partes)] ?? 'otros';
        if (($partes[0] ?? null) === 'inf') array_shift($partes);

        return 'informes/' . $mod . '/' . implode('-', $partes);
    }
}
