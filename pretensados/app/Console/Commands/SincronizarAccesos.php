<?php

namespace App\Console\Commands;

use App\Models\Acceso;
use Illuminate\Console\Command;

class SincronizarAccesos extends Command
{
    protected $signature = 'accesos:sincronizar';
    protected $description = 'Crea los accesos del catálogo de funcionalidades (App\Support\Catalogo) que falten en la tabla accesos';

    public function handle(): int
    {
        $creados = Acceso::sincronizarCatalogo();
        $this->info("Accesos sincronizados. Nuevos: {$creados}. Total: " . Acceso::count() . '.');

        return self::SUCCESS;
    }
}
