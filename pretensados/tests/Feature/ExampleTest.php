<?php

namespace Tests\Feature;

// use Illuminate\Foundation\Testing\RefreshDatabase;
use Tests\TestCase;

class ExampleTest extends TestCase
{
    /**
     * A basic test example.
     */
    /** La pantalla principal exige sesión: sin login redirige al formulario de acceso. */
    public function test_la_pantalla_principal_exige_sesion(): void
    {
        $this->get('/')->assertRedirect(route('login'));
    }
}
