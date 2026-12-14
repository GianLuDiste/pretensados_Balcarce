<?php

namespace App\Http\Controllers;

use App\Http\Requests\PerfilRequest;
use App\Models\Acceso;
use App\Models\Perfil;
use App\Models\User;
use Illuminate\Http\Request;
use Illuminate\Support\Facades\DB;

/** ABM de perfiles y de sus relaciones: accesos del perfil (con nivel) y usuarios del perfil. */
class PerfilController extends Controller
{
    public function index()
    {
        $perfiles = Perfil::withCount(['accesos' => fn ($q) => $q->where('habilitado', true), 'usuarios'])->orderByDesc('es_admin')->orderBy('nombre')->paginate(25);

        return view('perfiles.index', compact('perfiles'));
    }

    public function create()
    {
        return view('perfiles.form', $this->datosVista(new Perfil()));
    }

    public function store(PerfilRequest $request)
    {
        $d = $request->validated();
        $usuarios = $this->idsUsuarios($d);

        $perfil = DB::transaction(function () use ($d, $usuarios) {
            $p = Perfil::create(['nombre' => $d['nombre'], 'descripcion' => $d['descripcion'] ?? null]);
            $p->accesos()->sync($this->nivelesParaSync($d));
            $p->usuarios()->sync($usuarios);
            return $p;
        });

        return redirect()->route('perfiles.edit', $perfil)->with('ok', "Perfil «{$perfil->nombre}» creado.");
    }

    public function edit(Perfil $perfil)
    {
        return view('perfiles.form', $this->datosVista($perfil));
    }

    public function update(PerfilRequest $request, Perfil $perfil)
    {
        $d = $request->validated();
        $usuarios = $this->idsUsuarios($d);

        if ($perfil->es_admin) {
            if (! $request->user()->esAdmin()) {
                return back()->withInput()->withErrors(['perfil' => 'Solo un administrador puede modificar el perfil Administrador.']);
            }
            if (! User::whereIn('id', $usuarios)->where('activo', true)->exists()) {
                return back()->withInput()->withErrors(['usuarios' => 'El perfil Administrador debe tener al menos un usuario activo.']);
            }
        }

        DB::transaction(function () use ($perfil, $d, $usuarios) {
            $perfil->update(['nombre' => $d['nombre'], 'descripcion' => $d['descripcion'] ?? null]);
            if (! $perfil->es_admin) {                 // el Administrador tiene acceso total: no lleva accesos
                $perfil->accesos()->sync($this->nivelesParaSync($d, $perfil));
            }
            $perfil->usuarios()->sync($usuarios);
        });

        return redirect()->route('perfiles.edit', $perfil)->with('ok', "Perfil «{$perfil->nombre}» actualizado.");
    }

    public function destroy(Perfil $perfil)
    {
        if ($perfil->es_admin) {
            return back()->withErrors(['perfil' => 'El perfil Administrador es del sistema y no se puede eliminar.']);
        }

        $perfil->delete();   // acceso_perfil y perfil_user se borran en cascada

        return redirect()->route('perfiles.index')->with('ok', "Perfil «{$perfil->nombre}» eliminado.");
    }

    // ------------------------------------------------------------------

    /**
     * accesos[id] = C|M|'' → [id => ['nivel' => C|M]] sin los vacíos. Consultas e informes nunca quedan en M.
     * Solo se toman los accesos habilitados (los únicos que muestra el formulario); lo que el perfil ya tenía
     * en funciones deshabilitadas se conserva, así vuelve a valer si los desarrolladores las habilitan.
     */
    private function nivelesParaSync(array $d, ?Perfil $perfil = null): array
    {
        $soloConsulta = Acceso::where('solo_consulta', true)->pluck('id')->flip();
        $asignables = Acceso::asignables()->pluck('id')->flip();

        $niveles = collect($d['accesos'] ?? [])
            ->filter(fn ($nivel, $id) => isset($asignables[(int) $id]) && in_array($nivel, array_keys(Acceso::NIVELES), true))
            ->mapWithKeys(fn ($nivel, $id) => [(int) $id => ['nivel' => isset($soloConsulta[(int) $id]) ? Acceso::CONSULTA : $nivel]])
            ->all();

        foreach ($perfil?->accesos()->where('habilitado', false)->get() ?? [] as $a) {
            $niveles[$a->id] = ['nivel' => $a->pivot->nivel];
        }

        return $niveles;
    }

    private function idsUsuarios(array $d): array
    {
        return array_values(array_unique(array_map('intval', $d['usuarios'] ?? [])));
    }

    private function datosVista(Perfil $perfil): array
    {
        $perfil->loadMissing(['accesos', 'usuarios']);
        $soloLectura = ! auth()->user()->puedeModificar('perfiles') || ($perfil->es_admin && ! auth()->user()->esAdmin());

        return [
            'perfil'      => $perfil,
            'accesos'     => Acceso::asignables(),
            'niveles'     => $perfil->nivelesPorCodigo(),
            'usuarios'    => User::orderByDesc('activo')->orderBy('name')->get(),
            'soloLectura' => $soloLectura,
        ];
    }
}
