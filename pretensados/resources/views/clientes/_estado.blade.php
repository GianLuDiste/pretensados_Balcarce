{{-- Badge del estado de un cliente (Cliente::ESTADOS). --}}
<span class="badge {{ $estado === 'N' ? 'est-ap' : (in_array($estado, ['M', 'J'], true) ? 'est-pd' : 'est-na') }}">{{ \App\Models\Cliente::ESTADOS[$estado] ?? $estado }}</span>
