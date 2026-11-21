{{-- Filtro de texto para grillas largas (reemplaza el "Nº de renglón" del VB para ubicar un artículo).
     Uso: @include('layouts._filtro-grilla', ['tabla' => 'id-de-la-tabla', 'placeholder' => '...']) --}}
<div style="max-width:360px; margin-bottom:.7rem">
    <label for="filtro-{{ $tabla }}">Buscar en la grilla</label>
    <input id="filtro-{{ $tabla }}" type="search" placeholder="{{ $placeholder ?? 'Identificación o descripción' }}" autocomplete="off">
</div>
@push('scripts')
<script>
(function () {
    const input = document.getElementById('filtro-{{ $tabla }}');
    const filas = [...document.querySelectorAll('#{{ $tabla }} tbody tr')];
    input.addEventListener('input', function () {
        const t = input.value.trim().toLowerCase();
        filas.forEach(f => { f.hidden = t !== '' && !f.textContent.toLowerCase().includes(t) && ![...f.querySelectorAll('input')].some(i => i.value.toLowerCase().includes(t)); });
    });
    // Enter en el filtro no envía el formulario
    input.addEventListener('keydown', e => { if (e.key === 'Enter') e.preventDefault(); });
})();
</script>
@endpush
