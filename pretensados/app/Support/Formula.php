<?php

namespace App\Support;

/**
 * Evaluador aritmético seguro para las fórmulas de costo guardadas en MATERIALES
 * (ej.: "CANTIDAD * PCIO_UNITARIO / 8 * CANTIDAD_PRODUCIDA").
 * El VB las evaluaba con "Select <fórmula> as Rdo from Materiales"; acá se reemplazan las variables
 * y se calcula con un parser de + - * / ^ y paréntesis (sin eval). Una fórmula inválida devuelve null.
 */
class Formula
{
    private array $tokens = [];
    private int $pos = 0;

    /** @param array<string, float|int|string|null> $vars nombres en mayúsculas */
    public static function evaluar(?string $expr, array $vars = []): ?float
    {
        $expr = trim((string) $expr);
        if ($expr === '') return null;

        // Variables: las más largas primero (CANTIDAD_PRODUCIDA antes que CANTIDAD), como Reemplazar() del VB
        $vars = array_change_key_case($vars, CASE_UPPER);
        uksort($vars, fn ($a, $b) => strlen($b) <=> strlen($a));
        $e = strtoupper($expr);
        foreach ($vars as $k => $v) {
            $e = preg_replace('/\b' . preg_quote($k, '/') . '\b/', '(' . self::num($v) . ')', $e);
        }

        try {
            $p = new self();
            if (! preg_match_all('/\d+(?:[.,]\d+)?|[-+*\/^()]|\S/', $e, $m)) return null;
            $p->tokens = $m[0];
            $r = $p->suma();
            if ($p->pos !== count($p->tokens) || ! is_finite($r)) return null;

            return $r;
        } catch (\Throwable) {
            return null;
        }
    }

    private static function num(mixed $v): string
    {
        return rtrim(rtrim(sprintf('%.10F', (float) $v), '0'), '.') ?: '0';
    }

    private function ver(): ?string { return $this->tokens[$this->pos] ?? null; }

    private function suma(): float
    {
        $v = $this->producto();
        while (in_array($this->ver(), ['+', '-'], true)) {
            $op = $this->tokens[$this->pos++];
            $d = $this->producto();
            $v = $op === '+' ? $v + $d : $v - $d;
        }
        return $v;
    }

    private function producto(): float
    {
        $v = $this->potencia();
        while (in_array($this->ver(), ['*', '/'], true)) {
            $op = $this->tokens[$this->pos++];
            $d = $this->potencia();
            if ($op === '/' && $d == 0) throw new \DivisionByZeroError();
            $v = $op === '*' ? $v * $d : $v / $d;
        }
        return $v;
    }

    private function potencia(): float
    {
        $b = $this->unario();
        if ($this->ver() === '^') {
            $this->pos++;
            return $b ** $this->potencia();
        }
        return $b;
    }

    private function unario(): float
    {
        $t = $this->ver();
        if ($t === '-') { $this->pos++; return -$this->unario(); }
        if ($t === '+') { $this->pos++; return $this->unario(); }
        if ($t === '(') {
            $this->pos++;
            $v = $this->suma();
            if ($this->ver() !== ')') throw new \InvalidArgumentException('Falta )');
            $this->pos++;
            return $v;
        }
        if ($t !== null && is_numeric(str_replace(',', '.', $t))) {
            $this->pos++;
            return (float) str_replace(',', '.', $t);
        }
        throw new \InvalidArgumentException("Símbolo inesperado: {$t}");
    }
}
