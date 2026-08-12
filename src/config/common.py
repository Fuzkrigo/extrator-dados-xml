# ─────────────────────────────────────────────────────────────────────
# Default value for missing XML tags
# Valor padrão para tags XML ausentes
# ─────────────────────────────────────────────────────────────────────
MISSING = "-------------------------"

# ─────────────────────────────────────────────────────────────────────
# Helper / Auxiliar
# ─────────────────────────────────────────────────────────────────────
def lookup(table: dict[str, str], value: str, default: str | None = None) -> str:
    """Retorna o valor mapeado em `table`. Comportamento configurável quando não mapeado.
    Returns mapped value from `table`. Configurable behavior when unmapped.

    Args:
        table: dicionário de mapeamento código → descrição
        value: código a procurar
        default: o que retornar se não mapeado.
            - `None` (padrão) → retorna o próprio `value` cru (VBA com `Else` final)
            - `""` ou outra string → retorna a string fornecida (VBA sem `Else` final;
              "bug-by-design" do legado em campos como mod, finNFe, modFrete, etc.)

    Preserva paridade exata com o VBA legado por campo.
    Preserves exact parity with legacy VBA per field.
    """
    if value is None:
        return default if default is not None else ""
    s = str(value)
    if default is None:
        return table.get(s, s)
    return table.get(s, default)
