"""Gera o favorito (bookmarklet) do botão "Baixar Plano BC" a partir de plano/botao_plano_legivel.js.

Uso:
    python ferramentas/gerar_favorito.py "https://plano.allstrategy.com.br/performance/exportar-documentos?dados=...&idpro=..."

Grava plano/botao_plano_favorito.txt (fora do Git, ver .gitignore). Copie o conteúdo para a URL de um favorito do Chrome.
O link de exportação é o seu (Plano logado > Mostrar documentos > Exportar): não o publique.
"""
import pathlib
import sys

RAIZ = pathlib.Path(__file__).resolve().parent.parent
MARCA = "COLE_AQUI_O_SEU_LINK_DE_EXPORTACAO_DO_PLANO"


def main() -> None:
    if len(sys.argv) != 2 or "exportar-documentos" not in sys.argv[1]:
        sys.exit(__doc__)
    fonte = (RAIZ / "plano" / "botao_plano_legivel.js").read_text(encoding="utf-8")
    assert MARCA in fonte, "o .js não tem a marca do link"
    fonte = fonte.replace(MARCA, sys.argv[1].strip())
    linhas = [l.strip() for l in fonte.splitlines()]
    linhas = [l for l in linhas if l and not l.startswith("//")]
    saida = RAIZ / "plano" / "botao_plano_favorito.txt"
    saida.write_text("javascript:" + " ".join(linhas), encoding="utf-8")
    print(f"ok: {saida} ({saida.stat().st_size} bytes)")


if __name__ == "__main__":
    main()
