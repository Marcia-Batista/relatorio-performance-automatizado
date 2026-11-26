"""
Cria uma imagem de fundo GENÉRICA (fundo_a4_exemplo.png) para o relatório.

O notebook lê o fundo e separa sozinho as partes dele:
  - cabeçalho (faixa colorida no topo com o título "RELATÓRIO DE PERFORMANCE" em branco)
  - títulos das 3 seções (texto cinza no meio da página)
  - rodapé (faixa no final)
Por isso qualquer fundo que siga essa estrutura funciona: basta trocar a imagem
pela identidade visual da sua empresa.

Uso:  python scripts/criar_fundo_generico.py   (gera assets/fundo_a4_exemplo.png)
"""
import os
import urllib.request
from PIL import Image, ImageDraw, ImageFont

COR_DESTAQUE = (31, 95, 139)      # mesma cor de COR_DESTAQUE no notebook
COR_ESCURA = (20, 33, 46)


def _fonte(nome, tamanho):
    """Usa a fonte Lato (Google Fonts, licença livre). Se não conseguir baixar, usa a padrão."""
    if not os.path.exists(nome):
        try:
            urllib.request.urlretrieve(f"https://raw.githubusercontent.com/google/fonts/main/ofl/lato/{nome}", nome)
        except Exception:
            return ImageFont.load_default()
    return ImageFont.truetype(nome, tamanho)


def criar_fundo(arquivo="fundo_a4_exemplo.png", largura=1240):
    W, H = largura, int(largura * 297 / 210)          # proporção do A4
    s = W / 1240                                      # escala (desenho pensado para 1240 px)
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)

    # ---------- Cabeçalho: degradê escuro + linhas diagonais + faixa de destaque ----------
    cab_h = int(355 * s)
    for y in range(cab_h):
        t = y / cab_h
        cor = tuple(int(COR_ESCURA[i] * (1 - t) + (COR_ESCURA[i] + 25) * t) for i in range(3))
        d.line([(0, y), (W, y)], fill=cor)
    for i in range(-6, 14):                            # "estradas" abstratas (nada perto do branco)
        x = int(i * 110 * s)
        d.line([(x, cab_h - 3), (x + int(260 * s), 0)], fill=(52, 70, 88), width=max(1, int(3 * s)))
    d.rectangle([0, int(cab_h * 0.50), int(W * 0.64), int(cab_h * 0.92)], fill=COR_DESTAQUE)
    titulo = _fonte("Lato-Bold.ttf", int(40 * s))
    d.text((int(W * 0.09), int(cab_h * 0.60)), "RELATÓRIO DE PERFORMANCE", font=titulo, fill="white")

    # ---------- Títulos das seções (as posições não importam: o código recorta cada um) ----------
    fonte_sec = _fonte("Lato-Regular.ttf", int(24 * s))
    for texto, y in [("DADOS OPERACIONAIS GLOBAIS", 430),
                     ("DADOS OPERACIONAIS POR UNIDADE", 900),
                     ("PRINCIPAIS REGIÕES DE COMPRA E FORNECIMENTO", 1300)]:
        w = d.textlength(texto, font=fonte_sec)
        d.text(((W - w) / 2, int(y * s)), texto, font=fonte_sec, fill=(85, 85, 100))

    # ---------- Rodapé ----------
    rod_y0, rod_y1 = H - int(95 * s), H - int(20 * s)
    d.rectangle([0, rod_y0, W, rod_y1], fill=COR_ESCURA)
    d.rectangle([0, rod_y0, int(14 * s), rod_y1], fill=COR_DESTAQUE)
    fonte_rod = _fonte("Lato-Regular.ttf", int(19 * s))
    d.text((int(45 * s), rod_y0 + int(27 * s)), "R E L A T Ó R I O   A U T O M A T I Z A D O   ·   P Y T H O N",
           font=fonte_rod, fill=(200, 210, 220))
    fonte_logo = _fonte("Lato-Bold.ttf", int(26 * s))
    texto = "SUA EMPRESA"
    w = d.textlength(texto, font=fonte_logo)
    d.text((W - w - int(45 * s), rod_y0 + int(23 * s)), texto, font=fonte_logo, fill="white")

    img.save(arquivo)
    return arquivo


if __name__ == "__main__":
    raiz = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    print("Fundo criado:", criar_fundo(os.path.join(raiz, "assets", "fundo_a4_exemplo.png")))
