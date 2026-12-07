# Ferramentas (uso manual, no Mac — não rodam no robô)

## Comprimir o regulamento em PDF
O Vercel não aceita bem PDFs muito grandes (o de 45 MB travou a publicação em 07/12/2026).

    python3 ferramentas/comprimir_pdf.py original.pdf leve.pdf 1800 78

- 1800 = maior lado das imagens em pixels; 78 = qualidade JPEG.
- Depois copie `leve.pdf` para a pasta "Arrancada de Vendas" do Drive com "2027" no nome
  (ex.: "Regulamento Arrancada de Vendas 2027.pdf"), sobrescrevendo o anterior.

## Conferir visualmente (renderiza cada página em PNG)

    swiftc -O ferramentas/render_pdf.swift -o /tmp/render_pdf
    /tmp/render_pdf leve.pdf /tmp/leve      # gera /tmp/leve_p1.png, _p2.png...
