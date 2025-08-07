# Geração de variação 4K com fundo cinza e camiseta preta

Este fluxo NÃO gera um novo rosto. Ele segmenta a pessoa, mantém o rosto intocado, substitui o fundo por cinza neutro e escurece a roupa para parecer camiseta preta. O resultado é exportado em 4K (3840x2160).

## Requisitos
- Python 3.9+

## Instalação
```bash
pip3 install -r requirements.txt
```

## Uso
Coloque a foto original (por exemplo `input.jpg`) e rode:
```bash
python3 process_image.py input.jpg out/output_4k.jpg
```

- O script preserva o rosto fielmente (não usa geração de face). 
- O fundo é definido para cinza (RGB 128,128,128).
- A roupa é escurecida para preto por heurísticas (pode exigir pequenos ajustes em casos específicos).

## Observações
- O método de segmentação é baseado em GrabCut; se o recorte não ficar perfeito, rode novamente ou faça um refinamento manual na máscara.
- Você pode editar `process_image.py` para ajustar os parâmetros de escurecimento e o desfoque de borda.
