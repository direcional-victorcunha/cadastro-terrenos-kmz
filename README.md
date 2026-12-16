# Cadastro Terrenos (Monday → Planilha + KMZ)

Programa desktop (`Cadastro Terrenos.exe`) que puxa o quadro **Cadastro de Terrenos** do Monday via API
(somente leitura, com coordenadas exatas do mapa), salva a planilha completa e gera o `.kmz` para o Google Earth.

## Como baixar e usar

1. Abra a página de versões: <https://github.com/direcional-victorcunha/cadastro-terrenos-kmz/releases/latest>
2. Em **Assets**, baixe **`Cadastro Terrenos-<versao>.zip`**.
3. **Extraia** o zip em `%LOCALAPPDATA%\Programs` (cole esse endereço na barra do Explorer); fica
   `...\Programs\Cadastro Terrenos\Cadastro Terrenos.exe`.
   **Evite** a pasta *Documentos* no OneDrive (a sincronização atrapalha a atualização automática) e
   pastas protegidas como *Arquivos de Programas*.
4. Dê dois cliques em **Cadastro Terrenos.exe** (pode criar um atalho na Área de Trabalho).
5. Na primeira vez, cole o seu token do Monday (Developers → My access tokens) — ele fica salvo só no seu PC.

## Atualizações automáticas

Ao abrir, o programa verifica sozinho se há versão nova, baixa em segundo plano e oferece o botão
**Reiniciar e atualizar** (ou aplica sozinho na próxima abertura). Toda versão é assinada digitalmente.
