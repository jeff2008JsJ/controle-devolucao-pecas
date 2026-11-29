# Conferência de Pré-DANFE com Excel/VBA e Python — versão de portfólio

## Objetivo
Demonstrar uma automação que auxilia a leitura de Pré-DANFEs em PDF, combinando Excel/VBA, extração de texto e OCR. A demonstração seleciona um PDF, executa o leitor Python e registra o texto extraído para revisão.

## Fluxo
1. Selecionar um PDF.
2. Extrair texto nativo quando disponível.
3. Avaliar páginas digitalizadas ou mistas e executar OCR quando necessário.
4. Registrar o texto e o diagnóstico por página na pasta de trabalho.
5. Encaminhar campos incertos para revisão humana.

## Código-fonte
- [Módulo VBA e leitor Python](../src/conferencia_pre_danfe/README.md)

## Tecnologias
- Microsoft Excel e VBA
- Python 3
- PyMuPDF
- Tesseract OCR (Portuguese; English opcional)

## Privacidade e limites
Esta versão pública é uma demonstração simplificada e anonimizada. Não contém CNPJs reais, e-mails corporativos, caminhos locais, documentos fiscais, planilhas operacionais ou cadastros de STAs.

O VBA depende de uma pasta de trabalho compatível e demonstra somente a integração de leitura. Não inclui as regras fiscais ou operacionais da versão de produção. O OCR pode confundir caracteres, códigos, quantidades e valores; extração bem-sucedida não garante exatidão. O projeto não substitui a revisão fiscal, a validação do XML autorizado nem os serviços oficiais da SEFAZ.
