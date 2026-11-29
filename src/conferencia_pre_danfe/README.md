# Conferência de Pré-DANFE — código demonstrativo

Este diretório contém uma amostra de integração entre Excel/VBA e Python para extrair texto de Pré-DANFEs em PDF.

## Arquivos
- `Conferencia_PreDanfe_Demo.bas`: exemplo VBA para selecionar um PDF, localizar o leitor Python, executá-lo e registrar o texto na aba `PreDanfe_Texto`.
- `LeitorNF.py`: extrai texto nativo e executa OCR em páginas digitalizadas ou mistas.

## Requisitos
- Windows 10/11
- Excel desktop com macros habilitadas
- Python 3.10+
- PyMuPDF: `py -3 -m pip install --upgrade pymupdf`
- Tesseract OCR instalado e idioma Portuguese (`por`); English (`eng`) opcional

Teste o leitor diretamente:
```powershell
py -3 LeitorNF.py "entrada.pdf" "saida.txt"
```

## Teste do VBA
1. Faça uma cópia de segurança da pasta de trabalho.
2. Importe o arquivo BAS pelo Editor VBA (Alt+F11 → Arquivo → Importar arquivo).
3. Execute `SelecionarEExtrairPreDanfe`.
4. Se a pasta de trabalho estiver aberta por uma URL HTTPS, o exemplo solicitará a pasta local que contém `LeitorNF.py`.
5. Confira o resultado na aba `PreDanfe_Texto`.

## Limitações e segurança
Esta é uma amostra de portfólio, não a versão operacional usada em ambiente corporativo. Não inclui cadastros, CNPJs reais, regras fiscais proprietárias, dados de STA nem integração de aprovação. A extração por OCR pode conter erros; não use o resultado para autorizar NF-e sem revisão humana.

Não publique documentos fiscais, planilhas operacionais, e-mails, credenciais, tokens ou dados de empresas/parceiros.
