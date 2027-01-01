# APP para Gestor Ágil | PET

Aplicação web de gestão da disponibilidade dos integrantes do PET (Programa de Educação Tutorial). O projeto centraliza o registro de horários e apresenta uma visão consolidada para apoiar o planejamento de reuniões e atividades em equipe.

## Demonstração visual

![Demonstração do Gestor Ágil PET com dados fictícios: mapa de disponibilidade dos 45 horários e ranking dos melhores blocos](Gestor_Agil_PET_Demonstracao.png)

A visualização foi produzida a partir de um teste isolado das funções de classificação e contagem de disponibilidade em JavaScript, com quatro integrantes fictícios. Dois dos três integrantes que responderam estão disponíveis nos dois horários mais bem classificados (67%). Em caso de empate, o horário mais cedo tem prioridade. A resposta pendente permanece separada do cálculo.

A imagem apresenta os resultados do teste, não uma captura do sistema em produção.

## Funcionalidades presentes no código

* Cadastro e autenticação dos integrantes, com perfis de acesso distintos.
* Registro e edição de disponibilidade em uma grade semanal.
* Painel administrativo com acompanhamento das respostas, classificação dos cinco horários mais favoráveis e mapa de calor de disponibilidade.
* Gestão de integrantes e exportação de relatórios em formato XLSX.
* Persistência dos registros em planilhas do Google Sheets.

## Arquivos do projeto

| Arquivo | Conteúdo |
|---|---|
| `Code.gs` | Lógica de servidor em Google Apps Script, acesso às planilhas e controle de sessão. |
| `Index.html` | Interface web de cadastro, grade de horários e painel administrativo. |
| `JavaScript.html` | Interação da interface, comunicação com Google Apps Script, cálculos de disponibilidade e exportação. |
| `Stylesheet.html` | Estilos e ajustes para dispositivos móveis. |

**Tecnologias:** Google Apps Script, JavaScript, HTML, CSS, Google Sheets, Tailwind CSS, Font Awesome e SheetJS.

A cópia pública contém os quatro arquivos de código fornecidos para o portfólio. A lista de integrantes foi removida para preservar a privacidade. Nenhuma planilha real, credencial ou dado cadastral acompanha a publicação. Trata-se de um registro do projeto, sem validação recente de implantação ou segurança.
