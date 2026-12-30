# CCD — Conselho de Classe Docente

Sistema de conselho de classe para escolas públicas: avaliação
qualitativa clicável, alertas cruzando notas e frequência, diagnóstico
da turma, ata imprimível e prontuário do estudante para as famílias.

Faz parte do **Escola em Módulos** — ferramentas de professor para
professor, em que cada escola instala a própria cópia e é dona dos
seus dados.

## Como funciona

- O **Diretor de Turma é o relator**: avalia individualmente os
  estudantes da sua turma em formulário de cliques, sem redação longa.
  Avaliador único é o desenho normal — ferramenta pedagógica não pode
  desgastar o professor. A plenária do conselho pode incluir outros
  casos na pauta.
- A **Secretaria** lança notas (com importação da planilha do sistema
  oficial, com prévia conferível) e a frequência do período, em grade
  ou por importação.
- A **Coordenação** organiza usuários, atribuições professor × turma,
  blocos de avaliação e ocorrências, e conduz o Conselho: indicadores
  quantitativos, alertas de andamento, curva de evolução, ata e
  prontuário com o timbre da escola.
- **Professor de disciplina** faz a avaliação rápida nas suas turmas.
- Acesso por matrícula e PIN, com PIN guardado em hash no servidor e
  permissões conferidas no servidor: Diretor de Turma só vê o
  diagnóstico da sua turma; Secretaria não acessa o qualitativo.

## Demonstração

A demonstração (`index.html`) roda inteira no navegador, com escola,
turmas e pessoas **fictícias** e acessos de teste por perfil
(Coordenação, Diretor de Turma, Secretaria e Professor). Nada sai do
navegador: serve para conhecer o sistema, não para uso real. Tem
restaurar exemplos e backup em JSON para baixar e retomar.

## Instalação

Resumo: copie a planilha-modelo para a conta da sua escola, cole o
frontend no arquivo **Index** e o backend no arquivo `.gs` do Apps
Script da cópia, implante como aplicativo da Web e crie a Coordenação
no primeiro acesso. O passo a passo completo, com o mapa de arquivos e
o teste de fechamento, está em [INSTALAR.md](INSTALAR.md).

## Autoria e colaboração

Criado pelo **Professor Andreilson de Castro**, professor de Geografia
da rede pública. Sem patrocínio e sem anunciantes.

Se o CCD ajudar a sua escola, você pode colaborar voluntariamente pela
capa do projeto em
[escolaemmodulos.com.br](https://escolaemmodulos.com.br) — a
colaboração é opcional e nada fica travado para quem não colabora.
