# CCD — Conselho de Classe Docente — Como instalar na sua escola

O CCD sistematiza o conselho de classe: o Diretor de Turma relata cada
estudante em formulário clicável, a Secretaria lança notas e frequência,
e a Coordenação conduz o diagnóstico, os alertas, a ata e o prontuário
para as famílias. **Cada escola instala a própria cópia e é dona dos
seus dados** — nada fica guardado com o autor.

## Mapa da instalação (leia primeiro)

1. **Planilha-modelo:** https://docs.google.com/spreadsheets/d/1Sd0_L4MMPEIJs_eADfY_yq-JBKcyDI0qeC_vgXnUny0/copy — abra e aceite **Fazer uma cópia**
   para a conta Google da sua escola. É essa cópia que vira o banco de
   dados do seu CCD.
2. Na cópia, abra **Extensões → Apps Script**. Você vai colar dois arquivos:
   - arquivo HTML **Index** ← `planilha/CONSELHO_DE_CLASSE-distribuicao.html`
   - arquivo de código **`.gs`** ← `planilha/CONSELHO-backend-distribuicao.gs`
3. Salve, **implante como aplicativo da Web em nova versão** e abra o
   endereço gerado: no **primeiro acesso**, o próprio sistema pede nome,
   matrícula e PIN para criar a conta da **Coordenação**.

Não precisa editar código nem colar ID de planilha: o backend já vem
preparado para usar a planilha onde ele mora.

## /copy não é /exec

- O endereço da planilha-modelo termina em **`/copy`**: ele **instala** —
  cria a cópia da sua escola.
- O endereço do sistema instalado termina em **`/exec`**: ele **abre** o
  CCD da sua escola no dia a dia. É esse que você divulga para
  Coordenação, Diretores de Turma, professores e Secretaria.
- Nunca troque um pelo outro editando o endereço na mão: `/copy` vem da
  planilha-modelo e `/exec` vem da implantação do Apps Script.

## Antes de autorizar: o que o Google vai mostrar

Na implantação e no primeiro acesso, o Google pede para escolher a conta
e autorizar o aplicativo. Pode aparecer um aviso de aplicativo não
verificado — é esperado em sistemas feitos por professores: clique em
**Avançado** e continue apenas se você chegou aqui pelo link oficial do
Escola em Módulos. As permissões servem para o sistema ler e gravar
**na sua cópia da planilha**; os dados ficam na conta da sua escola.

Conta institucional (escola/rede) pode ser bloqueada pelo administrador
para copiar, implantar ou autorizar. Isso é regra da conta, não erro
seu: as saídas são pedir a liberação ao administrador ou instalar numa
conta Google da escola com permissão para Apps Script.

## Passo a passo

1. Abra o link da planilha-modelo (https://docs.google.com/spreadsheets/d/1Sd0_L4MMPEIJs_eADfY_yq-JBKcyDI0qeC_vgXnUny0/copy) **na conta que será
   dona do sistema** e clique em **Fazer uma cópia**. Confira no Drive
   que a cópia apareceu com o nome esperado.
2. Abra a cópia e vá em **Extensões → Apps Script**.
3. No arquivo HTML **Index**, apague tudo e cole o conteúdo de
   `planilha/CONSELHO_DE_CLASSE-distribuicao.html`.
4. No arquivo de código (`.gs`), apague tudo e cole o conteúdo de
   `planilha/CONSELHO-backend-distribuicao.gs`.
5. Salve os dois arquivos.
6. Clique em **Implantar → Nova implantação → Aplicativo da Web**,
   execute como você (dono da cópia) e libere o acesso para quem vai
   usar na sua escola (domínio da rede, se houver, é o mais seguro).
7. Abra o endereço `/exec` gerado. Como ainda não há Coordenação, a tela
   inicial pede **nome, matrícula e PIN da Coordenação** — crie e entre
   com eles. O sistema cria as abas e os bimestres sozinho.
8. Dentro do sistema, a Coordenação cadastra os demais usuários em
   **Coordenação → Usuários do Sistema** (Diretor de Turma, Professor,
   Secretaria), define o timbre da escola e as atribuições
   professor × turma. A Secretaria cadastra turmas e estudantes — em
   massa, colando a lista — e lança notas e frequência.

Para atualizar depois: cole os arquivos novos nos mesmos lugares, salve
e implante **nova versão** da mesma implantação. Salvar o código sozinho
não atualiza o sistema no ar.

## Quem vê o quê

- **Coordenação:** tudo — usuários, atribuições, blocos de avaliação,
  ocorrências, diagnóstico, ata e prontuários.
- **Diretor de Turma:** avalia os estudantes da sua turma e vê, no
  Conselho, só o diagnóstico e os prontuários da sua turma.
- **Professor de disciplina:** avaliação rápida nas turmas em que é
  atribuído.
- **Secretaria:** estudantes, turmas, disciplinas, notas e frequência —
  sem acesso à avaliação qualitativa.

O PIN de cada usuário fica guardado em hash no servidor; ninguém precisa
abrir a planilha para cadastrar gente.

## Teste curto de fechamento (10 minutos)

1. Entre como Coordenação e confira o selo **passo 15** no cabeçalho.
2. Cadastre um professor de teste, entre com a matrícula e o PIN dele e
   confira que ele vê só a área Docente. Exclua o usuário de teste.
3. Cadastre um Diretor de Turma de teste, atribua ele a uma turma e
   confira o Conselho restrito àquela turma, sem Ata.
4. Como Secretaria, lance a frequência de um estudante abaixo de 75% e
   confira o alerta no prontuário dele.
5. Imprima um prontuário e confira o timbre da sua escola.

Passando os cinco, o CCD está pronto para uso real na sua escola.
