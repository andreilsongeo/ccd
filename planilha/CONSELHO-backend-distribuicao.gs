// ============================================================================
// BACKEND GOOGLE APPS SCRIPT - CCD - CONSELHO DE CLASSE DOCENTE (passo 15: correcoes de distribuicao)
// ============================================================================

// Coloque o ID da sua planilha entre as aspas (ou deixe "" se o script estiver dentro dela)
const ID_PLANILHA = ""; // Distribuicao: deixe vazio. O script mora dentro da copia da planilha-modelo da sua escola e usa a planilha ativa.

function obterPlanilha() {
  try {
    if (ID_PLANILHA && ID_PLANILHA.trim() !== "" && !ID_PLANILHA.includes("COLOQUE_AQUI")) {
      return SpreadsheetApp.openById(ID_PLANILHA.trim());
    }
    return SpreadsheetApp.getActiveSpreadsheet();
  } catch (e) {
    console.error("Erro ao obter planilha: Verifique se o ID_PLANILHA está correto e se você tem permissão de acesso.");
    return null;
  }
}

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('CCD - Conselho de Classe Docente')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function executarAcaoFrontend(payloadString) {
  try {
    if (!payloadString || payloadString === "undefined") {
      return JSON.stringify({ status: "error", message: "Nenhum dado válido recebido pelo servidor." });
    }
    const payload = typeof payloadString === "string" ? JSON.parse(payloadString) : payloadString;
    const resultado = processarRequisicao(payload);
    return JSON.stringify(resultado);
  } catch (err) {
    return JSON.stringify({ status: "error", message: "Erro interno no servidor: " + err.toString() });
  }
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const resultado = processarRequisicao(payload);
    return jsonResponse(resultado);
  } catch (err) {
    return jsonResponse({ status: "error", message: err.toString() });
  }
}

function normalizarTexto(txt) {
  return String(txt || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .trim()
    .toLowerCase();
}

function autenticarUsuario(ss, matricula, senha) {
  const mat = normalizarTexto(matricula);
  const pin = String(senha || "").trim();
  if (!mat || !pin) return null;

  const profs = getSheetData(ss, "Professores");
  const user = profs.find(p =>
    normalizarTexto(p.matricula_prof) === mat &&
    pinConfere(p.matricula_prof, pin, p.senha)
  );
  if (!user) return null;
  if (String(user.senha || "").trim().indexOf("sha256$") !== 0) {
    try { atualizarLinhasPorValor(ss, "Professores", "matricula_prof", user.matricula_prof,
      { senha: hashPin(user.matricula_prof, pin) }); } catch (e) {}
  }

  const pNorm = normalizarTexto(user.perfil || "Professor");
  let perfilPadronizado = "Professor";
  if (pNorm === "coordenacao") perfilPadronizado = "Coordenação";
  else if (pNorm === "secretaria") perfilPadronizado = "Secretaria";
  else if (pNorm === "diretor de turma") perfilPadronizado = "Diretor de Turma";

  return {
    matricula_prof: String(user.matricula_prof).trim(),
    nome_professor: user.nome_professor,
    disciplina: user.disciplina,
    perfil: perfilPadronizado
  };
}


// ===== PASSO 15: PIN EM HASH, ATRIBUICAO E INSTALADOR =====
function hashPin(matricula, pin) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
    "ccd|" + normalizarTexto(matricula) + "|" + String(pin || "").trim(), Utilities.Charset.UTF_8);
  return "sha256$" + bytes.map(b => ("0" + (b & 0xff).toString(16)).slice(-2)).join("");
}
function pinConfere(matricula, pinInformado, pinGuardado) {
  const guardado = String(pinGuardado || "").trim();
  if (guardado.indexOf("sha256$") === 0) return guardado === hashPin(matricula, pinInformado);
  return guardado === String(pinInformado || "").trim(); // legado em texto puro: migra no login
}
function usuarioAtribuido(ss, user, idTurma) {
  if (user.perfil === "Coordenação") return true;
  const idT = String(idTurma || "").trim();
  if (!idT) return false;
  return getSheetData(ss, "Atribuicoes").some(a =>
    normalizarTexto(a.matricula_prof) === normalizarTexto(user.matricula_prof) &&
    String(a.id_turma || "").trim() === idT);
}
const ESTRUTURA_CCD = {
  "Turmas": ["id_turma","nome_turma","turno","diretor_turma_mat","nivel_ensino"],
  "Períodos": ["nome_periodo","ordem"],
  "Professores": ["matricula_prof","nome_professor","disciplina","perfil","senha"],
  "Disciplinas": ["id_disciplina","nome_disciplina","area_conhecimento"],
  "Alunos": ["id_aluno","nome_aluno","id_turma","status_matricula"],
  "Configuracoes": ["parametro","valor"],
  "Atribuicoes": ["matricula_prof","id_turma","funcao_turma"],
  "Respostas": ["id_resposta","timestamp","periodo","matricula_professor","nome_professor","disciplina","id_turma","nome_turma","id_aluno","nome_aluno","alertas_json","academicos_json","comportamentais_json","sociais_json","bullying_json","preconceito_json","relacionamento_json","emocionais_json","cognitivos_json","direitos_humanos_json","encaminhamento_json","observacoes_json","discussao_prioritaria"],
  "Boletim_Secretaria": ["periodo","id_turma","id_aluno","nome_aluno","disciplina","nota_bimestral","faltas_bimestre","aulas_dadas","frequencia_pct","alerta_frequencia"],
  "Frequencia_Secretaria": ["periodo","id_turma","id_aluno","nome_aluno","faltas_bimestre","aulas_dadas","frequencia_pct","alerta"],
  "Ocorrencias_Coordenacao": ["id_ocorrencia","data","periodo","id_turma","id_aluno","nome_aluno","tipo_ocorrencia","papel_estudante","descricao_resumida","encaminhamento"],
  "Ocorrencias_Docentes": ["id_ocorrencia","data","periodo","id_turma","id_aluno","nome_aluno","tipo_ocorrencia","papel_estudante","descricao_resumida","matricula_autor","nome_autor"],
  "Inclusoes_Plenaria": ["id_inclusao","data","periodo","id_turma","id_aluno","nome_aluno","motivo","matricula_autor","nome_autor"]
};
function temCoordenacao(ss) {
  return getSheetData(ss, "Professores").some(p => normalizarTexto(p.perfil) === "coordenacao");
}

function garantirAba(ss, nomeAba, cabecalhos) {
  let sheet = ss.getSheetByName(nomeAba);
  if (!sheet) {
    sheet = ss.insertSheet(nomeAba);
    sheet.appendRow(cabecalhos);
  }
  return sheet;
}

// Localiza a coluna pelo nome do cabecalho (a ordem das colunas pode variar)
function indiceColuna(cabecalhos, nome) {
  for (let i = 0; i < cabecalhos.length; i++) {
    if (String(cabecalhos[i] || "").trim() === nome) return i;
  }
  return -1;
}

// Apaga as linhas em que a coluna indicada tem o valor dado. Devolve quantas.
function apagarLinhasPorValor(ss, nomeAba, coluna, valor) {
  const sheet = ss.getSheetByName(nomeAba);
  if (!sheet || sheet.getLastRow() < 2) return 0;
  const valores = sheet.getDataRange().getValues();
  const idx = indiceColuna(valores[0], coluna);
  if (idx < 0) return 0;
  const restantes = [valores[0]];
  let apagadas = 0;
  for (let i = 1; i < valores.length; i++) {
    if (String(valores[i][idx] || "").trim() === String(valor).trim()) apagadas++;
    else restantes.push(valores[i]);
  }
  if (!apagadas) return 0;
  sheet.clearContents();
  sheet.getRange(1, 1, restantes.length, restantes[0].length).setValues(restantes);
  return apagadas;
}

// Atualiza campos das linhas em que a coluna indicada tem o valor dado.
// campos: { nome_da_coluna: novo_valor }. Devolve quantas linhas mudaram.
function atualizarLinhasPorValor(ss, nomeAba, coluna, valor, campos) {
  const sheet = ss.getSheetByName(nomeAba);
  if (!sheet || sheet.getLastRow() < 2) return 0;
  const valores = sheet.getDataRange().getValues();
  const idx = indiceColuna(valores[0], coluna);
  if (idx < 0) return 0;
  const indicesCampos = Object.keys(campos)
    .map(nome => ({ idx: indiceColuna(valores[0], nome), valor: campos[nome] }))
    .filter(c => c.idx >= 0);
  if (!indicesCampos.length) return 0;
  let mudadas = 0;
  for (let i = 1; i < valores.length; i++) {
    if (String(valores[i][idx] || "").trim() !== String(valor).trim()) continue;
    indicesCampos.forEach(c => { valores[i][c.idx] = c.valor; });
    mudadas++;
  }
  if (mudadas) sheet.getRange(1, 1, valores.length, valores[0].length).setValues(valores);
  return mudadas;
}

// Versoes em lote dos ajudantes acima: varios valores de uma vez, uma
// leitura e uma escrita por aba.
function apagarLinhasPorValores(ss, nomeAba, coluna, valoresBuscados) {
  const sheet = ss.getSheetByName(nomeAba);
  if (!sheet || sheet.getLastRow() < 2) return 0;
  const buscados = new Set((valoresBuscados || []).map(v => String(v).trim()));
  const valores = sheet.getDataRange().getValues();
  const idx = indiceColuna(valores[0], coluna);
  if (idx < 0) return 0;
  const restantes = [valores[0]];
  let apagadas = 0;
  for (let i = 1; i < valores.length; i++) {
    if (buscados.has(String(valores[i][idx] || "").trim())) apagadas++;
    else restantes.push(valores[i]);
  }
  if (!apagadas) return 0;
  sheet.clearContents();
  sheet.getRange(1, 1, restantes.length, restantes[0].length).setValues(restantes);
  return apagadas;
}

function atualizarLinhasPorValores(ss, nomeAba, coluna, valoresBuscados, campos) {
  const sheet = ss.getSheetByName(nomeAba);
  if (!sheet || sheet.getLastRow() < 2) return 0;
  const buscados = new Set((valoresBuscados || []).map(v => String(v).trim()));
  const valores = sheet.getDataRange().getValues();
  const idx = indiceColuna(valores[0], coluna);
  if (idx < 0) return 0;
  const indicesCampos = Object.keys(campos)
    .map(nome => ({ idx: indiceColuna(valores[0], nome), valor: campos[nome] }))
    .filter(c => c.idx >= 0);
  if (!indicesCampos.length) return 0;
  let mudadas = 0;
  for (let i = 1; i < valores.length; i++) {
    if (!buscados.has(String(valores[i][idx] || "").trim())) continue;
    indicesCampos.forEach(c => { valores[i][c.idx] = c.valor; });
    mudadas++;
  }
  if (mudadas) sheet.getRange(1, 1, valores.length, valores[0].length).setValues(valores);
  return mudadas;
}

// Monta linhas novas na ordem real dos cabecalhos da aba. Sem isso, uma aba
// com as colunas em outra ordem (ex.: area_conhecimento antes de
// nome_disciplina) recebia os valores trocados.
function acrescentarLinhasPorCabecalhos(sheet, listaCampos) {
  if (!sheet || !listaCampos || !listaCampos.length) return 0;
  const largura = Math.max(sheet.getLastColumn(), 1);
  const cabecalhos = sheet.getRange(1, 1, 1, largura).getValues()[0];
  const linhas = listaCampos.map(campos => cabecalhos.map(h => {
    const nome = String(h || "").trim();
    return Object.prototype.hasOwnProperty.call(campos, nome) ? campos[nome] : "";
  }));
  sheet.getRange(sheet.getLastRow() + 1, 1, linhas.length, cabecalhos.length).setValues(linhas);
  return linhas.length;
}

function processarRequisicao(payload) {
  try {
    const action = payload.action;
    const ss = obterPlanilha();
    if (!ss) {
      return { status: "error", message: "Planilha não encontrada. Verifique o ID_PLANILHA no Código.gs." };
    }

    if (action === "statusInstalacao") {
      return { status: "ok", precisaInstalacao: !temCoordenacao(ss) };
    }
    if (action === "setupPrimeiraCoordenacao") {
      if (temCoordenacao(ss)) {
        return { status: "error", message: "Este sistema já tem uma Coordenação cadastrada. Entre com matrícula e PIN." };
      }
      const matSetup = String(payload.matricula_prof || "").trim();
      const nomeSetup = String(payload.nome_professor || "").trim();
      const pinSetup = String(payload.senha || "").trim();
      if (!matSetup || !nomeSetup || pinSetup.length < 4) {
        return { status: "error", message: "Informe matrícula, nome e um PIN com pelo menos 4 caracteres." };
      }
      Object.keys(ESTRUTURA_CCD).forEach(nomeAba => garantirAba(ss, nomeAba, ESTRUTURA_CCD[nomeAba]));
      if (getSheetData(ss, "Períodos").length === 0) {
        const shP = ss.getSheetByName("Períodos");
        ["1º Bimestre","2º Bimestre","3º Bimestre","4º Bimestre"].forEach((p, i) => shP.appendRow([p, i + 1]));
      }
      const confs = getSheetData(ss, "Configuracoes");
      const shC = ss.getSheetByName("Configuracoes");
      if (!confs.some(c => String(c.parametro).trim() === "periodo_ativo")) shC.appendRow(["periodo_ativo", "1º Bimestre"]);
      if (!confs.some(c => String(c.parametro).trim() === "media_aprovacao")) shC.appendRow(["media_aprovacao", 6]);
      if (getSheetData(ss, "Professores").some(u => normalizarTexto(u.matricula_prof) === normalizarTexto(matSetup))) {
        return { status: "error", message: "Já existe usuário com essa matrícula." };
      }
      acrescentarLinhasPorCabecalhos(ss.getSheetByName("Professores"), [{
        matricula_prof: matSetup, nome_professor: nomeSetup,
        disciplina: String(payload.disciplina || "").trim(),
        perfil: "Coordenação", senha: hashPin(matSetup, pinSetup)
      }]);
      return { status: "ok" };
    }

    const matAuth = payload._authMat || payload.matricula;
    const senhaAuth = payload._authSenha || payload.senha;
    const user = autenticarUsuario(ss, matAuth, senhaAuth);

    if (!user) {
      return { status: "error", message: "Matrícula ou PIN incorretos ou sessão expirada." };
    }

    if (action === "login" || action === "refreshData") {
      const data = buildFilteredData(ss, user);
      return { status: "ok", user: user, data: data };
    }

    if (action === "saveAvaliacao") {
      if (user.perfil === "Secretaria") {
        return { status: "error", message: "Perfil Secretaria não possui permissão para avaliações docentes." };
      }
      if (!usuarioAtribuido(ss, user, payload.id_turma)) {
        return { status: "error", message: "Você não é atribuído a esta turma. Peça à Coordenação para conferir suas atribuições." };
      }

      const sheet = ss.getSheetByName("Respostas");
      if (!sheet) return { status: "error", message: "Aba 'Respostas' não encontrada na planilha." };

      const idResp = "RESP_" + new Date().getTime();
      const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm:ss");
      const discPrio = (payload.encaminhamento && payload.encaminhamento["Discutir prioritariamente no Conselho?"]) || "Não";

      sheet.appendRow([
        idResp,
        timestamp,
        payload.periodo || "",
        user.matricula_prof,
        user.nome_professor,
        user.disciplina,
        payload.id_turma || "",
        payload.nome_turma || "",
        payload.id_aluno || "",
        payload.nome_aluno || "",
        JSON.stringify(payload.alertas || []),
        JSON.stringify(payload.academicos || {}),
        JSON.stringify(payload.comportamentais || {}),
        JSON.stringify(payload.sociais || {}),
        JSON.stringify(payload.bullying || {}),
        JSON.stringify(payload.preconceito || {}),
        JSON.stringify(payload.relacionamento || {}),
        JSON.stringify(payload.emocionais || {}),
        JSON.stringify(payload.cognitivos || {}),
        JSON.stringify(payload.direitos_humanos || {}),
        JSON.stringify(payload.encaminhamento || {}),
        JSON.stringify(payload.observacoes || {}),
        discPrio
      ]);

      return { status: "ok", id_resposta: idResp };
    }

    if (action === "saveBoletimLote") {
      if (user.perfil !== "Secretaria" && user.perfil !== "Coordenação") {
        return { status: "error", message: "Acesso restrito à Secretaria e Coordenação." };
      }

      const sheet = ss.getSheetByName("Boletim_Secretaria");
      if (!sheet) return { status: "error", message: "Aba 'Boletim_Secretaria' não encontrada." };

      const values = sheet.getDataRange().getValues();
      const colPeriodo = indiceColuna(values[0], "periodo");
      const colTurmaBol = indiceColuna(values[0], "id_turma");
      const colAlunoBol = indiceColuna(values[0], "id_aluno");
      const colDisciplinaBol = indiceColuna(values[0], "disciplina");
      const periodo = String(payload.periodo || "").trim();
      const idTurma = String(payload.id_turma || "").trim();
      const disciplina = String(payload.disciplina || "").trim();
      const registros = payload.registros || [];

      registros.forEach(reg => {
        const idAluno = String(reg.id_aluno).trim();
        const nota = Number(reg.nota_bimestral);
        const faltas = Number(reg.faltas_bimestre);
        const aulas = Number(reg.aulas_dadas);
        const freq = aulas > 0 ? (aulas - faltas) / aulas : 1;
        const alerta = freq < 0.75 ? "CRÍTICO (<75%)" : (freq < 0.85 ? "ATENÇÃO" : "REGULAR");

        let updated = false;
        for (let i = 1; i < values.length; i++) {
          if (
            String(values[i][colPeriodo]).trim() === periodo &&
            String(values[i][colTurmaBol]).trim() === idTurma &&
            String(values[i][colAlunoBol]).trim() === idAluno &&
            String(values[i][colDisciplinaBol]).trim() === disciplina
          ) {
            const camposBol = {
              nota_bimestral: nota, faltas_bimestre: faltas, aulas_dadas: aulas,
              frequencia_pct: freq, alerta_frequencia: alerta
            };
            Object.keys(camposBol).forEach(nome => {
              const idxCol = indiceColuna(values[0], nome);
              if (idxCol >= 0) sheet.getRange(i + 1, idxCol + 1).setValue(camposBol[nome]);
            });
            updated = true;
            break;
          }
        }
        if (!updated) {
          acrescentarLinhasPorCabecalhos(sheet, [{
            periodo: periodo, id_turma: idTurma, id_aluno: idAluno,
            nome_aluno: reg.nome_aluno, disciplina: disciplina,
            nota_bimestral: nota, faltas_bimestre: faltas, aulas_dadas: aulas,
            frequencia_pct: freq, alerta_frequencia: alerta
          }]);
        }
      });

      return { status: "ok" };
    }

    if (action === "importBoletimOficial") {
      if (user.perfil !== "Secretaria" && user.perfil !== "Coordenação") {
        return { status: "error", message: "Acesso restrito à Secretaria e Coordenação." };
      }
      const idTurmaImp = String(payload.id_turma || "").trim();
      const registrosImp = payload.registros || [];
      if (!idTurmaImp || !registrosImp.length) {
        return { status: "error", message: "Nenhuma nota para importar." };
      }
      if (registrosImp.length > 5000) {
        return { status: "error", message: "Arquivo grande demais para uma importação só." };
      }
      // Cadastro automatico opcional: estudante da planilha que ainda nao
      // esta na turma de destino entra com o nome como veio no arquivo.
      // Nome ja existente na turma nao duplica.
      const sheetAlunosImp = ss.getSheetByName("Alunos");
      if (!sheetAlunosImp) return { status: "error", message: "Aba 'Alunos' não encontrada." };
      const alunosImp = {};
      const idsPorNomeImp = {};
      getSheetData(ss, "Alunos").forEach(a => {
        if (String(a.id_turma || "").trim() === idTurmaImp) {
          alunosImp[String(a.id_aluno || "").trim()] = a.nome_aluno || "";
          const chaveNome = normalizarTexto(a.nome_aluno);
          if (!idsPorNomeImp[chaveNome]) idsPorNomeImp[chaveNome] = String(a.id_aluno || "").trim();
        }
      });
      let alunosCriados = 0;
      const nomesParaCriar = payload.criar_alunos || [];
      if (nomesParaCriar.length > 500) {
        return { status: "error", message: "Estudantes demais para cadastrar de uma vez." };
      }
      const baseIdImp = new Date().getTime();
      const novosAlunosImp = [];
      nomesParaCriar.forEach((nomeBruto, idx) => {
        const nomeNovo = String(nomeBruto || "").trim();
        const chaveNome = normalizarTexto(nomeNovo);
        if (!nomeNovo || idsPorNomeImp[chaveNome]) return;
        const idNovo = "ALU_IMP_" + baseIdImp + "_" + idx;
        idsPorNomeImp[chaveNome] = idNovo;
        alunosImp[idNovo] = nomeNovo;
        novosAlunosImp.push({ id_aluno: idNovo, nome_aluno: nomeNovo, id_turma: idTurmaImp, status_matricula: "Cursando" });
        alunosCriados++;
      });
      acrescentarLinhasPorCabecalhos(sheetAlunosImp, novosAlunosImp);
      // Cadastro automatico opcional das disciplinas da planilha, com a
      // area do conhecimento conferida na previa. Nome existente nao duplica.
      const sheetDisciplinasImp = garantirAba(ss, "Disciplinas", ["nome_disciplina", "area_conhecimento"]);
      const disciplinasImp = {};
      getSheetData(ss, "Disciplinas").forEach(d => {
        if (d.nome_disciplina) disciplinasImp[normalizarTexto(d.nome_disciplina)] = d.nome_disciplina;
      });
      let disciplinasCriadas = 0;
      const disciplinasParaCriar = payload.criar_disciplinas || [];
      if (disciplinasParaCriar.length > 100) {
        return { status: "error", message: "Disciplinas demais para cadastrar de uma vez." };
      }
      const novasDisciplinasImp = [];
      disciplinasParaCriar.forEach(d => {
        const nomeDisciplina = String((d && d.nome) || "").trim();
        const chaveDisciplina = normalizarTexto(nomeDisciplina);
        if (!nomeDisciplina || disciplinasImp[chaveDisciplina]) return;
        disciplinasImp[chaveDisciplina] = nomeDisciplina;
        novasDisciplinasImp.push({ nome_disciplina: nomeDisciplina, area_conhecimento: String((d && d.area) || "").trim() });
        disciplinasCriadas++;
      });
      acrescentarLinhasPorCabecalhos(sheetDisciplinasImp, novasDisciplinasImp);
      const sheetImp = garantirAba(ss, "Boletim_Secretaria",
        ["periodo", "id_turma", "id_aluno", "nome_aluno", "disciplina", "nota_bimestral", "faltas_bimestre", "aulas_dadas", "frequencia_pct", "alerta_frequencia"]);
      const valoresImp = sheetImp.getDataRange().getValues();
      const colPeriodoImp = indiceColuna(valoresImp[0], "periodo");
      const colTurmaImp = indiceColuna(valoresImp[0], "id_turma");
      const colAlunoImp = indiceColuna(valoresImp[0], "id_aluno");
      const colDisciplinaImp = indiceColuna(valoresImp[0], "disciplina");
      const colNotaImp = indiceColuna(valoresImp[0], "nota_bimestral");
      const indiceImp = {};
      for (let i = 1; i < valoresImp.length; i++) {
        const chave = [valoresImp[i][colPeriodoImp], valoresImp[i][colTurmaImp], valoresImp[i][colAlunoImp], normalizarTexto(valoresImp[i][colDisciplinaImp])].join("|");
        indiceImp[chave] = i;
      }
      let inseridos = 0, atualizados = 0, ignorados = 0;
      const novasLinhas = [];
      registrosImp.forEach(reg => {
        const periodoImp = String(reg.periodo || "").trim();
        let idAlunoImp = String(reg.id_aluno || "").trim();
        if (!alunosImp[idAlunoImp]) idAlunoImp = idsPorNomeImp[normalizarTexto(reg.nome_aluno)] || "";
        const disciplinaImp = disciplinasImp[normalizarTexto(reg.disciplina)];
        const notaImp = Number(reg.nota);
        if (!periodoImp || !alunosImp[idAlunoImp] || !disciplinaImp || isNaN(notaImp) || notaImp < 0 || notaImp > 10) {
          ignorados++;
          return;
        }
        const chave = [periodoImp, idTurmaImp, idAlunoImp, normalizarTexto(disciplinaImp)].join("|");
        if (indiceImp[chave] !== undefined) {
          // Atualiza so a nota: faltas, aulas e frequencia ja lancadas ficam
          if (colNotaImp >= 0) valoresImp[indiceImp[chave]][colNotaImp] = notaImp;
          atualizados++;
        } else {
          indiceImp[chave] = valoresImp.length + novasLinhas.length;
          novasLinhas.push({
            periodo: periodoImp, id_turma: idTurmaImp, id_aluno: idAlunoImp,
            nome_aluno: alunosImp[idAlunoImp], disciplina: disciplinaImp,
            nota_bimestral: notaImp, faltas_bimestre: 0, aulas_dadas: 0,
            frequencia_pct: "", alerta_frequencia: "SEM FREQUÊNCIA"
          });
          inseridos++;
        }
      });
      if (valoresImp.length > 1) {
        sheetImp.getRange(1, 1, valoresImp.length, valoresImp[0].length).setValues(valoresImp);
      }
      acrescentarLinhasPorCabecalhos(sheetImp, novasLinhas);
      return { status: "ok", alunos_criados: alunosCriados, disciplinas_criadas: disciplinasCriadas, inseridos: inseridos, atualizados: atualizados, ignorados: ignorados };
    }

    if (action === "saveAluno") {
      if (user.perfil !== "Secretaria" && user.perfil !== "Coordenação") {
        return { status: "error", message: "Acesso restrito à Secretaria e Coordenação." };
      }

      const sheet = ss.getSheetByName("Alunos");
      if (!sheet) return { status: "error", message: "Aba 'Alunos' não encontrada." };

      const values = sheet.getDataRange().getValues();
      const idAluno = payload.id_aluno ? String(payload.id_aluno).trim() : ("ALU_" + String(values.length).padStart(3, '0') + "_" + new Date().getTime().toString().slice(-3));

      const jaExisteAluno = values.slice(1).some(linha =>
        String(linha[indiceColuna(values[0], "id_aluno")] || "").trim() === idAluno);
      if (jaExisteAluno) {
        atualizarLinhasPorValor(ss, "Alunos", "id_aluno", idAluno, {
          nome_aluno: payload.nome_aluno, id_turma: payload.id_turma,
          status_matricula: payload.status_matricula || "Cursando"
        });
        return { status: "ok", id_aluno: idAluno };
      }

      acrescentarLinhasPorCabecalhos(sheet, [{
        id_aluno: idAluno, nome_aluno: payload.nome_aluno,
        id_turma: payload.id_turma, status_matricula: payload.status_matricula || "Cursando"
      }]);
      return { status: "ok", id_aluno: idAluno };
    }

    if (action === "updateAluno") {
      // Editar estudante e/ou reenturmar. O historico acompanha: nome e
      // turma sao atualizados tambem em notas, avaliacoes e ocorrencias.
      if (user.perfil !== "Secretaria" && user.perfil !== "Coordenação") {
        return { status: "error", message: "Acesso restrito à Secretaria e Coordenação." };
      }
      const idAlunoUp = String(payload.id_aluno || "").trim();
      const nomeUp = String(payload.nome_aluno || "").trim();
      const idTurmaUp = String(payload.id_turma || "").trim();
      const statusUp = String(payload.status_matricula || "Cursando").trim();
      if (!idAlunoUp || !nomeUp || !idTurmaUp) {
        return { status: "error", message: "Nome e turma do estudante são obrigatórios." };
      }
      const turmasUp = getSheetData(ss, "Turmas");
      const turmaDestino = turmasUp.find(t => String(t.id_turma || "").trim() === idTurmaUp);
      if (!turmaDestino) return { status: "error", message: "Turma de destino não encontrada." };
      const alunosUp = getSheetData(ss, "Alunos");
      const alunoAtual = alunosUp.find(a => String(a.id_aluno || "").trim() === idAlunoUp);
      if (!alunoAtual) return { status: "error", message: "Estudante não encontrado." };
      const duplicado = alunosUp.some(a =>
        String(a.id_aluno || "").trim() !== idAlunoUp &&
        String(a.id_turma || "").trim() === idTurmaUp &&
        normalizarTexto(a.nome_aluno) === normalizarTexto(nomeUp));
      if (duplicado) {
        return { status: "error", message: "Já existe um estudante com esse nome na turma de destino." };
      }
      const reenturmado = String(alunoAtual.id_turma || "").trim() !== idTurmaUp;
      atualizarLinhasPorValor(ss, "Alunos", "id_aluno", idAlunoUp,
        { nome_aluno: nomeUp, id_turma: idTurmaUp, status_matricula: statusUp });
      atualizarLinhasPorValor(ss, "Boletim_Secretaria", "id_aluno", idAlunoUp,
        { nome_aluno: nomeUp, id_turma: idTurmaUp });
      atualizarLinhasPorValor(ss, "Respostas", "id_aluno", idAlunoUp,
        { nome_aluno: nomeUp, id_turma: idTurmaUp, nome_turma: turmaDestino.nome_turma || "" });
      atualizarLinhasPorValor(ss, "Ocorrencias_Coordenacao", "id_aluno", idAlunoUp,
        { nome_aluno: nomeUp, id_turma: idTurmaUp });
      atualizarLinhasPorValor(ss, "Ocorrencias_Docentes", "id_aluno", idAlunoUp,
        { nome_aluno: nomeUp, id_turma: idTurmaUp });
      atualizarLinhasPorValor(ss, "Inclusoes_Plenaria", "id_aluno", idAlunoUp,
        { nome_aluno: nomeUp, id_turma: idTurmaUp });
      return { status: "ok", reenturmado: reenturmado };
    }

    if (action === "deleteAluno") {
      // Exclui o cadastro e todo o historico do estudante no CDD.
      if (user.perfil !== "Secretaria" && user.perfil !== "Coordenação") {
        return { status: "error", message: "Acesso restrito à Secretaria e Coordenação." };
      }
      const idAlunoDel = String(payload.id_aluno || "").trim();
      if (!idAlunoDel) return { status: "error", message: "Estudante não informado." };
      let apagados = 0;
      ["Alunos", "Boletim_Secretaria", "Respostas", "Ocorrencias_Coordenacao", "Ocorrencias_Docentes", "Inclusoes_Plenaria"]
        .forEach(aba => { apagados += apagarLinhasPorValor(ss, aba, "id_aluno", idAlunoDel); });
      if (!apagados) return { status: "error", message: "Estudante não encontrado." };
      return { status: "ok", registros_apagados: apagados };
    }

    if (action === "updateAlunosLote") {
      // Alteracao em massa: reenturmar e/ou mudar a situacao dos selecionados.
      // Na reenturmacao, quem ja tem nome igual na turma de destino fica de
      // fora e entra na contagem de ignorados; o historico acompanha os demais.
      if (user.perfil !== "Secretaria" && user.perfil !== "Coordenação") {
        return { status: "error", message: "Acesso restrito à Secretaria e Coordenação." };
      }
      const idsLote = (payload.ids_alunos || []).map(id => String(id).trim()).filter(Boolean);
      if (!idsLote.length) return { status: "error", message: "Nenhum estudante selecionado." };
      if (idsLote.length > 1000) return { status: "error", message: "Estudantes demais para uma alteração só." };
      const idTurmaLote = String(payload.id_turma || "").trim();
      const statusLote = String(payload.status_matricula || "").trim();
      if (!idTurmaLote && !statusLote) return { status: "error", message: "Nada para alterar." };

      const alunosLote = getSheetData(ss, "Alunos");
      const selecionados = alunosLote.filter(a => idsLote.includes(String(a.id_aluno || "").trim()));
      let idsValidos = selecionados.map(a => String(a.id_aluno || "").trim());
      let ignoradosLote = idsLote.length - selecionados.length;
      let turmaDestinoLote = null;

      if (idTurmaLote) {
        turmaDestinoLote = getSheetData(ss, "Turmas")
          .find(t => String(t.id_turma || "").trim() === idTurmaLote);
        if (!turmaDestinoLote) return { status: "error", message: "Turma de destino não encontrada." };
        const nomesDestino = new Set(alunosLote
          .filter(a => String(a.id_turma || "").trim() === idTurmaLote && !idsLote.includes(String(a.id_aluno || "").trim()))
          .map(a => normalizarTexto(a.nome_aluno)));
        const nomesSelecionados = new Set();
        idsValidos = [];
        selecionados.forEach(a => {
          const chaveNome = normalizarTexto(a.nome_aluno);
          if (String(a.id_turma || "").trim() !== idTurmaLote &&
              (nomesDestino.has(chaveNome) || nomesSelecionados.has(chaveNome))) {
            ignoradosLote++;
            return;
          }
          nomesSelecionados.add(chaveNome);
          idsValidos.push(String(a.id_aluno || "").trim());
        });
      }

      if (idsValidos.length) {
        const camposAluno = {};
        if (idTurmaLote) camposAluno.id_turma = idTurmaLote;
        if (statusLote) camposAluno.status_matricula = statusLote;
        atualizarLinhasPorValores(ss, "Alunos", "id_aluno", idsValidos, camposAluno);
        if (idTurmaLote) {
          atualizarLinhasPorValores(ss, "Boletim_Secretaria", "id_aluno", idsValidos, { id_turma: idTurmaLote });
          atualizarLinhasPorValores(ss, "Respostas", "id_aluno", idsValidos,
            { id_turma: idTurmaLote, nome_turma: turmaDestinoLote.nome_turma || "" });
          atualizarLinhasPorValores(ss, "Ocorrencias_Coordenacao", "id_aluno", idsValidos, { id_turma: idTurmaLote });
          atualizarLinhasPorValores(ss, "Ocorrencias_Docentes", "id_aluno", idsValidos, { id_turma: idTurmaLote });
          atualizarLinhasPorValores(ss, "Inclusoes_Plenaria", "id_aluno", idsValidos, { id_turma: idTurmaLote });
        }
      }
      return { status: "ok", atualizados: idsValidos.length, ignorados: ignoradosLote };
    }

    if (action === "deleteAlunosLote") {
      // Exclusao em massa: cadastro e historico de todos os selecionados.
      if (user.perfil !== "Secretaria" && user.perfil !== "Coordenação") {
        return { status: "error", message: "Acesso restrito à Secretaria e Coordenação." };
      }
      const idsDelLote = (payload.ids_alunos || []).map(id => String(id).trim()).filter(Boolean);
      if (!idsDelLote.length) return { status: "error", message: "Nenhum estudante selecionado." };
      if (idsDelLote.length > 1000) return { status: "error", message: "Estudantes demais para uma exclusão só." };
      const existentesDel = getSheetData(ss, "Alunos")
        .filter(a => idsDelLote.includes(String(a.id_aluno || "").trim())).length;
      let apagadosLote = 0;
      ["Alunos", "Boletim_Secretaria", "Respostas", "Ocorrencias_Coordenacao", "Ocorrencias_Docentes", "Inclusoes_Plenaria"]
        .forEach(aba => { apagadosLote += apagarLinhasPorValores(ss, aba, "id_aluno", idsDelLote); });
      return { status: "ok", excluidos: existentesDel, registros_apagados: apagadosLote };
    }

    if (action === "saveTurma") {
      // Criar ou editar turma (nome e nivel de ensino).
      if (user.perfil !== "Secretaria" && user.perfil !== "Coordenação") {
        return { status: "error", message: "Acesso restrito à Secretaria e Coordenação." };
      }
      const nomeTurma = String(payload.nome_turma || "").trim();
      const nivelTurma = String(payload.nivel_ensino || "Fundamental").trim();
      const idTurmaSave = String(payload.id_turma || "").trim();
      if (!nomeTurma) return { status: "error", message: "O nome da turma é obrigatório." };
      const sheetTurmas = garantirAba(ss, "Turmas", ["id_turma", "nome_turma", "nivel_ensino"]);
      const turmasSave = getSheetData(ss, "Turmas");
      const nomeDuplicado = turmasSave.some(t =>
        String(t.id_turma || "").trim() !== idTurmaSave &&
        normalizarTexto(t.nome_turma) === normalizarTexto(nomeTurma));
      if (nomeDuplicado) return { status: "error", message: "Já existe uma turma com esse nome." };
      if (idTurmaSave) {
        const existe = turmasSave.some(t => String(t.id_turma || "").trim() === idTurmaSave);
        if (!existe) return { status: "error", message: "Turma não encontrada." };
        atualizarLinhasPorValor(ss, "Turmas", "id_turma", idTurmaSave,
          { nome_turma: nomeTurma, nivel_ensino: nivelTurma });
        atualizarLinhasPorValor(ss, "Respostas", "id_turma", idTurmaSave, { nome_turma: nomeTurma });
        return { status: "ok", id_turma: idTurmaSave };
      }
      const novoIdTurma = "TURMA_" + new Date().getTime();
      const cabecalhosTurma = sheetTurmas.getRange(1, 1, 1, Math.max(sheetTurmas.getLastColumn(), 3)).getValues()[0];
      const novaLinhaTurma = cabecalhosTurma.map(h => {
        const nome = String(h || "").trim();
        if (nome === "id_turma") return novoIdTurma;
        if (nome === "nome_turma") return nomeTurma;
        if (nome === "nivel_ensino") return nivelTurma;
        return "";
      });
      sheetTurmas.appendRow(novaLinhaTurma);
      return { status: "ok", id_turma: novoIdTurma };
    }

    if (action === "deleteTurma") {
      // So exclui turma vazia; atribuicoes docentes dela sao removidas junto.
      if (user.perfil !== "Secretaria" && user.perfil !== "Coordenação") {
        return { status: "error", message: "Acesso restrito à Secretaria e Coordenação." };
      }
      const idTurmaDel = String(payload.id_turma || "").trim();
      if (!idTurmaDel) return { status: "error", message: "Turma não informada." };
      const alunosNaTurma = getSheetData(ss, "Alunos")
        .filter(a => String(a.id_turma || "").trim() === idTurmaDel).length;
      if (alunosNaTurma > 0) {
        return { status: "error", message: "A turma ainda tem " + alunosNaTurma + " estudante(s). Reenturme ou exclua os estudantes antes." };
      }
      const atribuicoesApagadas = apagarLinhasPorValor(ss, "Atribuicoes", "id_turma", idTurmaDel);
      const turmasApagadas = apagarLinhasPorValor(ss, "Turmas", "id_turma", idTurmaDel);
      if (!turmasApagadas) return { status: "error", message: "Turma não encontrada." };
      return { status: "ok", atribuicoes_apagadas: atribuicoesApagadas };
    }

    if (action === "updateTurmasLote") {
      // Alteracao em massa de turmas: nivel de ensino dos selecionados.
      if (user.perfil !== "Secretaria" && user.perfil !== "Coordenação") {
        return { status: "error", message: "Acesso restrito à Secretaria e Coordenação." };
      }
      const idsTurmasLote = (payload.ids_turmas || []).map(id => String(id).trim()).filter(Boolean);
      const nivelLote = String(payload.nivel_ensino || "").trim();
      if (!idsTurmasLote.length || !nivelLote) return { status: "error", message: "Nada para alterar." };
      const existentesTurmas = getSheetData(ss, "Turmas")
        .filter(t => idsTurmasLote.includes(String(t.id_turma || "").trim())).length;
      atualizarLinhasPorValores(ss, "Turmas", "id_turma", idsTurmasLote, { nivel_ensino: nivelLote });
      return { status: "ok", atualizadas: existentesTurmas };
    }

    if (action === "deleteTurmasLote") {
      // Exclusao em massa de turmas: so as vazias saem; as com estudantes
      // sao contadas como ignoradas. Atribuicoes das excluidas saem junto.
      if (user.perfil !== "Secretaria" && user.perfil !== "Coordenação") {
        return { status: "error", message: "Acesso restrito à Secretaria e Coordenação." };
      }
      const idsTurmasDel = (payload.ids_turmas || []).map(id => String(id).trim()).filter(Boolean);
      if (!idsTurmasDel.length) return { status: "error", message: "Nenhuma turma selecionada." };
      const turmasComAlunos = new Set(getSheetData(ss, "Alunos")
        .map(a => String(a.id_turma || "").trim()));
      const turmasExistentes = new Set(getSheetData(ss, "Turmas")
        .map(t => String(t.id_turma || "").trim()));
      const idsExcluiveis = idsTurmasDel.filter(id => turmasExistentes.has(id) && !turmasComAlunos.has(id));
      const ignoradasTurmas = idsTurmasDel.length - idsExcluiveis.length;
      let atribuicoesApagadasLote = 0;
      if (idsExcluiveis.length) {
        atribuicoesApagadasLote = apagarLinhasPorValores(ss, "Atribuicoes", "id_turma", idsExcluiveis);
        apagarLinhasPorValores(ss, "Turmas", "id_turma", idsExcluiveis);
      }
      return { status: "ok", excluidas: idsExcluiveis.length, ignoradas: ignoradasTurmas, atribuicoes_apagadas: atribuicoesApagadasLote };
    }

    if (action === "updateDisciplina") {
      // Editar disciplina: renomear atualiza notas, avaliacoes e o cadastro
      // dos professores que apontam para o nome antigo.
      if (user.perfil !== "Secretaria" && user.perfil !== "Coordenação") {
        return { status: "error", message: "Acesso restrito à Secretaria e Coordenação." };
      }
      const nomeAtualDisc = String(payload.nome_atual || "").trim();
      const nomeNovoDisc = String(payload.nome_disciplina || "").trim();
      const areaDisc = String(payload.area_conhecimento || "").trim();
      if (!nomeAtualDisc || !nomeNovoDisc) return { status: "error", message: "O nome da disciplina é obrigatório." };
      const disciplinasUp = getSheetData(ss, "Disciplinas");
      const disciplinaAtual = disciplinasUp.find(d => String(d.nome_disciplina || "").trim() === nomeAtualDisc);
      if (!disciplinaAtual) return { status: "error", message: "Disciplina não encontrada." };
      const duplicadaDisc = disciplinasUp.some(d =>
        String(d.nome_disciplina || "").trim() !== nomeAtualDisc &&
        normalizarTexto(d.nome_disciplina) === normalizarTexto(nomeNovoDisc));
      if (duplicadaDisc) return { status: "error", message: "Já existe uma disciplina com esse nome." };
      atualizarLinhasPorValor(ss, "Disciplinas", "nome_disciplina", nomeAtualDisc,
        { nome_disciplina: nomeNovoDisc, area_conhecimento: areaDisc });
      if (nomeNovoDisc !== nomeAtualDisc) {
        atualizarLinhasPorValor(ss, "Boletim_Secretaria", "disciplina", nomeAtualDisc, { disciplina: nomeNovoDisc });
        atualizarLinhasPorValor(ss, "Respostas", "disciplina", nomeAtualDisc, { disciplina: nomeNovoDisc });
        atualizarLinhasPorValor(ss, "Professores", "disciplina", nomeAtualDisc, { disciplina: nomeNovoDisc });
      }
      return { status: "ok" };
    }

    if (action === "deleteDisciplina") {
      // Exclui o cadastro da disciplina e as notas lancadas nela.
      if (user.perfil !== "Secretaria" && user.perfil !== "Coordenação") {
        return { status: "error", message: "Acesso restrito à Secretaria e Coordenação." };
      }
      const nomeDelDisc = String(payload.nome_disciplina || "").trim();
      if (!nomeDelDisc) return { status: "error", message: "Disciplina não informada." };
      const notasApagadas = apagarLinhasPorValor(ss, "Boletim_Secretaria", "disciplina", nomeDelDisc);
      const cadastroApagado = apagarLinhasPorValor(ss, "Disciplinas", "nome_disciplina", nomeDelDisc);
      if (!cadastroApagado) return { status: "error", message: "Disciplina não encontrada." };
      return { status: "ok", notas_apagadas: notasApagadas };
    }

    if (action === "updateDisciplinasLote") {
      // Alteracao em massa de disciplinas: area do conhecimento.
      if (user.perfil !== "Secretaria" && user.perfil !== "Coordenação") {
        return { status: "error", message: "Acesso restrito à Secretaria e Coordenação." };
      }
      const nomesDiscLote = (payload.nomes_disciplinas || []).map(n => String(n).trim()).filter(Boolean);
      if (!nomesDiscLote.length) return { status: "error", message: "Nenhuma disciplina selecionada." };
      const areaLote = String(payload.area_conhecimento || "").trim();
      const existentesDisc = getSheetData(ss, "Disciplinas")
        .filter(d => nomesDiscLote.includes(String(d.nome_disciplina || "").trim())).length;
      atualizarLinhasPorValores(ss, "Disciplinas", "nome_disciplina", nomesDiscLote, { area_conhecimento: areaLote });
      return { status: "ok", atualizadas: existentesDisc };
    }

    if (action === "deleteDisciplinasLote") {
      // Exclusao em massa de disciplinas, com as notas lancadas nelas.
      if (user.perfil !== "Secretaria" && user.perfil !== "Coordenação") {
        return { status: "error", message: "Acesso restrito à Secretaria e Coordenação." };
      }
      const nomesDiscDel = (payload.nomes_disciplinas || []).map(n => String(n).trim()).filter(Boolean);
      if (!nomesDiscDel.length) return { status: "error", message: "Nenhuma disciplina selecionada." };
      const existentesDiscDel = getSheetData(ss, "Disciplinas")
        .filter(d => nomesDiscDel.includes(String(d.nome_disciplina || "").trim())).length;
      const notasApagadasLote = apagarLinhasPorValores(ss, "Boletim_Secretaria", "disciplina", nomesDiscDel);
      apagarLinhasPorValores(ss, "Disciplinas", "nome_disciplina", nomesDiscDel);
      return { status: "ok", excluidas: existentesDiscDel, notas_apagadas: notasApagadasLote };
    }


    // ===== USUARIOS DO SISTEMA (passo 14) =====
    if (["saveUsuario", "updateUsuario", "deleteUsuario", "updateUsuariosLote", "deleteUsuariosLote"].includes(action)) {
      if (!user || user.perfil !== "Coordenação") {
        return { status: "error", message: "Somente a Coordenação gerencia usuários do sistema." };
      }
      const sheetU = garantirAba(ss, "Professores", ["matricula_prof", "nome_professor", "disciplina", "perfil", "senha"]);
      const perfisValidos = ["Professor", "Diretor de Turma", "Secretaria", "Coordenação"];
      const perfilOk = p => perfisValidos.includes(String(p || "").trim()) ? String(p).trim() : "Professor";
      const lerUsuarios = () => getSheetData(ss, "Professores");
      const qtdCoordenacao = lista => lista.filter(u => normalizarTexto(u.perfil) === "coordenacao").length;

      if (action === "saveUsuario") {
        const mat = String(payload.matricula_prof || "").trim();
        const nome = String(payload.nome_professor || "").trim();
        const pin = String(payload.senha || "").trim();
        if (!mat || !nome || !pin) return { status: "error", message: "Informe matrícula, nome e PIN do usuário." };
        if (lerUsuarios().some(u => normalizarTexto(u.matricula_prof) === normalizarTexto(mat))) {
          return { status: "error", message: "Já existe usuário com essa matrícula." };
        }
        acrescentarLinhasPorCabecalhos(sheetU, [{
          matricula_prof: mat,
          nome_professor: nome,
          disciplina: String(payload.disciplina || "").trim(),
          perfil: perfilOk(payload.perfil),
          senha: hashPin(mat, pin)
        }]);
        return { status: "ok" };
      }

      if (action === "updateUsuario") {
        const mat = String(payload.matricula_prof || "").trim();
        const atual = lerUsuarios().find(u => normalizarTexto(u.matricula_prof) === normalizarTexto(mat));
        if (!atual) return { status: "error", message: "Usuário não encontrado." };
        const novoPerfil = perfilOk(payload.perfil);
        if (normalizarTexto(atual.perfil) === "coordenacao" && novoPerfil !== "Coordenação"
            && qtdCoordenacao(lerUsuarios()) <= 1) {
          return { status: "error", message: "Não é possível rebaixar a única Coordenação do sistema." };
        }
        const campos = {
          nome_professor: String(payload.nome_professor || atual.nome_professor || "").trim(),
          disciplina: String(payload.disciplina || "").trim(),
          perfil: novoPerfil
        };
        if (String(payload.senha || "").trim()) campos.senha = hashPin(mat, String(payload.senha).trim());
        atualizarLinhasPorValor(ss, "Professores", "matricula_prof", atual.matricula_prof, campos);
        return { status: "ok" };
      }

      if (action === "deleteUsuario" || action === "deleteUsuariosLote") {
        const mats = action === "deleteUsuario"
          ? [String(payload.matricula_prof || "").trim()]
          : (payload.matriculas || []).map(m => String(m).trim());
        let excluidos = 0, ignorados = 0;
        mats.forEach(mat => {
          const lista = lerUsuarios();
          const alvo = lista.find(u => normalizarTexto(u.matricula_prof) === normalizarTexto(mat));
          if (!alvo) { ignorados++; return; }
          if (normalizarTexto(alvo.matricula_prof) === normalizarTexto(user.matricula_prof)) { ignorados++; return; }
          if (normalizarTexto(alvo.perfil) === "coordenacao" && qtdCoordenacao(lista) <= 1) { ignorados++; return; }
          apagarLinhasPorValor(ss, "Professores", "matricula_prof", alvo.matricula_prof);
          apagarLinhasPorValor(ss, "Atribuicoes", "matricula_prof", alvo.matricula_prof);
          excluidos++;
        });
        if (action === "deleteUsuario" && excluidos === 0) {
          return { status: "error", message: "Não foi possível excluir: usuário não encontrado, é você mesmo ou é a única Coordenação." };
        }
        return { status: "ok", excluidos, ignorados };
      }

      if (action === "updateUsuariosLote") {
        const novoPerfil = perfilOk(payload.perfil);
        let atualizados = 0, ignorados = 0;
        (payload.matriculas || []).forEach(matBruta => {
          const mat = String(matBruta).trim();
          const lista = lerUsuarios();
          const alvo = lista.find(u => normalizarTexto(u.matricula_prof) === normalizarTexto(mat));
          if (!alvo) { ignorados++; return; }
          if (normalizarTexto(alvo.perfil) === "coordenacao" && novoPerfil !== "Coordenação"
              && qtdCoordenacao(lista) <= 1) { ignorados++; return; }
          atualizarLinhasPorValor(ss, "Professores", "matricula_prof", alvo.matricula_prof, { perfil: novoPerfil });
          atualizados++;
        });
        return { status: "ok", atualizados, ignorados };
      }
    }

    // ===== FREQUENCIA DO PERIODO (passo 14) =====
    if (action === "saveFrequenciaLote") {
      if (!user || (user.perfil !== "Secretaria" && user.perfil !== "Coordenação")) {
        return { status: "error", message: "Somente Secretaria ou Coordenação lança frequência." };
      }
      const periodo = String(payload.periodo || "").trim();
      const idTurma = String(payload.id_turma || "").trim();
      const registros = payload.registros || [];
      if (!periodo || !idTurma || !registros.length) {
        return { status: "error", message: "Informe período, turma e ao menos um registro de frequência." };
      }
      const alunosTurma = getSheetData(ss, "Alunos")
        .filter(a => String(a.id_turma || "").trim() === idTurma);
      const sheetF = garantirAba(ss, "Frequencia_Secretaria",
        ["periodo", "id_turma", "id_aluno", "nome_aluno", "faltas_bimestre", "aulas_dadas", "frequencia_pct", "alerta"]);
      const existentes = getSheetData(ss, "Frequencia_Secretaria");
      let salvos = 0;
      registros.forEach(reg => {
        const aluno = alunosTurma.find(a => String(a.id_aluno || "").trim() === String(reg.id_aluno || "").trim());
        if (!aluno) return;
        const faltas = Math.max(0, Number(reg.faltas_bimestre) || 0);
        const aulas = Math.max(0, Number(reg.aulas_dadas) || 0);
        const pct = aulas > 0 ? Number((((aulas - faltas) / aulas) * 100).toFixed(1)) : "";
        const alerta = pct === "" ? "SEM FREQUÊNCIA" : (pct < 75 ? "CRÍTICO" : (pct < 85 ? "ATENÇÃO" : "OK"));
        const campos = {
          periodo, id_turma: idTurma, id_aluno: String(aluno.id_aluno).trim(),
          nome_aluno: aluno.nome_aluno || "", faltas_bimestre: faltas,
          aulas_dadas: aulas, frequencia_pct: pct, alerta
        };
        const jaExiste = existentes.some(f =>
          String(f.periodo || "").trim() === periodo &&
          String(f.id_aluno || "").trim() === String(aluno.id_aluno).trim());
        if (jaExiste) {
          // atualiza a linha do periodo+aluno pelos cabecalhos
          const valores = sheetF.getDataRange().getValues();
          const cab = valores[0];
          const iPer = indiceColuna(cab, "periodo");
          const iAlu = indiceColuna(cab, "id_aluno");
          for (let i = 1; i < valores.length; i++) {
            if (String(valores[i][iPer] || "").trim() === periodo
                && String(valores[i][iAlu] || "").trim() === String(aluno.id_aluno).trim()) {
              Object.keys(campos).forEach(nome => {
                const idx = indiceColuna(cab, nome);
                if (idx >= 0) sheetF.getRange(i + 1, idx + 1).setValue(campos[nome]);
              });
              break;
            }
          }
        } else {
          acrescentarLinhasPorCabecalhos(sheetF, [campos]);
          existentes.push(campos);
        }
        salvos++;
      });
      return { status: "ok", salvos };
    }

    if (action === "saveOcorrenciaDocente") {
      // Qualquer professor (disciplina ou Diretor de Turma) registra ocorrência
      // da própria aula, em qualquer turma a que tenha acesso. NÃO é a
      // ocorrência formal da coordenação (saveOcorrencia) — é o registro
      // rápido que alerta o Diretor de Turma e pode ir à plenária.
      if (user.perfil === "Secretaria") {
        return { status: "error", message: "Perfil Secretaria não registra ocorrências docentes." };
      }
      if (!usuarioAtribuido(ss, user, payload.id_turma)) {
        return { status: "error", message: "Você não é atribuído a esta turma. Peça à Coordenação para conferir suas atribuições." };
      }
      const sheetOD = garantirAba(ss, "Ocorrencias_Docentes", ["id_ocorrencia", "data", "periodo", "id_turma", "id_aluno", "nome_aluno", "tipo_ocorrencia", "papel_estudante", "descricao_resumida", "matricula_autor", "nome_autor"]);
      const idOD = "OCD_" + new Date().getTime();
      sheetOD.appendRow([
        idOD,
        payload.data || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy"),
        payload.periodo || "",
        payload.id_turma || "",
        payload.id_aluno || "",
        payload.nome_aluno || "",
        payload.tipo_ocorrencia || "",
        payload.papel_estudante || "",
        payload.descricao_resumida || "",
        user.matricula_prof || "",
        user.nome_professor || ""
      ]);
      return { status: "ok", id_ocorrencia: idOD };
    }

    if (action === "saveAlunosLote") {
      // Matrícula em massa: recebe a lista de nomes de uma turma de uma vez
      // (colada do Excel/sistema oficial). Ignora duplicados (mesmo nome
      // normalizado na mesma turma) e devolve quantos entraram.
      if (user.perfil !== "Secretaria" && user.perfil !== "Coordenação") {
        return { status: "error", message: "Acesso restrito à Secretaria e Coordenação." };
      }
      const sheetAL = ss.getSheetByName("Alunos");
      if (!sheetAL) return { status: "error", message: "Aba 'Alunos' não encontrada." };
      const existentes = new Set(getSheetData(ss, "Alunos").map(a =>
        normalizarTexto(a.nome_aluno) + "|" + String(a.id_turma || "").trim()));
      let inseridos = 0, ignorados = 0;
      const base = new Date().getTime();
      (payload.alunos || []).forEach((al, idx) => {
        const nome = String(al.nome_aluno || "").trim();
        const turma = String(al.id_turma || "").trim();
        if (!nome || !turma) { ignorados++; return; }
        const chave = normalizarTexto(nome) + "|" + turma;
        if (existentes.has(chave)) { ignorados++; return; }
        existentes.add(chave);
        acrescentarLinhasPorCabecalhos(sheetAL, [{
          id_aluno: "ALU_" + base + "_" + idx, nome_aluno: nome,
          id_turma: turma, status_matricula: al.status_matricula || "Cursando"
        }]);
        inseridos++;
      });
      return { status: "ok", inseridos, ignorados };
    }

    if (action === "saveDisciplinasLote") {
      // Cadastro em massa de disciplinas (nome + área do conhecimento).
      // Ignora duplicados pelo nome normalizado.
      if (user.perfil !== "Secretaria" && user.perfil !== "Coordenação") {
        return { status: "error", message: "Acesso restrito à Secretaria e Coordenação." };
      }
      const sheetDL = garantirAba(ss, "Disciplinas", ["nome_disciplina", "area_conhecimento"]);
      const existentesD = new Set(getSheetData(ss, "Disciplinas").map(d => normalizarTexto(d.nome_disciplina)));
      let inseridosD = 0, ignoradosD = 0;
      (payload.disciplinas || []).forEach(d => {
        const nomeD = String(d.nome_disciplina || "").trim();
        if (!nomeD) { ignoradosD++; return; }
        if (existentesD.has(normalizarTexto(nomeD))) { ignoradosD++; return; }
        existentesD.add(normalizarTexto(nomeD));
        acrescentarLinhasPorCabecalhos(sheetDL, [{
          nome_disciplina: nomeD, area_conhecimento: String(d.area_conhecimento || "").trim()
        }]);
        inseridosD++;
      });
      return { status: "ok", inseridos: inseridosD, ignorados: ignoradosD };
    }

    const acoesExclusivasCoord = ["saveOcorrencia", "saveInclusaoPlenaria", "updatePeriodoAtivo", "updateMediaAprovacao", "savePeriodos", "saveBlocosAtivos", "saveAtribuicao", "resetarDadosTeste"];
    if (acoesExclusivasCoord.includes(action) && user.perfil !== "Coordenação") {
      return { status: "error", message: "Acesso negado: ação exclusiva da Coordenação (Master)." };
    }

    if (action === "saveOcorrencia") {
      const sheet = ss.getSheetByName("Ocorrencias_Coordenacao");
      if (!sheet) return { status: "error", message: "Aba 'Ocorrencias_Coordenacao' não encontrada." };

      const idOcor = "OCOR_" + new Date().getTime();
      sheet.appendRow([
        idOcor,
        payload.data || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy"),
        payload.periodo || "",
        payload.id_turma || "",
        payload.id_aluno || "",
        payload.nome_aluno || "",
        payload.tipo_ocorrencia || "",
        payload.papel_estudante || "",
        payload.descricao_resumida || "",
        payload.encaminhamento || ""
      ]);
      return { status: "ok", id_ocorrencia: idOcor };
    }

    if (action === "saveInclusaoPlenaria") {
      if (!user || user.perfil !== "Coordenação") {
        return { status: "error", message: "Somente a Coordenação pode incluir casos na pauta pela plenária." };
      }
      const sheetIP = garantirAba(ss, "Inclusoes_Plenaria", ["id_inclusao", "data", "periodo", "id_turma", "id_aluno", "nome_aluno", "motivo", "matricula_autor", "nome_autor"]);
      const idIP = "INC_" + new Date().getTime();
      sheetIP.appendRow([
        idIP,
        Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy"),
        payload.periodo || "",
        payload.id_turma || "",
        payload.id_aluno || "",
        payload.nome_aluno || "",
        payload.motivo || "",
        user.matricula_prof || "",
        user.nome_professor || ""
      ]);
      return { status: "ok", id_inclusao: idIP };
    }

    if (action === "updatePeriodoAtivo") {
      updateConfigParam(ss, "periodo_ativo", payload.periodoAtivo);
      return { status: "ok" };
    }

    if (action === "updateMediaAprovacao") {
      updateConfigParam(ss, "media_aprovacao", Number(payload.mediaAprovacao) || 6);
      return { status: "ok" };
    }

    if (action === "savePeriodos") {
      const sheet = ss.getSheetByName("Períodos");
      if (!sheet) return { status: "error", message: "Aba 'Períodos' não encontrada." };
      sheet.clearContents();
      sheet.appendRow(["nome_periodo", "ordem"]);
      (payload.periodos || []).forEach((p, idx) => sheet.appendRow([p, idx + 1]));
      return { status: "ok" };
    }

    if (action === "saveTimbre") {
      if (user.perfil !== "Coordenação") {
        return { status: "error", message: "Somente a Coordenação pode configurar o timbre." };
      }
      const nomeEscola = String(payload.nomeEscola || "").trim().slice(0, 120);
      const anoLetivo = String(payload.anoLetivo || "").trim().slice(0, 20);
      const logo = String(payload.logoDataUrl || "");
      if (logo && !/^data:image\/(png|jpeg);base64,[A-Za-z0-9+/=]+$/.test(logo)) {
        return { status: "error", message: "A logo deve estar em formato PNG ou JPG." };
      }
      if (logo.length > 45000) {
        return { status: "error", message: "Logo muito grande para guardar na planilha. Envie uma imagem mais simples, em PNG ou JPG." };
      }
      updateConfigParam(ss, "timbre_nome_escola", nomeEscola);
      updateConfigParam(ss, "timbre_ano_letivo", anoLetivo);
      updateConfigParam(ss, "timbre_logo", logo);
      return { status: "ok" };
    }

    if (action === "saveBlocosAtivos") {
      updateConfigParam(ss, "blocos_ativos", JSON.stringify(payload.blocosAtivos || []));
      return { status: "ok" };
    }

    if (action === "saveAtribuicao") {
      const sheet = ss.getSheetByName("Atribuicoes");
      if (!sheet) return { status: "error", message: "Aba 'Atribuicoes' não encontrada." };
      sheet.clearContents();
      sheet.appendRow(["matricula_prof", "id_turma", "funcao_turma"]);
      (payload.atribuicoes || []).forEach(at => {
        sheet.appendRow([at.matricula_prof, at.id_turma, at.funcao_turma || "Docente"]);
      });
      return { status: "ok" };
    }

    if (action === "resetarDadosTeste") {
      const abasParaLimpar = [
        "Respostas",
        "Boletim_Secretaria",
        "Ocorrencias_Coordenacao",
        "Ocorrencias_Docentes",
        "Inclusoes_Plenaria",
        "Alunos",
        "Atribuicoes"
      ];

      abasParaLimpar.forEach(nomeAba => {
        const sh = ss.getSheetByName(nomeAba);
        if (sh && sh.getLastRow() > 1) {
          sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
        }
      });

      const shProf = ss.getSheetByName("Professores");
      if (shProf && shProf.getLastRow() > 1) {
        const dadosProf = shProf.getDataRange().getValues();
        const cabecalho = dadosProf[0];
        const mantidos = dadosProf.slice(1).filter(row => {
          const perf = normalizarTexto(row[3]);
          return perf === "coordenacao" || perf === "secretaria";
        });
        shProf.clearContents();
        shProf.appendRow(cabecalho);
        mantidos.forEach(r => {
          const novaLinha = shProf.getLastRow() + 1;
          shProf.getRange(novaLinha, 1, 1, 4).setValues([[r[0], r[1], r[2], r[3]]]);
          shProf.getRange(novaLinha, 5).setNumberFormat("@").setValue(String(r[4]).trim());
        });
      }

      return { status: "ok" };
    }

    return { status: "error", message: "Ação não reconhecida." };
  } catch (err) {
    return { status: "error", message: err.toString() };
  }
}

function buildFilteredData(ss, user) {
  if (!ss) ss = obterPlanilha();
  if (!ss) {
    console.error("buildFilteredData: Planilha não pôde ser carregada.");
    return {};
  }
  
  // Proteção caso alguém rode a função direto do editor do Apps Script
  if (!user) {
    user = { perfil: "Professor", matricula_prof: "000000" };
  }

  const turmas = getSheetData(ss, "Turmas");
  const periodosRaw = getSheetData(ss, "Períodos");
  const periodos = periodosRaw.map(p => p.nome_periodo).filter(Boolean);
  const disciplinas = getSheetData(ss, "Disciplinas");
  const alunos = getSheetData(ss, "Alunos");
  const atribuicoes = getSheetData(ss, "Atribuicoes");
  const configs = getSheetData(ss, "Configuracoes");

  const professores = getSheetData(ss, "Professores").map(p => ({
    matricula_prof: String(p.matricula_prof || "").trim(),
    nome_professor: p.nome_professor || "",
    disciplina: p.disciplina || "",
    perfil: p.perfil || "Professor"
  }));

  const confMap = {};
  configs.forEach(c => {
    if (c.parametro) confMap[String(c.parametro).trim()] = c.valor;
  });

  const periodoAtivo = confMap["periodo_ativo"] || periodos[0] || "1º Bimestre";
  const mediaAprovacao = Number(confMap["media_aprovacao"]) || 6.0;
  const blocosAtivos = safeJsonParse(confMap["blocos_ativos"], []);
  const blocosProfDisciplina = safeJsonParse(confMap["blocos_prof_disciplina"], ["alertas", "academicos", "comportamentais"]);
  const timbre = {
    nomeEscola: String(confMap["timbre_nome_escola"] || ""),
    anoLetivo: String(confMap["timbre_ano_letivo"] || ""),
    logo: String(confMap["timbre_logo"] || "")
  };

  const isCoordMaster = (user.perfil === "Coordenação");
  const isSecretaria = (user.perfil === "Secretaria");
  const matUser = normalizarTexto(user.matricula_prof);

  if (isSecretaria) {
    const respostasContagem = getSheetData(ss, "Respostas").map(r => ({
      periodo: r.periodo || "",
      id_turma: String(r.id_turma || "").trim(),
      matricula_professor: String(r.matricula_professor || "").trim(),
      id_aluno: String(r.id_aluno || "").trim()
    }));

    return {
      turmas,
      periodos: periodos.length ? periodos : ["1º Bimestre"],
      professores,
      disciplinas,
      alunos,
      atribuicoes,
      periodoAtivo,
      mediaAprovacao,
      timbre,
      blocosAtivos: [],
      blocosProfDisciplina: [],
      respostas: respostasContagem,
      boletim: getSheetData(ss, "Boletim_Secretaria"),
      frequencia: getSheetData(ss, "Frequencia_Secretaria"),
      ocorrencias: [],
      ocorrenciasDocentes: [],
      inclusoesPlenaria: []
    };
  }

  const turmasIdsPermitidas = isCoordMaster
    ? turmas.map(t => String(t.id_turma || "").trim())
    : atribuicoes
        .filter(a => normalizarTexto(a.matricula_prof) === matUser)
        .map(a => String(a.id_turma || "").trim());

  const turmasDiretorIds = atribuicoes
    .filter(a => normalizarTexto(a.matricula_prof) === matUser && normalizarTexto(a.funcao_turma) === "diretor de turma")
    .map(a => String(a.id_turma || "").trim());

  const respostasRaw = getSheetData(ss, "Respostas");
  const respostasFiltradas = respostasRaw
    .filter(r => isCoordMaster || turmasIdsPermitidas.includes(String(r.id_turma || "").trim()))
    .map(r => {
      const idT = String(r.id_turma || "").trim();
      const isProprioAutor = normalizarTexto(r.matricula_professor) === matUser;
      const podeVerSigilosos = isCoordMaster || turmasDiretorIds.includes(idT) || isProprioAutor;
      const obs = safeJsonParse(r.observacoes_json, {});

      return {
        id_resposta: r.id_resposta || "",
        timestamp: r.timestamp || "",
        periodo: r.periodo || "",
        matricula_professor: String(r.matricula_professor || "").trim(),
        nome_professor: r.nome_professor || "",
        disciplina: r.disciplina || "",
        id_turma: idT,
        nome_turma: r.nome_turma || "",
        id_aluno: String(r.id_aluno || "").trim(),
        nome_aluno: r.nome_aluno || "",
        alertas: safeJsonParse(r.alertas_json, []),
        academicos: safeJsonParse(r.academicos_json, {}),
        comportamentais: safeJsonParse(r.comportamentais_json, {}),
        sociais: safeJsonParse(r.sociais_json, {}),
        bullying: podeVerSigilosos ? safeJsonParse(r.bullying_json, {}) : {},
        preconceito: podeVerSigilosos ? safeJsonParse(r.preconceito_json, {}) : {},
        relacionamento: podeVerSigilosos ? safeJsonParse(r.relacionamento_json, {}) : {},
        emocionais: podeVerSigilosos ? safeJsonParse(r.emocionais_json, {}) : {},
        cognitivos: podeVerSigilosos ? safeJsonParse(r.cognitivos_json, {}) : {},
        direitos_humanos: podeVerSigilosos ? safeJsonParse(r.direitos_humanos_json, {}) : {},
        encaminhamento: safeJsonParse(r.encaminhamento_json, {}),
        observacoes: podeVerSigilosos ? obs : { finais: obs.finais || "" },
        discussao_prioritaria: r.discussao_prioritaria || "Não"
      };
    });

  const boletimRaw = getSheetData(ss, "Boletim_Secretaria");
  const boletim = boletimRaw.filter(b => isCoordMaster || turmasIdsPermitidas.includes(String(b.id_turma || "").trim()));

  const ocorrenciasRaw = getSheetData(ss, "Ocorrencias_Coordenacao");
  const ocorrencias = ocorrenciasRaw
    .filter(o => isCoordMaster || turmasDiretorIds.includes(String(o.id_turma || "").trim()))
    .map(o => ({
      ...o,
      data: o.data instanceof Date ? Utilities.formatDate(o.data, Session.getScriptTimeZone(), "dd/MM/yyyy") : String(o.data || "")
    }));

  const ocorrenciasDocentesRaw = getSheetData(ss, "Ocorrencias_Docentes");
  const ocorrenciasDocentes = ocorrenciasDocentesRaw
    .filter(o => isCoordMaster || turmasIdsPermitidas.includes(String(o.id_turma || "").trim()) || normalizarTexto(o.matricula_autor) === matUser)
    .map(o => ({
      ...o,
      data: o.data instanceof Date ? Utilities.formatDate(o.data, Session.getScriptTimeZone(), "dd/MM/yyyy") : String(o.data || "")
    }));

  const inclusoesRaw = getSheetData(ss, "Inclusoes_Plenaria");
  const inclusoesPlenaria = inclusoesRaw
    .filter(o => isCoordMaster || turmasIdsPermitidas.includes(String(o.id_turma || "").trim()))
    .map(o => ({
      ...o,
      data: o.data instanceof Date ? Utilities.formatDate(o.data, Session.getScriptTimeZone(), "dd/MM/yyyy") : String(o.data || "")
    }));

  const alunosFiltrados = isCoordMaster
    ? alunos
    : alunos.filter(a => turmasIdsPermitidas.includes(String(a.id_turma || "").trim()));

  return {
    turmas,
    periodos: periodos.length ? periodos : ["1º Bimestre"],
    professores,
    disciplinas,
    alunos: alunosFiltrados,
    atribuicoes,
    periodoAtivo,
    mediaAprovacao,
    timbre,
    blocosAtivos,
    blocosProfDisciplina,
    respostas: respostasFiltradas,
    boletim,
    frequencia: getSheetData(ss, "Frequencia_Secretaria")
      .filter(f => isCoordMaster || turmasIdsPermitidas.includes(String(f.id_turma || "").trim())),
    ocorrencias,
    ocorrenciasDocentes,
    inclusoesPlenaria
  };
}

function inferirNivelEnsino(idDaTurma, listaDeTurmas) {
  if (!listaDeTurmas || listaDeTurmas.length === 0) return "Fundamental";
  const turmaEncontrada = listaDeTurmas.find(t => String(t.id_turma || "").trim() === String(idDaTurma || "").trim());
  if (!turmaEncontrada) return "Fundamental";
  return turmaEncontrada.nivel_ensino || "Fundamental";
}

// ============================================================================
// FUNÇÃO BLINDADA DE LEITURA DE ABAS (Aceita parâmetros em qualquer ordem)
// ============================================================================
function getSheetData(arg1, arg2) {
  let ss = null;
  let sheetName = "";

  if (typeof arg1 === "string") {
    sheetName = arg1;
    ss = arg2 || obterPlanilha();
  } else {
    ss = arg1 || obterPlanilha();
    sheetName = typeof arg2 === "string" ? arg2 : "";
  }

  if (!ss) {
    console.warn("getSheetData ignorado: Planilha não pôde ser carregada ou acessada. Aba: " + sheetName);
    return [];
  }

  if (!sheetName) {
    console.warn("getSheetData ignorado: nome de aba em branco.");
    return [];
  }

  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    console.warn("Aba não encontrada: " + sheetName);
    return [];
  }

  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];

  const headers = values[0].map(h => String(h || "").trim());
  const rows = [];

  for (let i = 1; i < values.length; i++) {
    if (values[i].every(cell => cell === "" || cell === null)) continue;
    const obj = {};
    headers.forEach((h, idx) => {
      if (h) obj[h] = values[i][idx];
    });
    rows.push(obj);
  }
  return rows;
}

function updateConfigParam(ss, paramName, newValue) {
  if (!ss) ss = obterPlanilha();
  if (!ss || !paramName) return; // Trava de segurança para execução manual
  
  const sheet = garantirAba(ss, "Configuracoes", ["parametro", "valor"]);
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === paramName) {
      sheet.getRange(i + 1, 2).setValue(newValue);
      return;
    }
  }
  sheet.appendRow([paramName, newValue]);
}

function safeJsonParse(str, fallback) {
  if (!str) return fallback;
  if (typeof str === "object") return str;
  try { return JSON.parse(str); } catch (e) { return fallback; }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}