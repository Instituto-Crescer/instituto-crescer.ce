/**
 * DOA ANJO — INSTITUTO CRESCER
 * Google Apps Script: Envio Automático de E-mails Oficiais + Gravação em Tempo Real no Google Sheets
 * Conta recomendada: crescerinstituto.ce@gmail.com
 * Direitos reservados a Patrícia Helena Bezerra da Silva
 *
 * COMO ATIVAR:
 * 1. Abra https://script.google.com na conta crescerinstituto.ce@gmail.com (ou abra a planilha
 *    "Doa Anjo — Controle de Doadores Ativos e Doações" e clique em Extensões > Apps Script).
 * 2. Apague tudo, cole este código completo e salve (Ctrl+S).
 * 3. Clique em "Implantar" > "Nova implantação" > Tipo: "App da Web":
 *    - Executar como: Eu
 *    - Quem pode acessar: Qualquer pessoa
 *    - Autorize as permissões (Gmail + Planilhas) e copie a URL terminada em /exec.
 * 4. Cole a URL no app Doa Anjo em: ADM > Configurações > "URL Google Apps Script".
 */

const CONFIG_CRESCER = {
  // ID já preenchido da planilha oficial criada no seu Google Drive:
  SPREADSHEET_ID: '1frtlZbS7WZZz5P5eioo7WkOqX1zqyQ7ssT2peAKDevE',
  ABA_DOADORES: 'Doadores Ativos',
  ABA_DOACOES: 'Doações',
  ABA_BUSSOLA: 'Bússola Social',

  NOME_REMETENTE: 'Doa Anjo — Instituto CRESCER',
  EMAIL_COPIA_GESTAO: 'crescerinstituto.ce@gmail.com',
  USAR_BCC_GESTAO: true,
  LOGO_URL: 'https://instituto-crescer.github.io/instituto-crescer.ce/assets/img_2.jpg',
  SITE_URL: 'https://instituto-crescer.github.io/instituto-crescer.ce/',
  WHATSAPP_URL: 'https://wa.me/5585981374881',
  INSTAGRAM: '@crescerinstituto.ce',
  CNPJ: '09.378.267/0001-91'
};

function doGet() {
  return ContentService
    .createTextOutput(JSON.stringify({
      status: 'online',
      servico: 'Doa Anjo — E-mails Automáticos + Planilha Google Sheets (Instituto CRESCER)'
    }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(raw);

    if (!data.to || String(data.to).indexOf('@') === -1) {
      return respostaJson({ ok: false, erro: 'E-mail do destinatário ausente ou inválido.' });
    }

    let assunto = data.subject || '';
    let htmlBody = '';
    let textoSimples = '';

    if (data.type === 'cadastro') {
      registrarCadastroNaPlanilha_(data);
      assunto = assunto || ('Obrigada pelo apoio! Bem-vinda ao Doa Anjo — Código ' + (data.clientCode || ''));
      htmlBody = montarHtmlCadastro_(data);
      textoSimples =
        'Olá, ' + (data.donorName || 'Anjo') + '!\n\n' +
        'Muito obrigada por se cadastrar e apoiar o Instituto CRESCER pelo Doa Anjo!\n' +
        '• Código ID: ' + (data.clientCode || '-') + '\n' +
        '• CPF: ' + (data.cpf || '-') + '\n' +
        '• Causa escolhida: ' + (data.cause || 'Instituto CRESCER') + '\n\n' +
        'Cultivar o saber é transformar o futuro.\n' +
        'Instituto CRESCER — CNPJ ' + CONFIG_CRESCER.CNPJ;
    } else if (data.type === 'doacao') {
      registrarDoacaoNaPlanilha_(data);
      assunto = assunto || ('Comprovante & Gratidão — Doação de ' + (data.amount || '') + ' no Doa Anjo');
      htmlBody = montarHtmlDoacao_(data);
      textoSimples =
        'Olá, ' + (data.donorName || 'Anjo') + ' (' + (data.clientCode || '-') + ')!\n\n' +
        'Recebemos sua ' + (data.modeLabel || 'Doação Solidária') + ' de ' + (data.amount || '-') +
        ' destinada a ' + (data.project || 'Instituto CRESCER') + '.\n' +
        '• Impacto Social Direto: ' + (data.socialVal || '-') + '\n' +
        '• Pontos Anjo creditados: +' + (data.pointsEarned || 0) + ' pts\n' +
        '• Saldo atual: ' + (data.totalPoints || 0) + ' Pontos Anjo\n\n' +
        'Muito obrigada por transformar vidas conosco!\n' +
        'Instituto CRESCER — CNPJ ' + CONFIG_CRESCER.CNPJ;
    } else if (data.type === 'bussola') {
      registrarBussolaNaPlanilha_(data);
      return respostaJson({ ok: true, tipo: 'bussola', protocolo: data.protocol || '-', gravadoNaPlanilha: true });
    } else {
      return respostaJson({ ok: false, erro: 'Tipo de evento não reconhecido.' });
    }

    const opcoes = {
      name: CONFIG_CRESCER.NOME_REMETENTE,
      htmlBody: htmlBody,
      replyTo: CONFIG_CRESCER.EMAIL_COPIA_GESTAO
    };
    if (CONFIG_CRESCER.USAR_BCC_GESTAO && data.to.toLowerCase() !== CONFIG_CRESCER.EMAIL_COPIA_GESTAO.toLowerCase()) {
      opcoes.bcc = CONFIG_CRESCER.EMAIL_COPIA_GESTAO;
    }

    MailApp.sendEmail(data.to, assunto, textoSimples, opcoes);
    return respostaJson({ ok: true, enviadoPara: data.to, tipo: data.type, gravadoNaPlanilha: true });

  } catch (err) {
    return respostaJson({ ok: false, erro: String(err) });
  }
}

/**
 * Grava novo Doador Ativo na aba "Doadores Ativos" evitando duplicidade de CPF.
 */
function registrarCadastroNaPlanilha_(d) {
  const ss = SpreadsheetApp.openById(CONFIG_CRESCER.SPREADSHEET_ID);
  const aba = ss.getSheetByName(CONFIG_CRESCER.ABA_DOADORES);
  if (!aba) return;

  const cpfNovo = String(d.cpf || '').replace(/\D/g, '');
  if (cpfNovo) {
    const ultimaLinha = aba.getLastRow();
    if (ultimaLinha >= 2) {
      const cpfs = aba.getRange(2, 4, ultimaLinha - 1, 1).getValues();
      for (let i = 0; i < cpfs.length; i++) {
        if (String(cpfs[i][0] || '').replace(/\D/g, '') === cpfNovo) {
          return; // já cadastrado
        }
      }
    }
  }

  const agora = Utilities.formatDate(new Date(), 'America/Fortaleza', 'dd/MM/yyyy HH:mm:ss');
  aba.appendRow([
    agora,
    d.clientCode || '-',
    d.donorName || '-',
    d.cpf || '-',
    d.to || '-',
    d.cause || 'Instituto CRESCER',
    'Doador Ativo'
  ]);
}

/**
 * Grava nova Doação ou Apadrinhamento na aba "Doações" (valores numéricos para somar no Resumo).
 */
function registrarDoacaoNaPlanilha_(d) {
  const ss = SpreadsheetApp.openById(CONFIG_CRESCER.SPREADSHEET_ID);
  const aba = ss.getSheetByName(CONFIG_CRESCER.ABA_DOACOES);
  if (!aba) return;

  const agora = Utilities.formatDate(new Date(), 'America/Fortaleza', 'dd/MM/yyyy HH:mm:ss');
  const valorNum = converterMoedaParaNumero_(d.amount);
  const socialNum = converterMoedaParaNumero_(d.socialVal);

  aba.appendRow([
    agora,
    d.clientCode || '-',
    d.donorName || '-',
    d.cpf || '-',
    d.to || '-',
    d.modeLabel || 'Doação Solidária',
    d.project || 'Instituto CRESCER',
    valorNum,
    socialNum,
    Number(d.pointsEarned || 0),
    Number(d.totalPoints || 0)
  ]);
}


/**
 * Grava novo cadastro socioeconômico na aba "Bússola Social".
 */
function registrarBussolaNaPlanilha_(d) {
  const ss = SpreadsheetApp.openById(CONFIG_CRESCER.SPREADSHEET_ID);
  const aba = ss.getSheetByName(CONFIG_CRESCER.ABA_BUSSOLA);
  if (!aba) return;

  const agora = Utilities.formatDate(new Date(), 'America/Fortaleza', 'dd/MM/yyyy HH:mm:ss');
  aba.appendRow([
    agora,
    d.protocol || '-',
    d.familyName || '-',
    d.cpf || '-',
    d.nis || 'Não informado',
    d.birth || '-',
    d.phone || '-',
    d.address || '-',
    d.bairro || '-',
    Number(d.members || 1),
    Number(d.kids || 0),
    Number(d.teens || 0),
    Number(d.elderly || 0),
    d.special || 'Não',
    d.income || '-',
    d.housing || '-',
    d.benefit || '-',
    d.priority || 'Média',
    d.needs || '-',
    d.relato || '-',
    d.cadastradoPor || 'ADM',
    d.status || 'Em Acompanhamento'
  ]);
}

function converterMoedaParaNumero_(val) {
  if (typeof val === 'number') return val;
  const limpo = String(val || '0')
    .replace(/R\$/g, '')
    .replace(/\s/g, '')
    .replace(/\./g, '')
    .replace(',', '.');
  const n = parseFloat(limpo);
  return isNaN(n) ? 0 : n;
}

function montarEnvelopeOficial_(seloTopo, titulo, subtitulo, corpoHtml) {
  return '' +
    '<div style="margin:0;padding:20px 10px;background-color:#FAF9F5;font-family:Inter,Arial,Helvetica,sans-serif;color:#292524;">' +
      '<div style="max-width:600px;margin:0 auto;background-color:#FFFFFF;border-radius:20px;overflow:hidden;border:1px solid #E7E5E4;box-shadow:0 8px 24px rgba(27,77,37,0.08);">' +
        '<div style="background:linear-gradient(135deg,#1B4D25 0%,#2E7D32 100%);padding:24px;text-align:center;color:#FFFFFF;">' +
          '<img src="' + CONFIG_CRESCER.LOGO_URL + '" alt="Instituto CRESCER" width="64" height="64" style="border-radius:14px;background:#FFFFFF;padding:4px;border:2px solid #F4C430;display:block;margin:0 auto 12px auto;" />' +
          '<div style="display:inline-block;background-color:rgba(244,196,48,0.22);border:1px solid #F4C430;color:#F4C430;font-size:11px;font-weight:700;letter-spacing:0.6px;text-transform:uppercase;padding:4px 12px;border-radius:999px;margin-bottom:10px;">' + seloTopo + '</div>' +
          '<h1 style="margin:0;font-size:22px;line-height:1.25;color:#FFFFFF;">' + titulo + '</h1>' +
          '<p style="margin:6px 0 0 0;font-size:13px;color:#E7F5E9;">' + subtitulo + '</p>' +
        '</div>' +
        '<div style="height:5px;background:linear-gradient(90deg,#E67E22,#F4C430,#2E7D32);"></div>' +
        '<div style="padding:24px;">' + corpoHtml + '</div>' +
        '<div style="background-color:#F3EFE6;padding:18px 24px;text-align:center;font-size:11px;color:#57534E;border-top:1px solid #E7E5E4;">' +
          '<p style="margin:0 0 6px 0;font-weight:700;color:#1B4D25;">Instituto CRESCER — Cultivar o saber é transformar o futuro.</p>' +
          '<p style="margin:0 0 8px 0;">CNPJ ' + CONFIG_CRESCER.CNPJ + ' • Caucaia &amp; Fortaleza/CE • ' + CONFIG_CRESCER.INSTAGRAM + '</p>' +
          '<p style="margin:0;">' +
            '<a href="' + CONFIG_CRESCER.SITE_URL + '" style="color:#2E7D32;font-weight:700;text-decoration:none;">Site Oficial</a> &nbsp;|&nbsp; ' +
            '<a href="' + CONFIG_CRESCER.WHATSAPP_URL + '" style="color:#E67E22;font-weight:700;text-decoration:none;">WhatsApp (85) 98137-4881</a>' +
          '</p>' +
          '<p style="margin:10px 0 0 0;font-size:10px;color:#78716C;">© 2026 Doa Anjo — Idealização e direitos exclusivos de Patrícia Helena Bezerra da Silva.</p>' +
        '</div>' +
      '</div>' +
    '</div>';
}

function montarHtmlCadastro_(d) {
  const corpo = '' +
    '<p style="margin:0 0 14px 0;font-size:15px;line-height:1.5;">Olá, <strong style="color:#1B4D25;">' + esc_(d.donorName || 'Anjo') + '</strong>!</p>' +
    '<p style="margin:0 0 16px 0;font-size:14px;line-height:1.6;color:#44403C;">Muito obrigada por se cadastrar no <strong>Doa Anjo</strong> e caminhar junto com o <strong>Instituto CRESCER</strong>! Agora você faz parte da nossa rede de ' + esc_(d.totalAngels || '') + ' Anjos que transformam a vida de crianças, famílias e idosos no Ceará.</p>' +
    '<div style="background-color:#FAF9F5;border:1px solid #E67E22;border-left:5px solid #E67E22;border-radius:14px;padding:16px;margin-bottom:18px;">' +
      '<div style="font-size:11px;font-weight:800;color:#C96514;text-transform:uppercase;margin-bottom:8px;">Sua Ficha Oficial de Anjo Cadastrado</div>' +
      '<table style="width:100%;font-size:13px;border-collapse:collapse;">' +
        '<tr><td style="padding:4px 0;color:#78716C;">Código ID:</td><td style="padding:4px 0;font-weight:800;color:#1B4D25;text-align:right;">' + esc_(d.clientCode || '-') + '</td></tr>' +
        '<tr><td style="padding:4px 0;color:#78716C;">CPF:</td><td style="padding:4px 0;font-weight:700;text-align:right;">' + esc_(d.cpf || '-') + '</td></tr>' +
        '<tr><td style="padding:4px 0;color:#78716C;">Causa escolhida:</td><td style="padding:4px 0;font-weight:700;color:#2E7D32;text-align:right;">' + esc_(d.cause || 'Instituto CRESCER') + '</td></tr>' +
      '</table>' +
    '</div>' +
    '<div style="background-color:#F0FDF4;border:1px solid #BBF7D0;border-radius:14px;padding:14px;font-size:13px;line-height:1.55;color:#166534;margin-bottom:18px;">' +
      '<strong>Como funciona seu Clube Doa Anjo:</strong><br/>' +
      '• Doe a partir de <strong>R$ 20,00</strong> e receba <strong>15% em Pontos Anjo</strong>.<br/>' +
      '• Troque na <strong>Lojinha CRESCER</strong> e no <strong>Lojão de Prêmios &amp; Recargas</strong> (pode completar com Pix/R$ ou trocar pontos por nova doação).<br/>' +
      '• Doando continuamente, seus pontos acumulam sem limite (3 meses sem doar zeram o saldo).' +
    '</div>' +
    '<div style="text-align:center;">' +
      '<a href="' + CONFIG_CRESCER.SITE_URL + '" style="display:inline-block;background-color:#E67E22;color:#FFFFFF;font-weight:800;font-size:14px;padding:12px 24px;border-radius:12px;text-decoration:none;">Acessar meu Clube Doa Anjo</a>' +
    '</div>';

  return montarEnvelopeOficial_(
    'Bem-vinda ao Clube Doa Anjo',
    'Obrigada pelo seu apoio!',
    'Seu cadastro de Doador Ativo está confirmado no Instituto CRESCER',
    corpo
  );
}

function montarHtmlDoacao_(d) {
  const pct = Number(d.conversionPercent || 15);
  const socialPct = 100 - pct;
  const corpo = '' +
    '<p style="margin:0 0 14px 0;font-size:15px;line-height:1.5;">Olá, <strong style="color:#1B4D25;">' + esc_(d.donorName || 'Anjo') + '</strong>!</p>' +
    '<p style="margin:0 0 16px 0;font-size:14px;line-height:1.6;color:#44403C;">Recebemos a sua contribuição solidária! Graças ao seu gesto de carinho, o <strong>Instituto CRESCER</strong> continua levando educação, cultura, proteção e dignidade para quem mais precisa.</p>' +
    '<div style="background-color:#FAF9F5;border:1px solid #2E7D32;border-left:5px solid #1B4D25;border-radius:14px;padding:16px;margin-bottom:18px;">' +
      '<div style="font-size:11px;font-weight:800;color:#1B4D25;text-transform:uppercase;margin-bottom:8px;">Comprovante de Doação &amp; Pontos Anjo</div>' +
      '<table style="width:100%;font-size:13px;border-collapse:collapse;">' +
        '<tr><td style="padding:4px 0;color:#78716C;">Código ID:</td><td style="padding:4px 0;font-weight:800;color:#1B4D25;text-align:right;">' + esc_(d.clientCode || '-') + '</td></tr>' +
        '<tr><td style="padding:4px 0;color:#78716C;">Modalidade:</td><td style="padding:4px 0;font-weight:700;text-align:right;">' + esc_(d.modeLabel || 'Doação Solidária') + '</td></tr>' +
        '<tr><td style="padding:4px 0;color:#78716C;">Projeto apoiado:</td><td style="padding:4px 0;font-weight:700;text-align:right;">' + esc_(d.project || 'Instituto CRESCER') + '</td></tr>' +
        '<tr><td style="padding:4px 0;color:#78716C;">Valor da doação:</td><td style="padding:4px 0;font-weight:800;font-size:15px;color:#1B4D25;text-align:right;">' + esc_(d.amount || '-') + '</td></tr>' +
        '<tr><td style="padding:4px 0;color:#78716C;">Impacto Social (' + socialPct + '%):</td><td style="padding:4px 0;font-weight:700;color:#2E7D32;text-align:right;">' + esc_(d.socialVal || '-') + '</td></tr>' +
        '<tr><td style="padding:4px 0;color:#78716C;">Pontos Anjo ganhos (' + pct + '%):</td><td style="padding:4px 0;font-weight:800;color:#C96514;text-align:right;">+' + esc_(d.pointsEarned || 0) + ' pts</td></tr>' +
        '<tr><td style="padding:6px 0 0 0;border-top:1px solid #E7E5E4;font-weight:700;color:#1B4D25;">Novo saldo na Carteira:</td><td style="padding:6px 0 0 0;border-top:1px solid #E7E5E4;font-weight:800;color:#1B4D25;text-align:right;">' + esc_(d.totalPoints || 0) + ' Pontos Anjo</td></tr>' +
      '</table>' +
    '</div>' +
    '<div style="text-align:center;">' +
      '<a href="' + CONFIG_CRESCER.SITE_URL + '" style="display:inline-block;background-color:#1B4D25;color:#F4C430;font-weight:800;font-size:14px;padding:12px 24px;border-radius:12px;text-decoration:none;">Ver minha Carteira e Prêmios</a>' +
    '</div>';

  return montarEnvelopeOficial_(
    'Gratidão pela sua Doação',
    'Sua doação transforma vidas!',
    'Comprovante oficial e Pontos Anjo creditados no Instituto CRESCER',
    corpo
  );
}

function esc_(val) {
  return String(val == null ? '' : val)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function respostaJson(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function testarEnvioEPlanilha() {
  const emailTeste = Session.getActiveUser().getEmail() || CONFIG_CRESCER.EMAIL_COPIA_GESTAO;
  const dadosCadastro = {
    to: emailTeste,
    donorName: 'Patrícia Helena (Teste)',
    clientCode: 'ANJO-2026-0145-CE',
    cpf: '000.000.000-00',
    cause: 'Educação & Cultura Infantil',
    totalAngels: 145
  };
  const dadosDoacao = {
    to: emailTeste,
    donorName: 'Patrícia Helena (Teste)',
    clientCode: 'ANJO-2026-0145-CE',
    cpf: '000.000.000-00',
    modeLabel: 'Doação Contínua Mensal',
    project: 'Fundo Geral & Cestas Básicas',
    amount: 'R$ 50,00',
    socialVal: 'R$ 42,50',
    pointsEarned: 750,
    totalPoints: 1250,
    conversionPercent: 15
  };
  registrarCadastroNaPlanilha_(dadosCadastro);
  registrarDoacaoNaPlanilha_(dadosDoacao);
  MailApp.sendEmail(emailTeste, '[TESTE] Obrigada pelo apoio! Bem-vinda ao Doa Anjo', 'Teste cadastro', {
    name: CONFIG_CRESCER.NOME_REMETENTE,
    htmlBody: montarHtmlCadastro_(dadosCadastro)
  });
  MailApp.sendEmail(emailTeste, '[TESTE] Comprovante & Gratidão — Doação de R$ 50,00', 'Teste doação', {
    name: CONFIG_CRESCER.NOME_REMETENTE,
    htmlBody: montarHtmlDoacao_(dadosDoacao)
  });
}
