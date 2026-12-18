/**
 * WordClone - Motor de IA Local 100% Gratuito
 * - Prompt-to-Document (Contratos, NDA, Procuracoes, Atas, Relatorios, Propostas)
 * - Revisao Ortografica / Ajustes de Tom / Expandir / Resumir localmente
 */
(function (root, factory) {
  const api = factory(root);
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  if (root) root.WordLocalAI = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function (root) {
  function core() {
    if (root && root.OfficeLocalAICore) return root.OfficeLocalAICore;
    if (typeof require === 'function') return require('../../js/office-local-ai-core.js');
    throw new Error('OfficeLocalAICore não carregado.');
  }

  const H1_STYLE = 'color: #185abd; text-align: center; margin-bottom: 24px; font-weight: 800;';
  const H2_STYLE = 'color: #0f172a; margin-top: 24px; margin-bottom: 8px; font-weight: 700;';
  const P_STYLE = 'text-align: justify; line-height: 1.6; margin-bottom: 12px; text-indent: 2.5em;';
  const TBL_STYLE = 'width: 100%; border-collapse: collapse; margin: 16px 0; border: 1px solid #cbd5e1;';

  function p(txt) {
    return `<p style="${P_STYLE}">${core().escapeHtml(txt)}</p>`;
  }
  function h1(txt) {
    return `<h1 style="${H1_STYLE}">${core().escapeHtml(txt)}</h1>`;
  }
  function h2(txt) {
    return `<h2 style="${H2_STYLE}">${core().escapeHtml(txt)}</h2>`;
  }

  function signatureBlock(lang, leftRole, rightRole) {
    const isEn = lang === 'en';
    const today = new Date().toLocaleDateString(isEn ? 'en-US' : 'pt-BR');
    return `
      <p style="margin-top: 28px; text-align: right;">${isEn ? 'Date' : 'Local e data'}: ________________________, ${core().escapeHtml(today)}.</p>
      <table style="width: 100%; margin-top: 32px; border-collapse: collapse;">
        <tr>
          <td style="width: 48%; text-align: center; padding-top: 12px;">
            ________________________________________<br>
            <strong>${core().escapeHtml(leftRole)}</strong>
          </td>
          <td style="width: 4%;"></td>
          <td style="width: 48%; text-align: center; padding-top: 12px;">
            ________________________________________<br>
            <strong>${core().escapeHtml(rightRole)}</strong>
          </td>
        </tr>
      </table>
    `;
  }

  function titleCaseName(str) {
    const lowerWords = new Set(['de', 'da', 'do', 'dos', 'das', 'e', 'em', 'por', 'para', 'of', 'and', 'the']);
    return String(str || '')
      .trim()
      .replace(/\s+/g, ' ')
      .split(' ')
      .map((word, idx) => {
        if (!word) return '';
        if (/^[A-Z0-9\/.-]{2,6}$/.test(word) && /[A-Z]/.test(word)) return word;
        const low = word.toLowerCase();
        if (idx > 0 && lowerWords.has(low)) return low;
        return low.charAt(0).toUpperCase() + low.slice(1);
      })
      .join(' ');
  }

  function extractParties(promptText) {
    const src = String(promptText || '').trim();
    const out = {
      partyA: null,
      roleA: null,
      partyB: null,
      roleB: null,
      seller: null,
      sellerRole: null,
      buyer: null,
      buyerRole: null,
      landlord: null,
      tenant: null,
      client: null,
      provider: null
    };

    const assignByRole = (name, roleRaw) => {
      const cleanName = titleCaseName(name);
      const roleNorm = core().normalizeText(roleRaw || '');
      if (!cleanName) return;
      if (/(vendedor|seller|alienante)/.test(roleNorm)) {
        out.seller = cleanName;
        out.sellerRole = String(roleRaw || '').trim().toUpperCase();
      } else if (/(comprador|buyer|adquirente)/.test(roleNorm)) {
        out.buyer = cleanName;
        out.buyerRole = String(roleRaw || '').trim().toUpperCase();
      } else if (/(locador|landlord|proprietario)/.test(roleNorm)) {
        out.landlord = cleanName;
      } else if (/(locatario|inquilino|tenant)/.test(roleNorm)) {
        out.tenant = cleanName;
      } else if (/(contratante|cliente|client)/.test(roleNorm)) {
        out.client = cleanName;
      } else if (/(contratad|prestador|fornecedor|provider)/.test(roleNorm)) {
        out.provider = cleanName;
      }
    };

    const withRoles = src.match(/\b(?:entre|between)\s+([^()\n,;]+?)\s*\(([^()]{2,32})\)\s+(?:e|and)\s+([^()\n,;]+?)\s*\(([^()]{2,32})\)/i);
    if (withRoles) {
      out.partyA = titleCaseName(withRoles[1]);
      out.roleA = withRoles[2].trim();
      out.partyB = titleCaseName(withRoles[3]);
      out.roleB = withRoles[4].trim();
      assignByRole(out.partyA, out.roleA);
      assignByRole(out.partyB, out.roleB);
      return out;
    }

    const plainBetween = src.match(/\b(?:entre|between)\s+([A-Za-zÀ-ÿ0-9 .'-]{3,55}?)\s+(?:e|and)\s+([A-Za-zÀ-ÿ0-9 .'-]{3,55}?)(?=\s+(?:no valor|pelo valor|valor|com prazo|prazo|para|referente|por R\$|por US\$)|[,;.\n]|$)/i);
    if (plainBetween) {
      out.partyA = titleCaseName(plainBetween[1]);
      out.partyB = titleCaseName(plainBetween[2]);
    }

    const sellerMatch = src.match(/\bvendedor(?:a)?\s*[:\-]?\s*([A-Za-zÀ-ÿ .'-]{3,50}?)(?=\s+(?:e|comprador|no valor|pelo)|[,;.\n()]|$)/i);
    const buyerMatch = src.match(/\bcomprador(?:a)?\s*[:\-]?\s*([A-Za-zÀ-ÿ .'-]{3,50}?)(?=\s+(?:e|vendedor|no valor|pelo)|[,;.\n()]|$)/i);
    if (sellerMatch) out.seller = titleCaseName(sellerMatch[1]);
    if (buyerMatch) out.buyer = titleCaseName(buyerMatch[1]);

    return out;
  }

  function extractVehicleInfo(promptText) {
    const src = String(promptText || '').trim();
    const yearMatch = src.match(/\b(19[6-9]\d|20[0-3]\d)\b/);
    const plateMatch = src.match(/\b([A-Z]{3}-?\d[A-Z0-9]\d{2})\b/i);

    let model = '';
    const afterKeyword = src.match(/\b(?:ve[ií]culo|autom[oó]vel|carro|moto(?:cicleta)?|caminhonete|caminh[aã]o|vehicle|car)\s+(?:marca\/modelo\s+|modelo\s+)?([A-Za-zÀ-ÿ0-9 .\/-]{2,48}?)(?=\s+(?:entre|between|de propriedade|pertencente|no valor|pelo valor|valor|placa|chassi|renavam|para|com)\b|[,;.\n]|$)/i);
    if (afterKeyword && afterKeyword[1]) {
      model = titleCaseName(afterKeyword[1]);
    } else {
      const brandMatch = src.match(/\b((?:ford|chevrolet|gm|fiat|volkswagen|vw|toyota|honda|hyundai|renault|nissan|jeep|peugeot|citro[eë]n|bmw|mercedes|audi|kia|mitsubishi|yamaha|suzuki|byd|chery|volvo)\s+[A-Za-zÀ-ÿ0-9.-]+(?:\s+[A-Za-zÀ-ÿ0-9.-]+){0,2})/i);
      if (brandMatch && brandMatch[1]) {
        model = titleCaseName(brandMatch[1]);
      }
    }

    const year = yearMatch ? yearMatch[1] : '';
    if (model && year && !model.includes(year)) {
      model = `${model} ${year}`;
    }

    return {
      label: model || (year ? `Veículo ano ${year}` : '[Marca / Modelo / Versão]'),
      year: year || '[Ano/Modelo]',
      plate: plateMatch ? plateMatch[1].toUpperCase() : '[ABC-0D00]'
    };
  }

  function markdownToWordHtml(mdText, fallbackTitle = '') {
    const c = core();
    let cleaned = String(mdText || '').trim();
    const fenced = cleaned.match(/^```(?:markdown|md)?\s*([\s\S]*?)```$/i);
    if (fenced) cleaned = fenced[1].trim();

    const lines = cleaned.split(/\r?\n/);
    const blocks = [];
    let listItems = [];
    let title = '';

    const formatInline = (txt) => c.escapeHtml(txt)
      .replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>')
      .replace(/\*(.+?)\*/g, '<em>$1</em>');

    const flushList = () => {
      if (listItems.length) {
        blocks.push(`<ul style="margin-bottom:14px;padding-left:28px;">${listItems.map((it) => `<li style="margin-bottom:6px;line-height:1.55;">${formatInline(it)}</li>`).join('')}</ul>`);
        listItems = [];
      }
    };

    for (const rawLine of lines) {
      const line = rawLine.trim();
      if (!line) {
        flushList();
        continue;
      }
      if (/^#{1}\s+/.test(line)) {
        flushList();
        const heading = line.replace(/^#{1}\s+/, '').replace(/\*\*/g, '').trim();
        if (!title) title = heading;
        blocks.push(h1(heading));
      } else if (/^#{2,4}\s+/.test(line)) {
        flushList();
        const sub = line.replace(/^#{2,4}\s+/, '').replace(/\*\*/g, '').trim();
        blocks.push(h2(sub));
      } else if (/^[-*•]\s+/.test(line) || /^\d+\.\s+/.test(line)) {
        const item = line.replace(/^(?:[-*•]|\d+\.)\s+/, '').trim();
        listItems.push(item);
      } else {
        flushList();
        blocks.push(`<p style="${P_STYLE}">${formatInline(line)}</p>`);
      }
    }
    flushList();

    return {
      title: title || fallbackTitle || 'Documento Gerado',
      html: blocks.join('')
    };
  }

  function generateDocument(promptText, tone = 'formal', lang = 'pt') {
    const c = core();
    const resolvedLang = c.detectLanguage(promptText, lang);
    const isEn = resolvedLang === 'en';
    const norm = c.normalizeText(promptText);
    const entities = c.extractEntities(promptText);
    const parties = extractParties(promptText);
    const hasExplicitDeadline = entities.deadlines.length > 0;
    const deadline = hasExplicitDeadline ? entities.deadlines[0] : (isEn ? '12 (twelve) months' : '12 (doze) meses');
    const hasExplicitAmount = entities.amounts.length > 0;
    const amountValue = hasExplicitAmount ? entities.amounts[0] : null;
    const amountPhrasePt = hasExplicitAmount
      ? `o valor total de ${amountValue}`
      : 'o valor total acordado de R$ [0,00] ([valor por extenso])';
    const amountPhraseEn = hasExplicitAmount
      ? `the total amount of ${amountValue}`
      : 'the agreed total price of [USD 0.00]';

    if (/(confidencial|sigilo|\bnda\b|non-disclosure)/.test(norm)) {
      const title = isEn ? 'Non-Disclosure Agreement (NDA)' : 'Acordo de Confidencialidade e Sigilo (NDA)';
      const html = isEn
        ? [
            h1('MUTUAL NON-DISCLOSURE AGREEMENT (NDA)'),
            p(`This Non-Disclosure Agreement ("Agreement") is entered into between DISCLOSING PARTY and RECEIVING PARTY concerning: ${promptText}.`),
            h2('SECTION 1 - DEFINITION OF CONFIDENTIAL INFORMATION'),
            p('Confidential Information includes all technical, commercial, financial, architectural, customer, source code, and strategic materials shared orally, electronically, or in writing under this Agreement.'),
            h2('SECTION 2 - OBLIGATIONS OF NON-DISCLOSURE & RESTRICTED USE'),
            p('The Receiving Party agrees to protect all Confidential Information with at least the same degree of care used for its own proprietary records, limiting disclosure strictly to personnel with a verified need to know.'),
            h2('SECTION 3 - TERM & REMEDIES'),
            p(`Confidentiality obligations shall remain valid for ${deadline} following disclosure or termination. Unauthorized disclosure entitles the injured party to injunctive relief and indemnification.`),
            h2('SECTION 4 - GOVERNING LAW'),
            p('This Agreement shall be governed and construed in accordance with applicable statutory laws, with competent jurisdiction elected by the parties.'),
            signatureBlock('en', 'Disclosing Party', 'Receiving Party')
          ].join('')
        : [
            h1('ACORDO DE CONFIDENCIALIDADE E SIGILO (NDA)'),
            p(`Pelo presente instrumento particular, as PARTES celebram o presente Acordo de Confidencialidade tendo por objeto: ${promptText}.`),
            h2('CLÁUSULA PRIMEIRA - DO OBJETO E INFORMAÇÕES CONFIDENCIAIS'),
            p('Consideram-se Informações Confidenciais quaisquer documentos, códigos-fonte, planilhas, dados comerciais, financeiros, clientes ou estratégias reveladas verbalmente, fisicamente ou por meio digital durante as tratativas entre as partes.'),
            h2('CLÁUSULA SEGUNDA - DAS OBRIGAÇÕES DE SIGILO'),
            p('A Parte Receptora obriga-se a manter absoluto sigilo, abstendo-se de copiar, reproduzir ou divulgar tais informações a terceiros sem autorização prévia e expressa por escrito.'),
            h2('CLÁUSULA TERCEIRA - DO PRAZO E PENALIDADES'),
            p(`A obrigação de confidencialidade vigorará pelo prazo de ${deadline} após o encerramento das tratativas ou vínculo contratual. O descumprimento sujeitará o infrator à reparação integral de perdas e danos.`),
            h2('CLÁUSULA QUARTA - DO FORO'),
            p('Fica eleito o foro da comarca competente para dirimir quaisquer dúvidas oriundas deste Acordo.'),
            signatureBlock('pt', 'Parte Reveladora', 'Parte Receptora')
          ].join('');
      return { title, html };
    }

    if (/(procuracao|ad judicia|power of attorney)/.test(norm)) {
      const title = isEn ? 'General Power of Attorney' : 'Procuração Ad Judicia';
      const html = isEn
        ? [
            h1('GENERAL POWER OF ATTORNEY'),
            p(`By this Power of Attorney, the GRANTOR hereby appoints and authorizes the ATTORNEY-IN-FACT to act on Grantor's behalf regarding: ${promptText}.`),
            h2('SECTION 1 - GRANTED POWERS'),
            p('The Attorney-in-Fact is granted broad powers to represent the Grantor before administrative bodies, financial institutions, and courts, execute filings, sign acknowledgments, and perform all acts necessary for faithful execution of this mandate.'),
            h2('SECTION 2 - TERM & REVOCATION'),
            p('This mandate remains valid unless expressly revoked in writing by the Grantor.'),
            signatureBlock('en', 'Grantor', 'Witness')
          ].join('')
        : [
            h1('PROCURAÇÃO AD JUDICIA ET EXTRA'),
            p(`OUTORGANTE: [Nome Completo], [nacionalidade], [estado civil], [profissão], inscrito no CPF sob nº [000.000.000-00], residente e domiciliado em [Endereço Completo].`),
            p(`OUTORGADO(A): [Nome do(a) Advogado(a) ou Procurador(a)], inscrito(a) na OAB/[UF] sob nº [00000], com escritório profissional em [Endereço].`),
            h2('PODERES OUTORGADOS'),
            p(`Pelo presente instrumento de mandato, o(a) Outorgante confere amplos poderes da cláusula "ad judicia et extra" para representá-lo(a) em qualquer juízo, instância ou repartição pública, especificamente para: ${promptText}.`),
            p('Concedem-se ainda poderes específicos para requerer documentos, transigir, firmar acordos, dar e receber quitação e substabelecer, com ou sem reserva de iguais poderes.'),
            signatureBlock('pt', 'Outorgante', 'Testemunha')
          ].join('');
      return { title, html };
    }

    const isVehicleSale = /(veicul|automovel|carro|moto|motocicleta|caminhonete|caminhao|vehicle|car|placa|chassi|renavam|\bford\b|chevrolet|fiat|volkswagen|\bvw\b|toyota|honda|hyundai|renault|nissan|jeep|peugeot|citroen|bmw|mercedes|audi|yamaha|suzuki)/.test(norm)
      && /(compra|venda|contrato|sale|purchase|bill of sale|acordo)/.test(norm);

    if (isVehicleSale) {
      const vehicle = extractVehicleInfo(promptText);
      const sellerName = parties.seller || parties.partyA || (isEn ? '[Seller Full Name]' : '[Nome Completo do Vendedor]');
      const buyerName = parties.buyer || parties.partyB || (isEn ? '[Buyer Full Name]' : '[Nome Completo do Comprador]');
      const sellerRoleLabel = parties.sellerRole || (isEn ? 'SELLER' : 'VENDEDOR(A)');
      const buyerRoleLabel = parties.buyerRole || (isEn ? 'BUYER' : 'COMPRADOR(A)');
      const title = isEn
        ? `Vehicle Purchase and Sale Agreement - ${vehicle.label}`
        : `Contrato de Compra e Venda de Veículo - ${vehicle.label}`;

      const html = isEn
        ? [
            h1('VEHICLE PURCHASE AND SALE AGREEMENT'),
            p(`SELLER: ${sellerName}, ID/Tax ID [000.000.000-00], residing at [Full Address], hereinafter referred to as ${sellerRoleLabel}.`),
            p(`BUYER: ${buyerName}, ID/Tax ID [000.000.000-00], residing at [Full Address], hereinafter referred to as ${buyerRoleLabel}.`),
            h2('SECTION 1 - OBJECT (VEHICLE IDENTIFICATION)'),
            p(`By this private instrument, the ${sellerRoleLabel} agrees to sell and transfer to the ${buyerRoleLabel} the motor vehicle identified as ${vehicle.label}, with full ownership free of undisclosed liens.`),
            `<table style="${TBL_STYLE}"><tr><th style="padding:8px;border:1px solid #cbd5e1;text-align:left;">Vehicle / Model</th><td style="padding:8px;border:1px solid #cbd5e1;">${c.escapeHtml(vehicle.label)}</td><th style="padding:8px;border:1px solid #cbd5e1;text-align:left;">Year</th><td style="padding:8px;border:1px solid #cbd5e1;">${c.escapeHtml(vehicle.year)}</td></tr><tr><th style="padding:8px;border:1px solid #cbd5e1;text-align:left;">License Plate</th><td style="padding:8px;border:1px solid #cbd5e1;">${c.escapeHtml(vehicle.plate)}</td><th style="padding:8px;border:1px solid #cbd5e1;text-align:left;">VIN / Color</th><td style="padding:8px;border:1px solid #cbd5e1;">[VIN] / [Color]</td></tr></table>`,
            h2('SECTION 2 - PURCHASE PRICE & PAYMENT'),
            p(`The ${buyerRoleLabel} shall pay ${amountPhraseEn}, via [Bank Transfer / PIX / Certified Check], upon signature and delivery of vehicle documentation.`),
            h2('SECTION 3 - DELIVERY, INSPECTION & TITLE TRANSFER'),
            p(`The vehicle is delivered in its current inspected condition ("as-is"), together with keys and official registration documents. Title transfer before the DMV/Motor Vehicle Authority shall be completed within 30 (thirty) days from delivery.`),
            h2('SECTION 4 - TAXES, FINES & LIABILITIES'),
            p(`All traffic fines, taxes, and encumbrances incurred prior to delivery are the sole responsibility of the ${sellerRoleLabel}. All obligations arising from the delivery date onward are assumed by the ${buyerRoleLabel}.`),
            h2('SECTION 5 - GOVERNING LAW & JURISDICTION'),
            p('Any dispute arising out of this Agreement shall be settled before the competent court of the parties\' elected jurisdiction.'),
            signatureBlock('en', `${sellerName} (${sellerRoleLabel})`, `${buyerName} (${buyerRoleLabel})`)
          ].join('')
        : [
            h1('CONTRATO PARTICULAR DE COMPRA E VENDA DE VEÍCULO'),
            p(`${sellerRoleLabel}: ${sellerName}, [nacionalidade], [estado civil], [profissão], portador(a) do RG nº [00.000.000-0] e inscrito(a) no CPF sob nº [000.000.000-00], residente e domiciliado(a) em [Endereço Completo].`),
            p(`${buyerRoleLabel}: ${buyerName}, [nacionalidade], [estado civil], [profissão], portador(a) do RG nº [00.000.000-0] e inscrito(a) no CPF sob nº [000.000.000-00], residente e domiciliado(a) em [Endereço Completo].`),
            p('As partes acima identificadas têm, entre si, justo e acertado o presente Contrato Particular de Compra e Venda de Veículo, que se regerá pelas cláusulas e condições seguintes:'),
            h2('CLÁUSULA PRIMEIRA - DO OBJETO (IDENTIFICAÇÃO DO VEÍCULO)'),
            p(`O presente contrato tem por objeto a compra e venda do veículo ${vehicle.label}, de propriedade legítima do(a) ${sellerRoleLabel}, livre e desembaraçado de quaisquer ônus judiciais, bloqueios ou restrições financeiras não informadas.`),
            `<table style="${TBL_STYLE}"><tr><th style="padding:8px;border:1px solid #cbd5e1;text-align:left;background:#f8fafc;">Marca / Modelo</th><td style="padding:8px;border:1px solid #cbd5e1;">${c.escapeHtml(vehicle.label)}</td><th style="padding:8px;border:1px solid #cbd5e1;text-align:left;background:#f8fafc;">Ano / Modelo</th><td style="padding:8px;border:1px solid #cbd5e1;">${c.escapeHtml(vehicle.year)}</td></tr><tr><th style="padding:8px;border:1px solid #cbd5e1;text-align:left;background:#f8fafc;">Placa</th><td style="padding:8px;border:1px solid #cbd5e1;">${c.escapeHtml(vehicle.plate)}</td><th style="padding:8px;border:1px solid #cbd5e1;text-align:left;background:#f8fafc;">Cor / Combustível</th><td style="padding:8px;border:1px solid #cbd5e1;">[Cor] / [Flex / Gasolina]</td></tr><tr><th style="padding:8px;border:1px solid #cbd5e1;text-align:left;background:#f8fafc;">RENAVAM</th><td style="padding:8px;border:1px solid #cbd5e1;">[00000000000]</td><th style="padding:8px;border:1px solid #cbd5e1;text-align:left;background:#f8fafc;">Chassi</th><td style="padding:8px;border:1px solid #cbd5e1;">[00000000000000000]</td></tr></table>`,
            h2('CLÁUSULA SEGUNDA - DO PREÇO E FORMA DE PAGAMENTO'),
            p(`Pela aquisição do veículo descrito na Cláusula Primeira, o(a) ${buyerRoleLabel} pagará ao(à) ${sellerRoleLabel} ${amountPhrasePt}, mediante [PIX / Transferência Bancária / Pagamento à vista ou parcelado], servindo o respectivo comprovante como recibo de quitação.`),
            h2('CLÁUSULA TERCEIRA - DA ENTREGA E ESTADO DE CONSERVAÇÃO'),
            p(`O veículo é entregue nesta data ao(à) ${buyerRoleLabel}, acompanhado de chaves, manual e documentação obrigatória (CRLV-e / ATPV-e), declarando o(a) ${buyerRoleLabel} ter vistoriado e conferido o bem, recebendo-o no estado de conservação e funcionamento em que se encontra.`),
            h2('CLÁUSULA QUARTA - DA TRANSFERÊNCIA JUNTO AO DETRAN'),
            p(`O(a) ${buyerRoleLabel} obriga-se a providenciar a transferência de propriedade do veículo junto ao DETRAN no prazo legal de 30 (trinta) dias a contar da assinatura da ATPV-e/CRV, nos termos do art. 233 do Código de Trânsito Brasileiro, arcando com as taxas cartorárias e de transferência. Fica autorizado o(a) ${sellerRoleLabel} a realizar a Comunicação de Venda junto ao órgão de trânsito.`),
            h2('CLÁUSULA QUINTA - DAS MULTAS, IPVA E DÉBITOS'),
            p(`Todas as multas de trânsito, débitos de IPVA, licenciamento e encargos incidentes sobre o veículo até a data e hora da efetiva entrega são de responsabilidade exclusiva do(a) ${sellerRoleLabel}. A partir da entrega das chaves, o(a) ${buyerRoleLabel} assume integral responsabilidade civil, criminal e administrativa pelo uso do veículo e por eventuais infrações futuras.`),
            h2('CLÁUSULA SEXTA - DA IRREVOGABILIDADE E DO FORO'),
            p('O presente contrato é firmado em caráter irrevogável e irretratável, obrigando as partes, seus herdeiros e sucessores. Fica eleito o foro da comarca de [Cidade/UF] para dirimir quaisquer questões oriundas deste instrumento, com renúncia expressa a qualquer outro.'),
            signatureBlock('pt', `${sellerName} — ${sellerRoleLabel}`, `${buyerName} — ${buyerRoleLabel}`)
          ].join('');
      return { title, html };
    }

    if (/(compra e venda|purchase and sale|bill of sale)/.test(norm)) {
      const sellerName = parties.seller || parties.partyA || (isEn ? '[Seller Name]' : '[Nome Completo / Razão Social do Vendedor]');
      const buyerName = parties.buyer || parties.partyB || (isEn ? '[Buyer Name]' : '[Nome Completo / Razão Social do Comprador]');
      const title = isEn ? 'Purchase and Sale Agreement' : 'Contrato de Compra e Venda';
      const html = isEn
        ? [
            h1('PURCHASE AND SALE AGREEMENT'),
            p(`SELLER: ${sellerName} | BUYER: ${buyerName}.`),
            h2('1. OBJECT OF SALE'),
            p(`Seller agrees to sell and transfer ownership to Buyer of the asset described as: ${promptText}.`),
            h2('2. PRICE & PAYMENT'),
            p(`Buyer shall pay ${amountPhraseEn} according to the payment schedule agreed between the parties.`),
            h2('3. DELIVERY, TRANSFER & WARRANTIES'),
            p('Seller warrants lawful title free of undisclosed liens and agrees to sign all transfer documents upon payment clearance.'),
            h2('4. GOVERNING LAW'),
            p('This Agreement is binding upon both parties and governed by applicable law.'),
            signatureBlock('en', `${sellerName} (Seller)`, `${buyerName} (Buyer)`)
          ].join('')
        : [
            h1('CONTRATO PARTICULAR DE COMPRA E VENDA'),
            p(`VENDEDOR(A): ${sellerName}, inscrito(a) no CPF/CNPJ sob nº [000.000.000-00], residente/sediado(a) em [Endereço Completo].`),
            p(`COMPRADOR(A): ${buyerName}, inscrito(a) no CPF/CNPJ sob nº [000.000.000-00], residente/sediado(a) em [Endereço Completo].`),
            h2('CLÁUSULA PRIMEIRA - DO OBJETO'),
            p(`Pelo presente instrumento, o(a) VENDEDOR(A) vende e transfere ao(à) COMPRADOR(A) o bem descrito a seguir: ${promptText}.`),
            h2('CLÁUSULA SEGUNDA - DO PREÇO E FORMA DE PAGAMENTO'),
            p(`O(a) COMPRADOR(A) pagará ao(à) VENDEDOR(A) ${amountPhrasePt}, na forma e condições acordadas entre as partes, dando-se quitação após a efetiva compensação.`),
            h2('CLÁUSULA TERCEIRA - DA POSSE, ENTREGA E ÔNUS'),
            p('A posse do bem será transferida mediante assinatura e cumprimento das condições de pagamento, declarando o(a) VENDEDOR(A) que o bem encontra-se livre de ônus, dívidas ou gravames anteriores.'),
            h2('CLÁUSULA QUARTA - DA RESCISÃO E FORO'),
            p('Fica eleito o foro da comarca de [Cidade/UF] para dirimir quaisquer controvérsias decorrentes deste contrato.'),
            signatureBlock('pt', `${sellerName} (Vendedor)`, `${buyerName} (Comprador)`)
          ].join('');
      return { title, html };
    }

    if (/(locacao|aluguel|lease agreement|rental agreement)/.test(norm)) {
      const landlordName = parties.landlord || parties.partyA || (isEn ? '[Landlord Name]' : '[Nome do Locador]');
      const tenantName = parties.tenant || parties.partyB || (isEn ? '[Tenant Name]' : '[Nome do Locatário]');
      const title = isEn ? 'Lease / Rental Agreement' : 'Contrato de Locação';
      const html = isEn
        ? [
            h1('LEASE / RENTAL AGREEMENT'),
            p(`LANDLORD: ${landlordName} | TENANT: ${tenantName}.`),
            h2('1. LEASED PROPERTY & TERM'),
            p(`Landlord leases to Tenant the property/asset described in: ${promptText}, for a term of ${deadline}.`),
            h2('2. RENT & PAYMENT'),
            p(`Monthly rent is set at ${amountPhraseEn}, due on the agreed monthly payment date.`),
            h2('3. MAINTENANCE & TERMINATION'),
            p('Tenant shall maintain the premises in good condition and return them upon expiration as documented in the inspection report.'),
            signatureBlock('en', `${landlordName} (Landlord)`, `${tenantName} (Tenant)`)
          ].join('')
        : [
            h1('CONTRATO PARTICULAR DE LOCAÇÃO'),
            p(`LOCADOR(A): ${landlordName}, inscrito(a) no CPF/CNPJ sob nº [000.000.000-00], residente/sediado(a) em [Endereço].`),
            p(`LOCATÁRIO(A): ${tenantName}, inscrito(a) no CPF/CNPJ sob nº [000.000.000-00], residente/sediado(a) em [Endereço].`),
            h2('CLÁUSULA PRIMEIRA - DO OBJETO E PRAZO'),
            p(`O(a) LOCADOR(A) cede em locação ao(à) LOCATÁRIO(A) o bem/imóvel referido em: ${promptText}, pelo prazo de ${deadline}.`),
            h2('CLÁUSULA SEGUNDA - DO VALOR DO ALUGUEL E REAJUSTE'),
            p(`O aluguel mensal ajustado corresponde a ${amountPhrasePt}, com vencimento todo dia [05] de cada mês, reajustado anualmente pelo IPCA ou índice legal vigente.`),
            h2('CLÁUSULA TERCEIRA - CONSERVAÇÃO, VISTORIA E RESCISÃO'),
            p('O(a) LOCATÁRIO(A) compromete-se a zelar pela conservação do bem e devolvê-lo nas condições descritas no termo de vistoria. A rescisão antecipada observará a legislação vigente (Lei nº 8.245/91).'),
            signatureBlock('pt', `${landlordName} (Locador)`, `${tenantName} (Locatário)`)
          ].join('');
      return { title, html };
    }

    if (/(contrato|prestacao de servicos|master services|msa|agreement)/.test(norm)) {
      const clientName = parties.client || parties.partyA || (isEn ? '[Client Name / Company]' : '[Razão Social / Nome]');
      const providerName = parties.provider || parties.partyB || (isEn ? '[Service Provider Name]' : '[Razão Social / Nome]');
      const title = isEn ? 'Master Services Agreement' : 'Contrato de Prestação de Serviços';
      const html = isEn
        ? [
            h1('MASTER SERVICES AGREEMENT (MSA)'),
            p(`This Master Services Agreement is entered into between ${clientName} ("Client") and ${providerName} ("Provider") regarding: ${promptText}.`),
            h2('1. SCOPE OF SERVICES & TIMELINE'),
            p(`Provider shall deliver the technical and operational scope agreed over an estimated term of ${deadline}, observing agreed quality milestones.`),
            h2('2. FEES & PAYMENT TERMS'),
            p(`Compensation is established at ${amountPhraseEn}, payable against verified milestone deliveries and valid invoice submission.`),
            h2('3. INTELLECTUAL PROPERTY & CONFIDENTIALITY'),
            p('Custom deliverables fully paid under this Agreement shall belong to Client, while both parties agree to maintain strict confidentiality over proprietary business data.'),
            h2('4. TERMINATION & GOVERNING LAW'),
            p('Either party may terminate upon 30 days written notice or immediately upon uncured material breach. Governed by applicable law.'),
            signatureBlock('en', `${clientName} (Client)`, `${providerName} (Service Provider)`)
          ].join('')
        : [
            h1('CONTRATO DE PRESTAÇÃO DE SERVIÇOS'),
            p(`CONTRATANTE: ${clientName}, inscrita no CNPJ/CPF sob nº [00.000.000/0001-00], com sede/endereço em [Endereço Completo].`),
            p(`CONTRATADA: ${providerName}, inscrita no CNPJ/CPF sob nº [00.000.000/0001-00], com sede/endereço em [Endereço Completo].`),
            h2('CLÁUSULA PRIMEIRA - DO OBJETO'),
            p(`O presente contrato tem por objeto a execução especializada dos serviços descritos pela Contratante: ${promptText}.`),
            h2('CLÁUSULA SEGUNDA - DO PRAZO E ENTREGAS'),
            p(`Os serviços serão executados ao longo do prazo estimado de ${deadline}, seguindo etapas validadas em comum acordo entre as partes.`),
            h2('CLÁUSULA TERCEIRA - DO VALOR E FORMA DE PAGAMENTO'),
            p(`Pelos serviços prestados, a Contratante pagará ${amountPhrasePt}, mediante emissão de nota fiscal ou recibo após aprovação das etapas entregues.`),
            h2('CLÁUSULA QUARTA - OBRIGAÇÕES E CONFIDENCIALIDADE'),
            p('A Contratada compromete-se a atuar com rigor técnico e confidencialidade sobre dados da Contratante, devendo a Contratante fornecer acessos e aprovações necessárias no prazo estipulado.'),
            h2('CLÁUSULA QUINTA - RESCISÃO E FORO'),
            p('Este contrato poderá ser rescindido mediante aviso prévio por escrito de 30 (trinta) dias ou imediatamente em caso de inadimplemento não sanado. Fica eleito o foro da comarca da Contratante.'),
            signatureBlock('pt', `${clientName} (Contratante)`, `${providerName} (Contratada)`)
          ].join('');
      return { title, html };
    }

    if (/(ata|reuniao|meeting minutes|deliberac|board)/.test(norm)) {
      const title = isEn ? 'Board Meeting Minutes' : 'Ata de Reunião e Deliberações';
      const html = isEn
        ? [
            h1('MEETING MINUTES & RESOLUTIONS'),
            p(`Date & Location: [Insert Date/Location] | Subject: ${promptText}.`),
            h2('1. ATTENDEES'),
            p('Chairperson: [Name] | Secretary: [Name] | Participants: [List of Attendees].'),
            h2('2. AGENDA & DELIBERATIONS'),
            p('The assembly reviewed current metrics, operational milestones, budget alignment, and strategic risks, unanimously approving immediate execution priorities.'),
            `<table style="${TBL_STYLE}"><tr><th style="padding:8px;border:1px solid #cbd5e1;text-align:left;">Action Item</th><th style="padding:8px;border:1px solid #cbd5e1;text-align:left;">Owner</th><th style="padding:8px;border:1px solid #cbd5e1;text-align:left;">Due Date</th></tr><tr><td style="padding:8px;border:1px solid #cbd5e1;">Execute approved action plan</td><td style="padding:8px;border:1px solid #cbd5e1;">Operations Lead</td><td style="padding:8px;border:1px solid #cbd5e1;">+15 days</td></tr></table>`,
            signatureBlock('en', 'Chairperson', 'Meeting Secretary')
          ].join('')
        : [
            h1('ATA DE REUNIÃO E DELIBERAÇÕES'),
            p(`Aos [dias] do mês de [mês] de [ano], reuniram-se os participantes convocados para tratar da pauta: ${promptText}.`),
            h2('1. PARTICIPANTES PRESENTES'),
            p('Coordenação: [Nome] | Secretaria: [Nome] | Demais presentes: [Listar participantes].'),
            h2('2. PAUTA E DELIBERAÇÕES APROVADAS'),
            p('Após análise dos indicadores apresentados e discussão dos encaminhamentos técnicos e financeiros, os presentes deliberaram e aprovaram as ações descritas abaixo:'),
            `<table style="${TBL_STYLE}"><tr><th style="padding:8px;border:1px solid #cbd5e1;text-align:left;">Deliberação / Tarefa</th><th style="padding:8px;border:1px solid #cbd5e1;text-align:left;">Responsável</th><th style="padding:8px;border:1px solid #cbd5e1;text-align:left;">Prazo</th></tr><tr><td style="padding:8px;border:1px solid #cbd5e1;">Executar plano aprovado na reunião</td><td style="padding:8px;border:1px solid #cbd5e1;">[Responsável]</td><td style="padding:8px;border:1px solid #cbd5e1;">${core().escapeHtml(deadline)}</td></tr></table>`,
            p('Nada mais havendo a tratar, lavrou-se a presente ata que vai assinada pelos presentes.'),
            signatureBlock('pt', 'Presidente da Mesa', 'Secretário(a)')
          ].join('');
      return { title, html };
    }

    // Relatorio Tecnico / Auditoria / Documento estruturado generico
    const cleanTitle = promptText.split(/[.\n]/)[0].trim().slice(0, 64) || (isEn ? 'Structured Document' : 'Documento Estruturado');
    const title = cleanTitle.charAt(0).toUpperCase() + cleanTitle.slice(1);
    const bullets = c.splitSentences(promptText).slice(0, 4);

    const html = isEn
      ? [
          h1(title.toUpperCase()),
          h2('1. EXECUTIVE OBJECTIVE & CONTEXT'),
          p(`This document presents the structured draft prepared for: ${promptText}. Written in a ${tone} tone.`),
          h2('2. KEY POINTS & RECOMMENDATIONS'),
          bullets.length
            ? `<ul style="margin-bottom:14px;padding-left:28px;">${bullets.map(b => `<li style="margin-bottom:6px;">${c.escapeHtml(b)}</li>`).join('')}</ul>`
            : p('1) Scope validation; 2) Execution timeline and KPI ownership; 3) Quality and compliance verification.'),
          h2('3. CONCLUSION & NEXT STEPS'),
          p('Upon review by stakeholders, the designated leads will initiate immediate rollout tracking agreed milestones.'),
          signatureBlock('en', 'Prepared By', 'Approved By')
        ].join('')
      : [
          h1(title.toUpperCase()),
          h2('1. OBJETIVO E CONTEXTUALIZAÇÃO'),
          p(`O presente documento apresenta a estrutura técnica e executiva referente a: ${promptText}.`),
          h2('2. PONTOS PRINCIPAIS E ANÁLISE'),
          bullets.length
            ? `<ul style="margin-bottom:14px;padding-left:28px;">${bullets.map(b => `<li style="margin-bottom:6px;">${c.escapeHtml(b)}</li>`).join('')}</ul>`
            : p('Contempla levantamento de escopo, diretrizes operacionais, métricas de acompanhamento e critérios de validação.'),
          h2('3. CONCLUSÃO E ENCAMINHAMENTOS'),
          p('Recomenda-se a validação formal dos pontos acima junto às partes interessadas para início imediato das atividades previstas.'),
          signatureBlock('pt', 'Responsável Técnico', 'Aprovação')
        ].join('');

    return { title, html };
  }

  function proofread(text, lang = 'pt') {
    const c = core();
    const resolvedLang = c.detectLanguage(text, lang);
    const isEn = resolvedLang === 'en';
    let out = String(text || '').trim();
    let changesCount = 0;

    const rules = isEn
      ? [
          [/\s{2,}/g, ' '],
          [/\s+([.,;:!?])/g, '$1'],
          [/([.,;:!?])([A-Za-z])/g, '$1 $2'],
          [/\bteh\b/gi, 'the'],
          [/\brecieve\b/gi, 'receive'],
          [/\bseperate\b/gi, 'separate'],
          [/\boccured\b/gi, 'occurred'],
          [/\bi\b/g, 'I']
        ]
      : [
          [/\s{2,}/g, ' '],
          [/\s+([.,;:!?])/g, '$1'],
          [/([.,;:!?])([A-Za-zÀ-ÿ])/g, '$1 $2'],
          [/\bconcerteza\b/gi, 'com certeza'],
          [/\bexcess[aã]o\b/gi, 'exceção'],
          [/\brecis[aã]o\b/gi, 'rescisão'],
          [/\batravez\b/gi, 'através'],
          [/\bbeneficiente\b/gi, 'beneficente'],
          [/\breinvindicar\b/gi, 'reivindicar'],
          [/\bparalizar\b/gi, 'paralisar'],
          [/\ba nivel de\b/gi, 'em nível de'],
          [/\bfazem\s+(\d+|dois|três|tres|alguns|muitos)\s+anos\b/gi, 'faz $1 anos'],
          [/\bhaveriam\b/gi, 'haveria'],
          [/\bpara mim fazer\b/gi, 'para eu fazer'],
          [/\bmais por[eé]m\b/gi, 'mas'],
          [/\bnao\b/g, 'não']
        ];

    rules.forEach(([regex, repl]) => {
      const updated = out.replace(regex, repl);
      if (updated !== out) {
        changesCount++;
        out = updated;
      }
    });

    if (/^[a-zà-ÿ]/.test(out)) {
      out = out.charAt(0).toUpperCase() + out.slice(1);
      changesCount++;
    }

    return {
      correctedText: out,
      correctedHtml: `<p>${c.escapeHtml(out)}</p>`,
      changesCount,
      summary: isEn
        ? `${changesCount} formatting & grammar improvement(s) applied locally.`
        : `${changesCount} ajuste(s) ortográfico(s)/pontuação aplicados localmente.`
    };
  }

  function changeTone(text, tone = 'formal', lang = 'pt') {
    const c = core();
    const resolvedLang = c.detectLanguage(text, lang);
    const isEn = resolvedLang === 'en';
    const base = proofread(text, resolvedLang).correctedText;
    let adapted = base;

    if (tone === 'concise') {
      const sents = c.splitSentences(base);
      adapted = sents.slice(0, Math.max(1, Math.ceil(sents.length * 0.65))).join(' ');
    } else if (tone === 'formal' || tone === 'academic') {
      adapted = isEn
        ? `In accordance with formal standards, ${adapted.charAt(0).toLowerCase() + adapted.slice(1)}`
        : `Cumpre observar, sob perspectiva técnica e formal, que ${adapted.charAt(0).toLowerCase() + adapted.slice(1)}`;
    } else if (tone === 'persuasive' || tone === 'commercial') {
      adapted = isEn
        ? `${adapted} This approach delivers measurable ROI, operational agility, and competitive advantage.`
        : `${adapted} Essa iniciativa proporciona ganho real de eficiência, agilidade operacional e retorno estratégico imediato.`;
    }

    return {
      resultText: adapted,
      resultHtml: `<p>${c.escapeHtml(adapted)}</p>`
    };
  }

  function expand(text, lang = 'pt') {
    const c = core();
    const resolvedLang = c.detectLanguage(text, lang);
    const isEn = resolvedLang === 'en';
    const base = String(text || '').trim();
    const expanded = isEn
      ? `${base} Furthermore, this requirement establishes clear accountability between stakeholders, defines measurable execution checkpoints, and strengthens risk governance throughout the lifecycle.`
      : `${base} Adicionalmente, essa diretriz assegura rastreabilidade das responsabilidades entre as partes, viabiliza o acompanhamento por indicadores objetivos e fortalece a segurança jurídica e operacional da execução.`;
    return {
      resultText: expanded,
      resultHtml: `<p>${c.escapeHtml(expanded)}</p>`
    };
  }

  function summarize(text, lang = 'pt') {
    const c = core();
    const resolvedLang = c.detectLanguage(text, lang);
    const isEn = resolvedLang === 'en';
    const pts = c.extractiveSummarize(text, resolvedLang, 4);
    const finalPts = pts.length ? pts : [String(text || '').slice(0, 200)];
    return {
      summaryText: finalPts.map(x => `• ${x}`).join('\n'),
      summaryHtml: `<p><strong>${isEn ? 'Executive Summary:' : 'Resumo em Tópicos:'}</strong></p><ul>${finalPts.map(x => `<li>${c.escapeHtml(x)}</li>`).join('')}</ul>`
    };
  }

  return {
    generateDocument,
    markdownToWordHtml,
    extractParties,
    extractVehicleInfo,
    proofread,
    changeTone,
    expand,
    summarize
  };
});
