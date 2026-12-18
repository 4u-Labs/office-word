<?php
/**
 * WordClone - Backend de Inteligência Artificial (OpenAI gpt-4o-mini)
 * 1. Prompt-to-Document: Geração completa de minutas, contratos, relatórios e ofícios
 * 2. Assistente Editorial & Corretor Contextual:
 *    - Correção ortográfica e concordância gramatical em Português
 *    - Mudar Tom do Texto (Formal, Acadêmico/ABNT, Comercial, Conciso, Persuasivo)
 *    - Expandir Parágrafo
 *    - Resumir em Tópicos Executivos
 */

header('Content-Type: application/json; charset=utf-8');
$_fouruOrigin = $_SERVER['HTTP_ORIGIN'] ?? ''; if ($_fouruOrigin !== '' && (in_array($_fouruOrigin, ['https://4u.ia.br','https://www.4u.ia.br'], true) || str_starts_with($_fouruOrigin, 'chrome-extension://') || str_starts_with($_fouruOrigin, 'http://localhost') || str_starts_with($_fouruOrigin, 'http://127.0.0.1'))) { header('Access-Control-Allow-Origin: ' . $_fouruOrigin); header('Vary: Origin'); }
header('Access-Control-Allow-Methods: POST, OPTIONS');
header('Access-Control-Allow-Headers: Content-Type, Authorization');

require_once __DIR__ . '/../../api/groq_helper.php';

if ($_SERVER['REQUEST_METHOD'] === 'OPTIONS') {
    http_response_code(200);
    exit;
}

if ($_SERVER['REQUEST_METHOD'] !== 'POST') {
    http_response_code(405);
    echo json_encode(['error' => 'Método não permitido. Utilize POST.']);
    exit;
}

office_groq_rate_limit(30);

$rawInput = file_get_contents('php://input');
$data = json_decode($rawInput, true);

if (!$data || !isset($data['action'])) {
    http_response_code(400);
    echo json_encode(['error' => 'Requisição inválida. Parâmetro "action" obrigatório.']);
    exit;
}

$apiKey = get_word_api_key();
if (empty($apiKey)) {
    http_response_code(422);
    echo json_encode(['error' => 'Chave da API Groq não configurada no servidor.', 'code' => 'upstream_ai_unavailable', 'fallbackSuggested' => true]);
    exit;
}

$action = $data['action'];

try {
    switch ($action) {
        case 'generate_document':
            handleGenerateDocument($data, $apiKey);
            break;

        case 'proofread':
            handleProofread($data, $apiKey);
            break;

        case 'change_tone':
            handleChangeTone($data, $apiKey);
            break;

        case 'expand':
            handleExpand($data, $apiKey);
            break;

        case 'summarize':
            handleSummarize($data, $apiKey);
            break;

        default:
            http_response_code(400);
            echo json_encode(['error' => 'Ação desconhecida: ' . htmlspecialchars($action)]);
            break;
    }
} catch (Throwable $e) {
    http_response_code(422);
    echo json_encode([
        'error' => $e->getMessage(),
        'code' => 'upstream_ai_unavailable',
        'fallbackSuggested' => true
    ]);
}

/**
 * Carrega a chave da Groq Cloud (office_groq.env)
 */
function get_word_api_key() {
    return office_get_groq_key();
}

/**
 * Chamada cURL genérica para a API Groq Cloud
 */
function callOpenAi($apiKey, $systemPrompt, $userPrompt, $jsonMode = true, $temperature = 0.3) {
    return office_groq_chat(
        [
            ['role' => 'system', 'content' => $systemPrompt],
            ['role' => 'user', 'content' => $userPrompt]
        ],
        (bool) $jsonMode,
        (float) $temperature,
        3500
    );
}

/**
 * Detecta se o idioma solicitado é inglês ou se o prompt/texto está em inglês
 */
function resolveWordLanguage(string $text, string $requestedLang): string
{
    $req = strtolower(trim($requestedLang));
    if ($req === 'en') return 'en';
    if ($req === 'pt') return 'pt';
    
    // Pedido explícito na mensagem do usuário
    if (preg_match('/(em ingl[eê]s|in english|vers[aã]o em ingl[eê]s|english version|translate to english|draft in english)/ui', $text)) {
        return 'en';
    }
    if (preg_match('/(em portugu[eê]s|in portuguese|vers[aã]o em portugu[eê]s)/ui', $text)) {
        return 'pt';
    }

    // Auto-detecção por padrões comuns em inglês
    if (preg_match('/\b(agreement|contract|nda|service agreement|proposal|memorandum|minutes|draft|write a|create a|terms|policy|statement of work|sow)\b/i', $text)) {
        if (!preg_match('/\b(para|com|gerar|contrato de|minuta|ofício|relatório|procuração|ata de)\b/i', $text)) {
            return 'en';
        }
    }
    return 'pt';
}

/**
 * 1. PROMPT-TO-DOCUMENT
 * Transforma prompt livre em minuta completa com títulos, cláusulas e assinaturas
 */
function handleGenerateDocument($data, $apiKey) {
    $prompt = trim($data['prompt'] ?? '');
    if (empty($prompt)) {
        throw new Exception('Por favor, informe a descrição do documento a ser gerado.');
    }

    $docType = trim($data['docType'] ?? 'geral');
    $tone = trim($data['tone'] ?? 'formal');
    $lang = resolveWordLanguage($prompt, trim($data['lang'] ?? ''));

    if ($lang === 'en') {
        $systemPrompt = "You are a Senior Legal and Corporate Counsel.
Your mission is to generate a comprehensive, highly professional, detailed, and legally sound document in clean HTML for the WordClone editor.

Strict HTML Formatting Rules:
1. Use <h1> with style \"color: #185abd; text-align: center; margin-bottom: 24px; font-weight: 800;\" for the main document title.
2. Use <h2> with style \"color: #0f172a; margin-top: 24px; margin-bottom: 8px; font-weight: 700;\" for sections and articles (e.g., SECTION 1 - PURPOSE & SCOPE OF SERVICES).
3. Use <p> with style \"text-align: justify; line-height: 1.6; margin-bottom: 12px; text-indent: 2.5em;\" for formal body paragraphs.
4. If there are lists or covenants, use <ol> or <ul> with clean <li> elements.
5. If numbers, milestones or pricing tables are involved, use <table> with style \"width: 100%; border-collapse: collapse; margin: 16px 0; border: 1px solid #cbd5e1;\".
6. At the conclusion, include date, place, and formal signature blocks (with signature lines, names, titles, and witness sections).
7. Write exclusively in impeccable professional English.

You MUST respond EXCLUSIVELY in JSON format:
{
  \"title\": \"Short Document Title for file name\",
  \"html\": \"<h1 ...>...</h1>...\"
}";
        $userPrompt = "Generate the complete document based on this request:\n\"{$prompt}\"\nDocument Type: {$docType}\nTone: {$tone}";
    } else {
        $systemPrompt = "Você é um Redator Jurídico e Corporativo Sênior de alto nível.
Sua missão é gerar um documento oficial completo, detalhado, formal e impecavelmente diagramado em HTML limpo para o editor WordClone.

Regras Estritas de Formatação HTML:
1. Use <h1> com estilo \"color: #185abd; text-align: center; margin-bottom: 24px; font-weight: 800;\" para o título principal do documento.
2. Use <h2> com estilo \"color: #0f172a; margin-top: 24px; margin-bottom: 8px; font-weight: 700;\" para cláusulas ou seções principais (ex: CLÁUSULA PRIMEIRA - DO OBJETO).
3. Use <p> com estilo \"text-align: justify; line-height: 1.6; margin-bottom: 12px; text-indent: 2.5em;\" para parágrafos formais.
4. Se houver listas ou obrigações, use <ol> ou <ul> com <li> bem estruturados.
5. Se envolver valores, cronogramas ou dados tabulares, use <table> com estilo \"width: 100%; border-collapse: collapse; margin: 16px 0; border: 1px solid #cbd5e1;\".
6. Ao final, inclua sempre local, data e o bloco de assinaturas (com linha de assinatura, nome das partes e testemunhas).
7. Escreva em Português do Brasil com correção exemplar e vocabulário técnico impecável.

Você DEVE responder EXCLUSIVAMENTE em formato JSON com esta estrutura:
{
  \"title\": \"Nome curto do documento para o título do arquivo\",
  \"html\": \"<h1 ...>...</h1>...\"
}";
        $userPrompt = "Gere o documento completo com base nesta solicitação:\n\"{$prompt}\"\nTipo de documento: {$docType}\nTom: {$tone}";
    }

    $raw = callOpenAi($apiKey, $systemPrompt, $userPrompt, true, 0.4);
    $res = json_decode($raw, true);

    if (!$res || !isset($res['html'])) {
        throw new Exception($lang === 'en' ? 'Failed to process generated document format.' : 'Falha ao processar o formato do documento gerado.');
    }

    echo json_encode([
        'success' => true,
        'title' => $res['title'] ?? ($lang === 'en' ? 'AI Generated Document' : 'Documento Gerado por IA'),
        'html' => $res['html']
    ]);
}

/**
 * 2. CORRETOR ORTOGRÁFICO E GRAMATICAL
 */
function handleProofread($data, $apiKey) {
    $text = trim($data['text'] ?? '');
    if (empty($text)) {
        throw new Exception('Nenhum texto informado para revisão.');
    }
    $lang = resolveWordLanguage($text, trim($data['lang'] ?? ''));

    if ($lang === 'en') {
        $systemPrompt = "You are a Senior Copyeditor and English Linguist.
Your mission is to rigorously proofread and polish the provided text:
- Grammar and subject-verb agreement
- Syntax, punctuation, and flow
- Spelling and professional vocabulary
- Proper capitalization and clarity

Respond EXCLUSIVELY in JSON:
{
  \"correctedText\": \"Fully corrected text\",
  \"correctedHtml\": \"<p style='text-align: justify; line-height: 1.6;'>HTML formatted text with corrections</p>\",
  \"changesCount\": 3,
  \"summary\": \"Brief 1-line summary of grammatical improvements made.\"
}";
        $userPrompt = "Proofread and polish the following text:\n\"\"\"{$text}\"\"\"";
    } else {
        $systemPrompt = "Você é um Revisor Linguístico e Filólogo especialista em Língua Portuguesa (Norma Culta e Novo Acordo Ortográfico).
Sua missão é revisar o texto recebido, corrigindo com rigor e precisão:
- Concordância verbal e nominal
- Regência verbal e nominal
- Uso de crase e acentuação gráfica
- Pontuação e fluidez sintática
- Ortografia e grafia de termos técnicos

Você DEVE responder EXCLUSIVAMENTE em JSON:
{
  \"correctedText\": \"Texto completamente corrigido\",
  \"correctedHtml\": \"<p style='text-align: justify; line-height: 1.6;'>Texto formatado em HTML com as correções aplicadas</p>\",
  \"changesCount\": 3,
  \"summary\": \"Breve resumo em 1 linha das melhorias e correções gramaticais feitas.\"
}";
        $userPrompt = "Revise e corrija o seguinte texto:\n\"\"\"{$text}\"\"\"";
    }

    $raw = callOpenAi($apiKey, $systemPrompt, $userPrompt, true, 0.1);
    $res = json_decode($raw, true);

    if (!$res || !isset($res['correctedText'])) {
        throw new Exception($lang === 'en' ? 'Failed to get AI proofread response.' : 'Falha ao obter correção da IA.');
    }

    echo json_encode(array_merge(['success' => true], $res));
}

/**
 * 3. MUDAR TOM DO TEXTO
 */
function handleChangeTone($data, $apiKey) {
    $text = trim($data['text'] ?? '');
    $tone = trim($data['tone'] ?? 'formal');
    $lang = resolveWordLanguage($text, trim($data['lang'] ?? ''));

    if (empty($text)) {
        throw new Exception($lang === 'en' ? 'No text provided.' : 'Nenhum texto informado.');
    }

    if ($lang === 'en') {
        $toneDescriptions = [
            'formal' => 'Formal, institutional, dignified and polished',
            'academic' => 'Academic, rigorous, scholarly, citations-ready, objective and well-founded',
            'commercial' => 'Commercial and executive, direct, business-oriented, focused on results and propositions',
            'concise' => 'Ultra concise, straight to the point, eliminating verbosity and fluff',
            'persuasive' => 'Persuasive and compelling, ideal for pitches, sales and high-impact messaging'
        ];
        $desc = $toneDescriptions[$tone] ?? $toneDescriptions['formal'];
        $systemPrompt = "You are an Editorial Copywriter specialized in style and tone adaptation.
Rewrite the text rigorously adapting it to the tone: {$desc}.
Preserve core meaning and factual integrity while elevating syntax, vocabulary and rhythm.
Respond EXCLUSIVELY in JSON:
{
  \"tone\": \"{$tone}\",
  \"resultText\": \"Rewritten text in new tone\",
  \"resultHtml\": \"<p style='text-align: justify; line-height: 1.6;'>HTML formatted text</p>\"
}";
        $userPrompt = "Original text to transform:\n\"\"\"{$text}\"\"\"";
    } else {
        $toneDescriptions = [
            'formal' => 'Formal, institucional, solene e polido',
            'academic' => 'Acadêmico rigoroso, estilo normas ABNT, linguagem culta, impessoal e fundamentada',
            'commercial' => 'Comercial e executivo, direto, focado em negócios, resultados e propostas',
            'concise' => 'Ultra conciso, objetivo, eliminando qualquer prolixidade ou redundância',
            'persuasive' => 'Persuasivo e cativante, ideal para vendas, apresentações e convencimento'
        ];
        $desc = $toneDescriptions[$tone] ?? $toneDescriptions['formal'];
        $systemPrompt = "Você é um Redator Editorial especialista em adaptação de estilo e tom textual.
Reescreva o texto recebido adaptando-o rigorosamente para o tom: {$desc}.
Mantenha intacto o significado central e as informações factuais, mas transforme o vocabulário, estrutura sintática e ritmo das frases.

Responda EXCLUSIVAMENTE em JSON:
{
  \"tone\": \"{$tone}\",
  \"resultText\": \"Texto reescrito no novo tom\",
  \"resultHtml\": \"<p style='text-align: justify; line-height: 1.6;'>Texto em HTML</p>\"
}";
        $userPrompt = "Texto original a ser transformado:\n\"\"\"{$text}\"\"\"";
    }

    $raw = callOpenAi($apiKey, $systemPrompt, $userPrompt, true, 0.3);
    $res = json_decode($raw, true);

    if (!$res || !isset($res['resultText'])) {
        throw new Exception($lang === 'en' ? 'Failed to adapt text tone.' : 'Falha ao transformar tom do texto.');
    }

    echo json_encode(array_merge(['success' => true], $res));
}

/**
 * 4. EXPANDIR PARÁGRAFO
 */
function handleExpand($data, $apiKey) {
    $text = trim($data['text'] ?? '');
    if (empty($text)) {
        throw new Exception('Nenhum texto informado para expandir.');
    }
    $lang = resolveWordLanguage($text, trim($data['lang'] ?? ''));

    if ($lang === 'en') {
        $systemPrompt = "You are a Technical Writer and Content Consultant.
Your mission is to EXPAND the provided text with depth, practical justifications, and strong logical flow without unnecessary filler.
Respond EXCLUSIVELY in JSON:
{
  \"resultText\": \"Expanded text with rich depth\",
  \"resultHtml\": \"<p style='text-align: justify; line-height: 1.6;'>Expanded HTML</p>\"
}";
        $userPrompt = "Expand with high quality the following paragraph:\n\"\"\"{$text}\"\"\"";
    } else {
        $systemPrompt = "Você é um Redator Técnico e Consultor de Conteúdo.
Sua missão é EXPANDIR o parágrafo ou texto fornecido, enriquecendo-o com:
- Maior profundidade conceitual e contextualização
- Detalhamento de causas, consequências ou justificativas práticas
- Conexões lógicas fluidas e argumentos complementares sólidos
- Mantendo o estilo profissional do autor original sem divagações vazias

Responda EXCLUSIVAMENTE em JSON:
{
  \"resultText\": \"Texto expandido com rica profundidade\",
  \"resultHtml\": \"<p style='text-align: justify; line-height: 1.6;'>Texto expandido em HTML</p>\"
}";
        $userPrompt = "Expanda com qualidade o seguinte parágrafo:\n\"\"\"{$text}\"\"\"";
    }

    $raw = callOpenAi($apiKey, $systemPrompt, $userPrompt, true, 0.4);
    $res = json_decode($raw, true);

    if (!$res || !isset($res['resultText'])) {
        throw new Exception($lang === 'en' ? 'Failed to expand text.' : 'Falha ao expandir o texto.');
    }

    echo json_encode(array_merge(['success' => true], $res));
}

/**
 * 5. RESUMIR EM TÓPICOS EXECUTIVOS
 */
function handleSummarize($data, $apiKey) {
    $text = trim($data['text'] ?? '');
    if (empty($text)) {
        throw new Exception('Nenhum texto informado para resumir.');
    }
    $lang = resolveWordLanguage($text, trim($data['lang'] ?? ''));

    if ($lang === 'en') {
        $systemPrompt = "You are an Executive Business Analyst.
Your mission is to synthesize the provided text into a structured EXECUTIVE SUMMARY in clean bullet points:
- Core Objective
- Key Decisions, Milestones & Obligations
- Metrics, Figures and Actionable Next Steps

Respond EXCLUSIVELY in JSON:
{
  \"summaryText\": \"Summary in bullet points\",
  \"summaryHtml\": \"<ul style='margin: 12px 0 12px 20px; line-height: 1.6;'><li style='margin-bottom: 6px;'><strong>Key Point:</strong> Description...</li></ul>\"
}";
        $userPrompt = "Synthesize into executive bullet points the following text:\n\"\"\"{$text}\"\"\"";
    } else {
        $systemPrompt = "Você é um Analista Executivo e Estrategista de Negócios.
Sua missão é transformar o texto recebido em um RESUMO EXECUTIVO estruturado em tópicos (bullet points) claros e objetivos.
Destaque:
- O objetivo central
- Principais decisões, prazos e obrigações
- Métricas, números e conclusões práticas

Responda EXCLUSIVAMENTE em JSON:
{
  \"summaryText\": \"Texto em tópicos\",
  \"summaryHtml\": \"<ul style='margin: 12px 0 12px 20px; line-height: 1.6;'><li style='margin-bottom: 6px;'><strong>Ponto-chave:</strong> Descrição direta...</li></ul>\"
}";
        $userPrompt = "Sintetize em tópicos executivos o seguinte texto:\n\"\"\"{$text}\"\"\"";
    }

    $raw = callOpenAi($apiKey, $systemPrompt, $userPrompt, true, 0.2);
    $res = json_decode($raw, true);

    if (!$res || !isset($res['summaryHtml'])) {
        throw new Exception($lang === 'en' ? 'Failed to generate executive summary.' : 'Falha ao gerar resumo executivo.');
    }

    echo json_encode(array_merge(['success' => true], $res));
}
