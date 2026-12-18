<?php
declare(strict_types=1);


require_once '/home/fabiano/private/env_loader.php';
/**
 * WordClone — Configuração Central & Integração Ecossistema 4U
 * Banco de dados SQLite centralizado compartilhado com KeepAi, FreePDF e todo o 4U.IA.BR
 */

// Caminho do Banco SQLite compartilhado do ecossistema 4U
$sharedDb = realpath(__DIR__ . '/../../keepai/database/keepai.db');
if (!$sharedDb || !file_exists($sharedDb)) {
    $sharedDb = __DIR__ . '/../../keepai/database/keepai.db';
}
define('DB_PATH', $sharedDb);

// Google OAuth 2.0 Oficial 4U.IA.BR
define('GOOGLE_CLIENT_ID', '569266864432-pd09jbb5no9ekdhdr018fj643nopp817.apps.googleusercontent.com');

// Administradores e VIPs com créditos infinitos
define('ADMIN_EMAILS', ['fbr4g4@gmail.com', 'fb4g4@gmail.com']);
define('DEFAULT_CREDITS', 10);
define('ADMIN_CREDITS', 999999);

// Chave da OpenAI para o WordCopilot IA
if (!defined('OPENAI_API_KEY')) {
    define('OPENAI_API_KEY', fouru_secret('office_word', 'OPENAI_API_KEY'));
}
define('OPENAI_MODEL', 'gpt-4o-mini');

// ============================================================
//  Mercado Pago (PIX)
// ============================================================
define('MP_PUBLIC_KEY', fouru_secret('office_word', 'MP_PUBLIC_KEY'));
define('MP_ACCESS_TOKEN', fouru_secret('office_word', 'MP_ACCESS_TOKEN'));

// ============================================================
//  PayPal (Live)
// ============================================================
define('PAYPAL_CLIENT_ID', 'BAAsoqPW8MlsLqTNKrQMoPEeqyfKafERMBvspk51nt_y9eSMEKqFSOMNfzgMlg7ru7TOYtvj_FOtx5mFf0');
define('PAYPAL_SECRET', fouru_secret('office_word', 'PAYPAL_SECRET'));
define('PAYPAL_API_BASE', 'https://api-m.paypal.com');
define('PAYPAL_DONATION_URL', 'https://www.paypal.com/ncp/payment/L7YRCS984T33N');

// ============================================================
//  Pacotes de Créditos (BRL & USD)
// ============================================================
define('CREDIT_PACKAGES', [
    ['credits' => 10,  'price_cents' => 490,  'price_formatted' => 'R$ 4,90',  'label' => '10 créditos'],
    ['credits' => 50,  'price_cents' => 1990, 'price_formatted' => 'R$ 19,90', 'label' => '50 créditos'],
    ['credits' => 100, 'price_cents' => 3490, 'price_formatted' => 'R$ 34,90', 'label' => '100 créditos'],
]);

define('CREDIT_PACKAGES_USD', [
    ['credits' => 10,  'price_usd' => '0.99', 'price_formatted' => '$0.99', 'label' => '10 credits'],
    ['credits' => 50,  'price_usd' => '3.99', 'price_formatted' => '$3.99', 'label' => '50 credits'],
    ['credits' => 100, 'price_usd' => '6.99', 'price_formatted' => '$6.99', 'label' => '100 credits'],
]);
