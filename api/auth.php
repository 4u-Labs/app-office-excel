<?php
declare(strict_types=1);

require_once __DIR__ . '/database.php';
require_once dirname(__DIR__, 2) . '/api/google_auth_helper.php';

$_fouruOrigin = $_SERVER['HTTP_ORIGIN'] ?? ''; if ($_fouruOrigin !== '' && (in_array($_fouruOrigin, ['https://4u.ia.br','https://www.4u.ia.br'], true) || str_starts_with($_fouruOrigin, 'chrome-extension://') || str_starts_with($_fouruOrigin, 'http://localhost') || str_starts_with($_fouruOrigin, 'http://127.0.0.1'))) { header('Access-Control-Allow-Origin: ' . $_fouruOrigin); header('Vary: Origin'); }
header("Access-Control-Allow-Methods: GET, POST, OPTIONS");
header("Access-Control-Allow-Headers: Content-Type, Authorization");

if ($_SERVER['REQUEST_METHOD'] === 'OPTIONS') {
    http_response_code(200);
    exit;
}

$method = $_SERVER['REQUEST_METHOD'];
$action = $_GET['action'] ?? ($method === 'GET' ? 'sync' : 'google');

if ($method === 'POST') {
    if ($action === 'google') {
        handleGoogleAuth();
    } elseif ($action === 'logout') {
        handleLogout();
    } else {
        jsonError('Ação inválida.', 400);
    }
} elseif ($method === 'GET') {
    handleSync();
} else {
    jsonError('Método não permitido.', 405);
}

function handleGoogleAuth(): never
{
    $body = json_decode(file_get_contents('php://input'), true) ?? [];
    $verified = office_verify_google_identity($body);
    $email = $verified['email'];
    $name = $verified['name'];
    $picture = $verified['picture'];

    $pdo = Database::get();
    $stmt = $pdo->prepare('SELECT * FROM users WHERE email = ?');
    $stmt->execute([$email]);
    $user = $stmt->fetch();

    $token = bin2hex(random_bytes(32));
    $isVip = in_array($email, ADMIN_EMAILS);

    if ($user) {
        $credits = $isVip ? ADMIN_CREDITS : (int)$user['credits'];
        $displayName = $user['display_name'] ?: ($name ?: explode('@', $email)[0]);
        $photoUrl = $picture ?: ($user['photo_url'] ?? '');
        
        $pdo->prepare('UPDATE users SET token = ?, credits = ?, display_name = ?, photo_url = ?, updated_at = datetime("now") WHERE id = ?')
            ->execute([$token, $credits, $displayName, $photoUrl, $user['id']]);
        $id = (int)$user['id'];
    } else {
        $fakeHash = password_hash(bin2hex(random_bytes(16)), PASSWORD_DEFAULT);
        $displayName = $name ?: explode('@', $email)[0];
        $credits = $isVip ? ADMIN_CREDITS : DEFAULT_CREDITS;
        
        $stmt = $pdo->prepare('INSERT INTO users (username, password_hash, email, display_name, photo_url, token, credits) VALUES (?, ?, ?, ?, ?, ?, ?)');
        $stmt->execute([$email, $fakeHash, $email, $displayName, $picture, $token, $credits]);
        $id = (int)$pdo->lastInsertId();
    }

    jsonResponse([
        'success' => true,
        'token'   => $token,
        'user'    => [
            'id'           => $id,
            'email'        => $email,
            'credits'      => $credits,
            'display_name' => $displayName,
            'photo_url'    => $picture ?: ($user['photo_url'] ?? ''),
            'is_vip'       => $isVip
        ]
    ]);
}

function handleSync(): never
{
    $user = verifyAuthToken();
    $email = strtolower($user['email'] ?? '');
    $isVip = in_array($email, ADMIN_EMAILS);

    jsonResponse([
        'success' => true,
        'user'    => [
            'id'           => (int)$user['id'],
            'email'        => $user['email'],
            'credits'      => (int)$user['credits'],
            'display_name' => $user['display_name'] ?? explode('@', $user['email'])[0],
            'photo_url'    => $user['photo_url'] ?? '',
            'is_vip'       => $isVip
        ]
    ]);
}

function handleLogout(): never
{
    $headers = getallheaders();
    $auth    = $headers['Authorization'] ?? $headers['authorization'] ?? $_SERVER['HTTP_AUTHORIZATION'] ?? '';
    $token   = trim(str_replace('Bearer ', '', $auth));

    if (!empty($token)) {
        try {
            $pdo = Database::get();
            $pdo->prepare('UPDATE users SET token = NULL WHERE token = ?')->execute([$token]);
        } catch (Throwable $e) {}
    }

    jsonResponse(['success' => true, 'message' => 'Desconectado com sucesso.']);
}
