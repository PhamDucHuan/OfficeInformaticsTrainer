<?php
declare(strict_types=1);
require dirname(__DIR__) . '/app/accounts.php';

header('Content-Type: application/json; charset=UTF-8');
header('Cache-Control: no-store');
enforce_transport();

function reply(int $status, array $result): void
{
    http_response_code($status);
    echo json_encode($result, JSON_UNESCAPED_UNICODE | JSON_THROW_ON_ERROR);
    exit;
}

try {
    if ($_SERVER['REQUEST_METHOD'] !== 'POST') {
        header('Allow: POST');
        reply(405, ['error' => 'Chỉ hỗ trợ POST.']);
    }
    $raw = file_get_contents('php://input', false, null, 0, 8193);
    $data = json_decode($raw === false ? '' : $raw, true);
    if ($raw === false || strlen($raw) > 8192 || !is_array($data)) {
        reply(400, ['error' => 'Yêu cầu không hợp lệ.']);
    }
    $action = input($data, 'action');
    if ($action === 'login') {
        if (too_many_attempts('desktop')) {
            reply(429, ['error' => 'Thử đăng nhập quá nhiều lần. Vui lòng thử lại sau 5 phút.']);
        }
        $account = authenticate(trim(input($data, 'username')), input($data, 'password'), 'student');
        if ($account === null) {
            reply(401, ['error' => 'Tên đăng nhập hoặc mật khẩu sai, hoặc tài khoản đã bị khóa.']);
        }
        clear_attempts('desktop');
        $token = bin2hex(random_bytes(32));
        query('DELETE FROM tokens WHERE expires <= ?', [time()]);
        query('INSERT INTO tokens (hash, account_id, expires) VALUES (?, ?, ?)', [hash('sha256', $token), $account['id'], time() + 43200]);
        reply(200, ['token' => $token, 'account' => public_account($account)]);
    }
    if (!in_array($action, ['authorize', 'logout', 'profile', 'submit_score'], true)) {
        reply(400, ['error' => 'Thao tác không hợp lệ.']);
    }
    $header = $_SERVER['HTTP_AUTHORIZATION'] ?? '';
    if (!preg_match('/\ABearer ([a-f0-9]{64})\z/i', $header, $match)) {
        reply(401, ['error' => 'Vui lòng đăng nhập lại.']);
    }
    $hash = hash('sha256', $match[1]);
    if ($action === 'logout') {
        query('DELETE FROM tokens WHERE hash = ?', [$hash]);
        reply(200, ['ok' => true]);
    }
    $account = query('SELECT accounts.* FROM tokens JOIN accounts ON accounts.id = tokens.account_id
        WHERE tokens.hash = ? AND tokens.expires > ? AND accounts.active = 1 AND accounts.role = ?', [$hash, time(), 'student'])->fetch();
    if (!$account) {
        reply(401, ['error' => 'Phiên đăng nhập đã hết hạn hoặc tài khoản đã bị khóa.']);
    }
    $profile = public_account($account);
    if (in_array($action, ['authorize', 'submit_score'], true) && !in_array(input($data, 'permission'), $profile['permissions'], true)) {
        reply(403, ['error' => 'Tài khoản chưa được cấp quyền cho phần thi này.', 'account' => $profile]);
    }
    if ($action === 'submit_score') {
        require dirname(__DIR__) . '/app/scores.php';
        try {
            $attemptId = store_score((int)$account['id'], $data);
            reply(200, ['attemptId' => $attemptId]);
        } catch (InvalidArgumentException $e) {
            reply(422, ['error' => $e->getMessage()]);
        }
    }
    reply(200, ['account' => $profile]);
} catch (Throwable $error) {
    error_log($error->getMessage());
    reply(500, ['error' => 'Máy chủ tài khoản chưa sẵn sàng.']);
}
