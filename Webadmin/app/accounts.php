<?php
declare(strict_types=1);

const PERMISSIONS = [
    'cntt-basic' => 'CNTT cơ bản',
    'cntt-advanced' => 'CNTT nâng cao',
    'mos-word' => 'MOS Word',
    'mos-excel' => 'MOS Excel',
    'mos-powerpoint' => 'MOS PowerPoint',
];

function db(): PDO
{
    static $db;
    if ($db instanceof PDO) {
        return $db;
    }
    $directory = getenv('MOS_DATA_DIR') ?: dirname(__DIR__) . '/storage';
    if (!is_dir($directory) && !mkdir($directory, 0700, true) && !is_dir($directory)) {
        throw new RuntimeException('Không tạo được thư mục dữ liệu.');
    }
    $db = new PDO('sqlite:' . $directory . '/accounts.sqlite', null, null, [
        PDO::ATTR_ERRMODE => PDO::ERRMODE_EXCEPTION,
        PDO::ATTR_DEFAULT_FETCH_MODE => PDO::FETCH_ASSOC,
    ]);
    $db->exec('PRAGMA foreign_keys = ON; PRAGMA busy_timeout = 4000;');
    $db->exec("CREATE TABLE IF NOT EXISTS accounts (
        id INTEGER PRIMARY KEY AUTOINCREMENT, username TEXT NOT NULL UNIQUE COLLATE NOCASE,
        name TEXT NOT NULL, password_hash TEXT NOT NULL, role TEXT NOT NULL,
        active INTEGER NOT NULL DEFAULT 1, permissions TEXT NOT NULL DEFAULT '[]'
    );
    CREATE TABLE IF NOT EXISTS tokens (
        hash TEXT PRIMARY KEY, account_id INTEGER NOT NULL REFERENCES accounts(id) ON DELETE CASCADE,
        expires INTEGER NOT NULL
    );
    CREATE INDEX IF NOT EXISTS tokens_account ON tokens(account_id);
    CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS attempts (scope TEXT NOT NULL, ip TEXT NOT NULL, time INTEGER NOT NULL);
    CREATE INDEX IF NOT EXISTS attempts_time ON attempts(time);
    CREATE TABLE IF NOT EXISTS exam_scores (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        account_id INTEGER NOT NULL REFERENCES accounts(id) ON DELETE CASCADE,
        attempt_id TEXT NOT NULL, permission TEXT NOT NULL,
        exam_id TEXT NOT NULL, title TEXT NOT NULL, office TEXT NOT NULL,
        training INTEGER NOT NULL, finished INTEGER NOT NULL, received INTEGER NOT NULL,
        duration INTEGER NOT NULL, answers TEXT NOT NULL, correct INTEGER NOT NULL,
        pending INTEGER NOT NULL, score INTEGER NOT NULL, maximum INTEGER NOT NULL,
        verdict TEXT NOT NULL, UNIQUE(account_id, attempt_id)
    );
    CREATE INDEX IF NOT EXISTS scores_time ON exam_scores(finished DESC, id DESC);
    CREATE INDEX IF NOT EXISTS scores_student ON exam_scores(account_id, finished DESC, id DESC);");
    import_first_admin($db, $directory);
    return $db;
}

function import_first_admin(PDO $db, string $directory): void
{
    $file = $directory . '/first-admin.json';
    if (!is_file($file)) {
        return;
    }
    if ($db->query("SELECT 1 FROM accounts WHERE role = 'admin' LIMIT 1")->fetchColumn()) {
        // An already initialized installation must keep its current credentials.
        @unlink($file);
        return;
    }

    $json = @file_get_contents($file, false, null, 0, 4097);
    $seed = is_string($json) && strlen($json) <= 4096 ? json_decode($json, true) : null;
    if (!is_array($seed)) {
        return;
    }
    $username = input($seed, 'username');
    $name = input($seed, 'name');
    $hash = input($seed, 'password_hash');
    if (!preg_match('/\A[a-zA-Z0-9._-]{3,40}\z/', $username) || $name === '' || mb_strlen($name) > 100 ||
            strlen($hash) > 255 || password_get_info($hash)['algoName'] === 'unknown') {
        return;
    }
    if (create_first_admin($db, $username, $name, $hash)) {
        @unlink($file);
    }
}

function create_first_admin(PDO $db, string $username, string $name, string $hash): bool
{
    // The insert preserves a previously initialized admin and any learner using this name.
    $create = $db->prepare("INSERT OR IGNORE INTO accounts (username,name,password_hash,role)
        SELECT ?,?,?,'admin' WHERE NOT EXISTS (SELECT 1 FROM accounts WHERE role = 'admin')");
    $create->execute([$username, $name, $hash]);
    if ($create->rowCount() !== 1) {
        return false;
    }
    $db->exec("DELETE FROM settings WHERE key = 'setup'");
    return true;
}

function query(string $sql, array $args = []): PDOStatement
{
    $statement = db()->prepare($sql);
    $statement->execute($args);
    return $statement;
}

function input(array $data, string $key): string
{
    return is_string($data[$key] ?? null) ? $data[$key] : '';
}

function clean_permissions($items): array
{
    return is_array($items) ? array_values(array_intersect(array_keys(PERMISSIONS), array_filter($items, 'is_string'))) : [];
}

function validate_account(string $username, string $name): void
{
    if (!preg_match('/\A[a-zA-Z0-9._-]{3,40}\z/', $username)) {
        throw new InvalidArgumentException('Tên đăng nhập cần 3–40 ký tự, dùng chữ không dấu, số, dấu chấm, gạch dưới hoặc gạch ngang.');
    }
    if ($name === '' || mb_strlen($name) > 100) {
        throw new InvalidArgumentException('Nhập họ tên từ 1 đến 100 ký tự.');
    }
}

function hash_password(string $password): string
{
    if (mb_strlen($password) < 10 || strlen($password) > 72 || strpos($password, "\0") !== false) {
        throw new InvalidArgumentException('Mật khẩu cần ít nhất 10 ký tự và tối đa 72 byte.');
    }
    return password_hash($password, PASSWORD_DEFAULT);
}

function too_many_attempts(string $scope): bool
{
    $ip = (string)($_SERVER['REMOTE_ADDR'] ?? 'local');
    $now = time();
    query('DELETE FROM attempts WHERE time < ?', [$now - 300]);
    if ((int)query('SELECT COUNT(*) FROM attempts WHERE scope = ? AND ip = ?', [$scope, $ip])->fetchColumn() >= 15) {
        return true;
    }
    query('INSERT INTO attempts (scope, ip, time) VALUES (?, ?, ?)', [$scope, $ip, $now]);
    return false;
}

function authenticate(string $username, string $password, string $role): ?array
{
    $account = query('SELECT * FROM accounts WHERE username = ? AND role = ?', [$username, $role])->fetch();
    // Verify a hash for unknown usernames as well.
    $hash = $account['password_hash'] ?? '$2y$10$62iM5t3DG1DPvE4IMouK8OWfN6HtdKWZ5r.eg1i9n/E0kAmYS2PS2';
    $valid = strlen($password) <= 72 && strpos($password, "\0") === false && password_verify($password, $hash);
    return $valid && $account && (int)$account['active'] === 1 ? $account : null;
}

function clear_attempts(string $scope): void
{
    query('DELETE FROM attempts WHERE scope = ? AND ip = ?', [$scope, (string)($_SERVER['REMOTE_ADDR'] ?? 'local')]);
}

function public_account(array $account): array
{
    $instance = query("SELECT value FROM settings WHERE key = 'instance'")->fetchColumn();
    if (!$instance) {
        query("INSERT OR IGNORE INTO settings (key, value) VALUES ('instance', ?)", [bin2hex(random_bytes(16))]);
        $instance = query("SELECT value FROM settings WHERE key = 'instance'")->fetchColumn();
    }
    return [
        'id' => $instance . '-' . $account['id'],
        'username' => $account['username'],
        'name' => $account['name'],
        'permissions' => clean_permissions(json_decode($account['permissions'], true)),
    ];
}

function secure_transport(): bool
{
    return !empty($_SERVER['HTTPS']) && $_SERVER['HTTPS'] !== 'off';
}

function enforce_transport(): void
{
    if (!secure_transport() && !in_array($_SERVER['REMOTE_ADDR'] ?? '', ['127.0.0.1', '::1'], true)) {
        http_response_code(403);
        exit('Yêu cầu HTTPS khi truy cập từ máy khác.');
    }
}
