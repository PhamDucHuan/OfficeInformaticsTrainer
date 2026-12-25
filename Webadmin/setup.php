<?php
declare(strict_types=1);

if (PHP_SAPI !== 'cli') {
    http_response_code(404);
    exit;
}
require __DIR__ . '/app/accounts.php';

$database = db();
if ($database->query("SELECT 1 FROM accounts WHERE role = 'admin' LIMIT 1")->fetchColumn()) {
    echo "Đã có quản trị viên. Đăng nhập qua Webadmin." . PHP_EOL;
    exit;
}

$username = trim($argv[1] ?? 'admin');
$name = 'Quản trị viên';
try {
    validate_account($username, $name);
    $password = bin2hex(random_bytes(16));
    if (!create_first_admin($database, $username, $name, hash_password($password))) {
        fwrite(STDERR, "Tên đăng nhập đang được sử dụng hoặc đã có quản trị viên.\n");
        exit(1);
    }
    echo "Tên đăng nhập: " . $username . PHP_EOL;
    echo "Mật khẩu: " . $password . PHP_EOL;
    echo "Dùng thông tin này để đăng nhập Webadmin." . PHP_EOL;
} catch (InvalidArgumentException $error) {
    fwrite(STDERR, $error->getMessage() . PHP_EOL);
    exit(1);
}
