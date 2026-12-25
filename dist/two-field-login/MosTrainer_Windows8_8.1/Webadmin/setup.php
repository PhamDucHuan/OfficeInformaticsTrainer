<?php
declare(strict_types=1);
require __DIR__ . '/app/accounts.php';

if (PHP_SAPI !== 'cli') {
    http_response_code(404);
    exit;
}
if ((int)query("SELECT COUNT(*) FROM accounts WHERE role = 'admin'")->fetchColumn() > 0) {
    fwrite(STDERR, "Đã có quản trị viên. Đăng nhập qua Webadmin.\n");
    exit(1);
}
$code = bin2hex(random_bytes(16));
query("INSERT OR REPLACE INTO settings (key, value) VALUES ('setup', ?)", [hash('sha256', $code) . ':' . (time() + 1800)]);
echo "Mã thiết lập dùng một lần (30 phút): " . $code . PHP_EOL;
echo "Mở Webadmin và nhập mã để tạo tài khoản quản trị đầu tiên." . PHP_EOL;
