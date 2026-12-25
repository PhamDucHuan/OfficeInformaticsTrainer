from pathlib import Path

project = Path('D:/UNITY/APPMOSTrainer')
accounts = project / 'Webadmin/app/accounts.php'
text = accounts.read_text('utf-8-sig')
marker = '    return $db;\n}\n\nfunction query('
assert text.count(marker) == 1
text = text.replace(marker, '''    import_first_admin($db, $directory);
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

    $json = file_get_contents($file, false, null, 0, 4097);
    $seed = is_string($json) && strlen($json) <= 4096 ? json_decode($json, true) : null;
    if (!is_array($seed)) {
        return;
    }
    $username = input($seed, 'username');
    $name = input($seed, 'name');
    $hash = input($seed, 'password_hash');
    if (!preg_match('/\\A[a-zA-Z0-9._-]{3,40}\\z/', $username) || $name === '' || mb_strlen($name) > 100 ||
            strlen($hash) > 255 || password_get_info($hash)['algoName'] === 'unknown') {
        return;
    }
    // Inserting and checking for an existing admin in the same statement also
    // makes concurrent first requests safe. A learner with this name is left alone.
    $create = $db->prepare("INSERT OR IGNORE INTO accounts (username,name,password_hash,role)
        SELECT ?,?,?,'admin' WHERE NOT EXISTS (SELECT 1 FROM accounts WHERE role = 'admin')");
    $create->execute([$username, $name, $hash]);
    if ($create->rowCount() === 1) {
        $db->exec("DELETE FROM settings WHERE key = 'setup'");
        @unlink($file);
    }
}

function query(''')
accounts.write_text(text, 'utf-8')

readme = project / 'Webadmin/README.md'
text = readme.read_text('utf-8-sig')
marker = '## Máy học viên khác'
assert text.count(marker) == 1
text = text.replace(marker, '''## Dùng gói quản trị viên tạo sẵn trên hosting

Giải nén gói cấp riêng vào thư mục `Webadmin` đang chạy. Gói có `app/accounts.php` và `storage/first-admin.json`, với dữ liệu mật khẩu đã băm. Nếu hosting đặt `MOS_DATA_DIR` riêng, đặt `first-admin.json` vào thư mục dữ liệu đó. Giữ nguyên cơ sở dữ liệu `accounts.sqlite`.

Mở `Webadmin/public/` để khởi tạo quản trị viên và đăng nhập bằng thông tin bàn giao riêng. Gói chỉ tạo quản trị viên đầu tiên, giữ nguyên tài khoản hiện có và tự dọn tệp khởi tạo sau khi dùng. Tệp `first-admin.json` phải nằm trong thư mục dữ liệu được bảo vệ.

''' + marker)
readme.write_text(text, 'utf-8')
