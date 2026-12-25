<?php
declare(strict_types=1);
require dirname(__DIR__) . '/app/accounts.php';
enforce_transport();

header('Cache-Control: no-store');
header('X-Content-Type-Options: nosniff');
header('Content-Security-Policy: default-src \'none\'; style-src \'self\'; img-src \'self\'; form-action \'self\'; base-uri \'none\'; frame-ancestors \'none\'');
ini_set('session.use_strict_mode', '1');
session_name('MOSTRAINERADMIN');
session_set_cookie_params(['httponly' => true, 'secure' => secure_transport(), 'samesite' => 'Strict']);
session_start();
$_SESSION['csrf'] ??= bin2hex(random_bytes(32));

function h($text): string { return htmlspecialchars((string)$text, ENT_QUOTES | ENT_SUBSTITUTE, 'UTF-8'); }
function redirect_to(string $query = ''): void { header('Location: ./'.$query, true, 303); exit; }
function hidden(string $action): void
{
    echo '<input type="hidden" name="csrf" value="' . h($_SESSION['csrf']) . '">';
    echo '<input type="hidden" name="action" value="' . h($action) . '">';
}
function sign_in(array $admin): void
{
    session_regenerate_id(true);
    $_SESSION = ['admin' => $admin['id'], 'stamp' => hash('sha256', $admin['password_hash']),
        'until' => time() + 7200, 'csrf' => bin2hex(random_bytes(32))];
}

$needsSetup = !(int)query("SELECT COUNT(*) FROM accounts WHERE role = 'admin'")->fetchColumn();
$admin = null;
if (!empty($_SESSION['admin']) && ($_SESSION['until'] ?? 0) > time()) {
    $candidate = query("SELECT * FROM accounts WHERE id = ? AND role = 'admin' AND active = 1", [$_SESSION['admin']])->fetch();
    if ($candidate && hash_equals($_SESSION['stamp'] ?? '', hash('sha256', $candidate['password_hash']))) {
        $admin = $candidate;
    }
}
$error = '';
$notice = $_SESSION['notice'] ?? '';
unset($_SESSION['notice']);

if ($_SERVER['REQUEST_METHOD'] === 'POST') {
    try {
        if (!hash_equals($_SESSION['csrf'], input($_POST, 'csrf'))) {
            throw new InvalidArgumentException('Phiên biểu mẫu đã hết hạn. Tải lại trang và thử lại.');
        }
        $action = input($_POST, 'action');
        $username = trim(input($_POST, 'username'));
        $name = trim(input($_POST, 'name'));
        $password = input($_POST, 'password');
        if ($needsSetup && $action === 'setup') {
            if (too_many_attempts('setup')) throw new InvalidArgumentException('Vui lòng thử lại sau 5 phút.');
            $setting = (string)query("SELECT value FROM settings WHERE key = 'setup'")->fetchColumn();
            [$codeHash, $expires] = array_pad(explode(':', $setting, 2), 2, '0');
            if ((int)$expires <= time() || !hash_equals($codeHash, hash('sha256', trim(input($_POST, 'code'))))) {
                throw new InvalidArgumentException('Mã thiết lập không đúng hoặc đã hết hạn. Chạy lại setup.php để lấy mã mới.');
            }
            validate_account($username, $name);
            $hash = hash_password($password);
            db()->beginTransaction();
            try {
                if (query("DELETE FROM settings WHERE key = 'setup' AND value = ?", [$setting])->rowCount() !== 1) {
                    throw new InvalidArgumentException('Mã thiết lập đã được sử dụng.');
                }
                query("INSERT INTO accounts (username,name,password_hash,role) VALUES (?,?,?,'admin')", [$username, $name, $hash]);
                $created = ['id' => db()->lastInsertId(), 'password_hash' => $hash];
                db()->commit();
            } catch (Throwable $failure) {
                db()->rollBack();
                throw $failure;
            }
            sign_in($created);
            redirect_to();
        }
        if ($admin === null && $action === 'login') {
            if (too_many_attempts('admin')) throw new InvalidArgumentException('Vui lòng thử lại sau 5 phút.');
            $authenticated = authenticate($username, $password, 'admin');
            if (!$authenticated) throw new InvalidArgumentException('Tên đăng nhập hoặc mật khẩu quản trị không đúng.');
            clear_attempts('admin');
            sign_in($authenticated);
            redirect_to();
        }
        if ($admin === null) throw new InvalidArgumentException('Vui lòng đăng nhập quản trị.');
        if ($action === 'logout') {
            $_SESSION = [];
            session_destroy();
            redirect_to();
        }
        if ($action === 'admin-password') {
            if (!password_verify(input($_POST, 'current_password'), $admin['password_hash'])) {
                throw new InvalidArgumentException('Mật khẩu hiện tại không đúng.');
            }
            $hash = hash_password($password);
            query('UPDATE accounts SET password_hash = ? WHERE id = ?', [$hash, $admin['id']]);
            $admin['password_hash'] = $hash;
            sign_in($admin);
            $_SESSION['notice'] = 'Đã đổi mật khẩu quản trị.';
            redirect_to();
        }
        if (!in_array($action, ['create', 'update'], true)) throw new InvalidArgumentException('Thao tác không hợp lệ.');
        $permissions = json_encode(clean_permissions($_POST['permissions'] ?? []), JSON_THROW_ON_ERROR);
        $active = isset($_POST['active']) ? 1 : 0;
        if ($action === 'create') {
            validate_account($username, $name);
            query("INSERT INTO accounts (username,name,password_hash,role,active,permissions) VALUES (?,?,?,'student',?,?)",
                [$username, $name, hash_password($password), $active, $permissions]);
            $_SESSION['notice'] = 'Đã tạo tài khoản ' . $username . '.';
            redirect_to();
        }
        $id = (int)input($_POST, 'id');
        $student = query("SELECT * FROM accounts WHERE id = ? AND role = 'student'", [$id])->fetch();
        if (!$student) throw new InvalidArgumentException('Tài khoản không tồn tại.');
        validate_account($student['username'], $name);
        $hash = $password === '' ? $student['password_hash'] : hash_password($password);
        db()->beginTransaction();
        try {
            query("UPDATE accounts SET name = ?, password_hash = ?, active = ?, permissions = ? WHERE id = ? AND role = 'student'", [$name, $hash, $active, $permissions, $id]);
            if (!$active || $password !== '') query('DELETE FROM tokens WHERE account_id = ?', [$id]);
            db()->commit();
        } catch (Throwable $failure) {
            db()->rollBack();
            throw $failure;
        }
        $_SESSION['notice'] = 'Đã lưu thông tin và quyền cho ' . $student['username'] . '.';
        redirect_to('?edit=' . $id);
    } catch (InvalidArgumentException $failure) {
        $error = $failure->getMessage();
    } catch (PDOException $failure) {
        if (str_contains($failure->getMessage(), 'UNIQUE constraint failed: accounts.username')) {
            $error = 'Tên đăng nhập này đã được sử dụng.';
        } else {
            error_log($failure->getMessage());
            $error = 'Không lưu được dữ liệu. Vui lòng thử lại.';
        }
    }
}

$editing = $admin && isset($_GET['edit']) ? query("SELECT * FROM accounts WHERE id = ? AND role = 'student'", [(int)input($_GET, 'edit')])->fetch() : null;
$adding = $admin && isset($_GET['new']);
$isPassword = $admin && isset($_GET['password']);
$search = trim(input($_GET, 'q'));
$students = $admin && !$editing && !$adding && !$isPassword ? query("SELECT * FROM accounts WHERE role = 'student' AND (instr(lower(username), lower(?)) > 0 OR instr(name, ?) > 0) ORDER BY id DESC", [$search, $search])->fetchAll() : [];
?>
<!doctype html>
<html lang="vi">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Quản trị tài khoản · Tin Học Cần Thơ</title>
  <link rel="stylesheet" href="admin.css">
</head>
<body>
<header class="masthead"><a href="./" class="brand"><img src="logo.png" alt="Tin Học Cần Thơ"><span>Quản trị tài khoản</span></a>
<?php if ($admin): ?>
  <div class="session"><span><?= h($admin['name']) ?></span><a href="?password">Đổi mật khẩu</a><form method="post"><?php hidden('logout'); ?><button class="ghost">Đăng xuất</button></form></div>
<?php endif; ?>
</header>
<main>
<?php if ($error): ?><p role="alert" class="message error"><?= h($error) ?></p><?php endif; ?>
<?php if ($notice): ?><p role="status" class="message success"><?= h($notice) ?></p><?php endif; ?>
<?php if (!$admin): ?>
  <section class="panel login">
    <h1><?= $needsSetup ? 'Tạo quản trị viên' : 'Đăng nhập quản trị' ?></h1>
    <?php if ($needsSetup): ?><p class="muted">Chạy <code>php setup.php</code> từ thư mục Webadmin để lấy mã thiết lập.</p><?php endif; ?>
    <form method="post" class="fields">
      <?php hidden($needsSetup ? 'setup' : 'login'); ?>
      <?php if ($needsSetup): ?><label>Mã thiết lập<input name="code" required autocomplete="off"></label><label>Họ tên<input name="name" required maxlength="100" autocomplete="name" value="<?= h(input($_POST, 'name')) ?>"></label><?php endif; ?>
      <label>Tên đăng nhập<input name="username" required maxlength="40" autocomplete="username" value="<?= h(input($_POST, 'username')) ?>"></label>
      <label>Mật khẩu<input type="password" name="password" required autocomplete="<?= $needsSetup ? 'new-password' : 'current-password' ?>"></label>
      <button class="primary"><?= $needsSetup ? 'Tạo quản trị viên' : 'Đăng nhập' ?></button>
    </form>
  </section>
<?php elseif ($isPassword): ?>
  <section class="panel login"><h1>Đổi mật khẩu quản trị</h1><form method="post" class="fields">
    <?php hidden('admin-password'); ?><label>Mật khẩu hiện tại<input type="password" name="current_password" required autocomplete="current-password"></label>
    <label>Mật khẩu mới<input type="password" name="password" required minlength="10" autocomplete="new-password"></label>
    <div class="actions"><button class="primary">Lưu mật khẩu</button><a href="./">Quay lại</a></div>
  </form></section>
<?php elseif ($adding || $editing):
    $posted = $_SERVER['REQUEST_METHOD'] === 'POST';
    $selected = $posted ? clean_permissions($_POST['permissions'] ?? []) : clean_permissions(json_decode($editing['permissions'] ?? '[]', true));
    $checked = $posted ? isset($_POST['active']) : (int)($editing['active'] ?? 1) === 1;
?>
  <section class="panel editor"><a href="./">← Danh sách tài khoản</a><h1><?= $editing ? 'Sửa tài khoản' : 'Tạo tài khoản' ?></h1>
  <form method="post" class="fields">
    <?php hidden($editing ? 'update' : 'create'); ?>
    <?php if ($editing): ?><input type="hidden" name="id" value="<?= h($editing['id']) ?>"><?php endif; ?>
    <div class="columns">
      <label>Tên đăng nhập<input name="username" maxlength="40" autocomplete="off" required <?= $editing ? 'readonly' : '' ?> value="<?= h($editing['username'] ?? input($_POST, 'username')) ?>"></label>
      <label>Họ tên học viên<input name="name" maxlength="100" required value="<?= h($posted ? input($_POST, 'name') : ($editing['name'] ?? '')) ?>"></label>
    </div>
    <label><?= $editing ? 'Mật khẩu mới (để trống nếu giữ nguyên)' : 'Mật khẩu' ?><input type="password" name="password" minlength="10" autocomplete="new-password" <?= $editing ? '' : 'required' ?>></label>
    <fieldset><legend>Quyền làm bài</legend><div class="permissions">
      <?php foreach (PERMISSIONS as $key => $label): ?><label><input type="checkbox" name="permissions[]" value="<?= h($key) ?>" <?= in_array($key, $selected, true) ? 'checked' : '' ?>><?= h($label) ?></label><?php endforeach; ?>
    </div><p class="muted">Học viên có thể làm lại các phần được cấp quyền bao nhiêu lần cũng được.</p></fieldset>
    <label class="check"><input type="checkbox" name="active" <?= $checked ? 'checked' : '' ?>> Cho phép học viên đăng nhập</label>
    <div class="actions"><button class="primary"><?= $editing ? 'Lưu thay đổi' : 'Tạo tài khoản' ?></button><a href="./">Hủy</a></div>
  </form></section>
<?php else: ?>
  <div class="heading"><div><h1>Tài khoản học viên</h1><p class="muted">Cấp quyền thi theo từng chương trình và từng môn MOS.</p></div><a href="?new=1" class="primary">+ Tạo tài khoản</a></div>
  <section class="panel listing">
    <form method="get" class="actions search"><label class="sr-only" for="q">Tìm học viên</label><input id="q" type="search" name="q" placeholder="Tìm theo tên hoặc tên đăng nhập" value="<?= h($search) ?>"><button>Tìm</button><?php if ($search): ?><a href="./">Xóa lọc</a><?php endif; ?></form>
    <div class="table-scroll"><table><thead><tr><th>Học viên</th><th>Quyền làm bài</th><th>Trạng thái</th><th><span class="sr-only">Thao tác</span></th></tr></thead><tbody>
    <?php foreach ($students as $student): ?><tr>
      <td><strong><?= h($student['name']) ?></strong><small><?= h($student['username']) ?></small></td>
      <td><?php $grants = clean_permissions(json_decode($student['permissions'], true)); ?>
      <?php if (!$grants): ?><span class="muted">Chưa cấp quyền</span><?php endif; ?>
      <?php foreach ($grants as $grant): ?><span class="badge"><?= h(PERMISSIONS[$grant]) ?></span><?php endforeach; ?></td>
      <td><span class="state <?= $student['active'] ? 'on' : '' ?>"><?= $student['active'] ? 'Đang hoạt động' : 'Đã khóa' ?></span></td>
      <td><a href="?edit=<?= h($student['id']) ?>">Chỉnh sửa</a></td>
    </tr><?php endforeach; ?>
    <?php if (!$students): ?><tr><td colspan="4" class="empty"><?= $search === '' ? 'Chưa có tài khoản học viên.' : 'Không tìm thấy học viên.' ?></td></tr><?php endif; ?>
    </tbody></table></div>
  </section>
<?php endif; ?>
</main></body></html>
