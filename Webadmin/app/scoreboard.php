<?php
declare(strict_types=1);
if (empty($admin) || $admin['role'] !== 'admin') {
    http_response_code(403);
    exit;
}

$verdicts = ['pass' => 'Đạt', 'fail' => 'Không đạt', 'pending' => 'Cần đối chiếu'];
$permission = input($_GET, 'subject');
$verdict = input($_GET, 'verdict');
$studentId = input($_GET, 'student');
$student = null;
$where = ["a.role = 'student'"];
$params = [];
if ($studentId !== '') {
    $student = query("SELECT username,name FROM accounts WHERE id = ? AND role = 'student'", [$studentId])->fetch();
    $where[] = 'a.id = ?';
    $params[] = $studentId;
}
if (isset(PERMISSIONS[$permission])) {
    $where[] = 's.permission = ?';
    $params[] = $permission;
}
if (isset($verdicts[$verdict])) {
    $where[] = 's.verdict = ?';
    $params[] = $verdict;
}
if ($search !== '') {
    db()->sqliteCreateFunction('fold_text', static fn($value) => mb_strtolower($value, 'UTF-8'), 1);
    $where[] = "instr(fold_text(a.name || ' ' || a.username || ' ' || s.title), ?) > 0";
    $params[] = mb_strtolower($search, 'UTF-8');
}
$from = ' FROM exam_scores s JOIN accounts a ON a.id = s.account_id WHERE ' . implode(' AND ', $where);
$stats = query("SELECT COUNT(*) AS total, COUNT(DISTINCT a.id) AS students,
    SUM(s.verdict = 'pass') AS passes, SUM(s.verdict = 'pending') AS pending" . $from, $params)->fetch();
$total = (int)$stats['total'];
$size = 20;
$pages = max(1, (int)ceil($total / $size));
$page = max(1, min($pages, (int)input($_GET, 'page')));
$offset = ($page - 1) * $size;
$rows = query("SELECT s.*, a.name, a.username" . $from .
    " ORDER BY s.finished DESC, s.id DESC LIMIT $size OFFSET $offset", $params)->fetchAll();
$base = '?scores=1' . ($studentId !== '' ? '&student=' . rawurlencode($studentId) : '');
$link = static fn(int $p) => $base . '&' . http_build_query(['q'=>$search, 'subject'=>$permission, 'verdict'=>$verdict, 'page'=>$p]);
$filtered = $search !== '' || $permission !== '' || $verdict !== '';
?>
<div class="heading scores-heading">
  <div>
    <h1>Bảng điểm học viên</h1>
    <?php if ($studentId !== ''): ?>
      <p><?= $student ? h($student['name'] . ' · ' . $student['username']) : 'Không tìm thấy học viên.' ?>
        <a href="?scores=1">Xem tất cả học viên</a></p>
    <?php else: ?>
      <p class="muted">Kết quả do ứng dụng học viên gửi sau mỗi lần nộp bài. Giờ Việt Nam.</p>
    <?php endif; ?>
  </div>
  <a href="<?= h($link($page)) ?>" class="primary">Làm mới</a>
</div>
<section class="panel listing scores" aria-label="Kết quả làm bài">
  <input type="checkbox" class="score-toggle" id="show-filters" aria-controls="score-filters" <?= $filtered ? 'checked' : '' ?>>
  <label class="score-toggle-label" for="show-filters">Tìm kiếm và lọc điểm</label>
  <form class="score-filters" id="score-filters" method="get">
    <input type="hidden" name="scores" value="1">
    <?php if ($studentId !== ''): ?><input type="hidden" name="student" value="<?= h($studentId) ?>"><?php endif; ?>
    <label>Tìm kiếm<input type="search" name="q" value="<?= h($search) ?>" placeholder="Học viên, tài khoản hoặc tên bài"></label>
    <label>Môn thi<select name="subject"><option value="">Tất cả môn</option>
      <?php foreach (PERMISSIONS as $key => $label): ?><option value="<?= h($key) ?>" <?= $permission === $key ? 'selected' : '' ?>><?= h($label) ?></option><?php endforeach; ?>
    </select></label>
    <label>Kết quả<select name="verdict"><option value="">Tất cả kết quả</option>
      <?php foreach ($verdicts as $key => $label): ?><option value="<?= h($key) ?>" <?= $verdict === $key ? 'selected' : '' ?>><?= h($label) ?></option><?php endforeach; ?>
    </select></label>
    <div class="actions"><button class="primary">Lọc điểm</button><?php if ($filtered): ?><a href="<?= h($base) ?>">Xóa lọc</a><?php endif; ?></div>
  </form>
  <p class="score-stats"><strong><?= $total ?> lượt nộp</strong><span><?= (int)$stats['students'] ?> học viên</span>
    <span><?= (int)$stats['passes'] ?> đạt</span>
    <span><?= $total - (int)$stats['passes'] - (int)$stats['pending'] ?> không đạt</span>
    <span><?= (int)$stats['pending'] ?> cần đối chiếu</span></p>
  <div class="table-scroll">
    <table aria-label="Bảng điểm">
      <thead><tr><th>Học viên</th><th>Môn và bài làm</th><th>Điểm</th><th>Kết quả</th><th>Thời điểm nộp</th></tr></thead>
      <tbody>
      <?php foreach ($rows as $row):
        $duration = (int)$row['duration'];
        $when = (int)$row['finished'] + 7 * 3600;
        $count = strlen($row['answers']);
      ?>
        <tr>
          <td><a href="?scores=1&amp;student=<?= h($row['account_id']) ?>"><?= h($row['name']) ?></a><small><?= h($row['username']) ?></small></td>
          <td><strong><?= h(PERMISSIONS[$row['permission']]) ?> <?= h($row['office']) ?></strong>
            <small><?= h($row['title']) ?> · <?= $row['training'] ? 'Luyện tập' : 'Kiểm tra' ?></small></td>
          <td><strong class="score-value"><?= (int)$row['score'] ?> / <?= (int)$row['maximum'] ?></strong>
            <small>Đúng <?= (int)$row['correct'] ?>/<?= $count ?> câu</small></td>
          <td><span class="state <?= $row['verdict'] === 'pass' ? 'on' : ($row['verdict'] === 'pending' ? 'pending' : '') ?>"><?= h($verdicts[$row['verdict']]) ?></span>
            <?php if ($row['pending']): ?><small><?= (int)$row['pending'] ?> câu cần đối chiếu</small><?php endif; ?></td>
          <td><time datetime="<?= gmdate('c', (int)$row['finished']) ?>"><?= gmdate('d/m/Y H:i', $when) ?></time>
            <small>Làm bài <?= sprintf('%02d:%02d:%02d', intdiv($duration, 3600), intdiv($duration % 3600, 60), $duration % 60) ?></small></td>
        </tr>
      <?php endforeach; ?>
      <?php if (!$rows): ?><tr><td class="empty" colspan="5"><?= $filtered ? 'Không tìm thấy lượt nộp phù hợp.' : 'Chưa nhận được điểm. Kết quả sẽ xuất hiện khi học viên nộp bài từ ứng dụng đã cập nhật.' ?></td></tr><?php endif; ?>
      </tbody>
    </table>
  </div>
  <?php if ($pages > 1): ?>
    <nav class="score-pages" aria-label="Phân trang bảng điểm">
      <?php if ($page > 1): ?><a href="<?= h($link($page - 1)) ?>">Trang trước</a><?php endif; ?>
      <span>Trang <?= $page ?> / <?= $pages ?></span>
      <?php if ($page < $pages): ?><a href="<?= h($link($page + 1)) ?>">Trang sau</a><?php endif; ?>
    </nav>
  <?php endif; ?>
</section>
