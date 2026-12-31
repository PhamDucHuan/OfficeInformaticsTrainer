<?php
declare(strict_types=1);

// Account identity is supplied by the authenticated API, never by the score payload.
function store_score(int $accountId, array $data): string
{
    $id = input($data, 'attemptId');
    $permission = input($data, 'permission');
    $exam = trim(input($data, 'examId'));
    $title = trim(input($data, 'title'));
    $office = input($data, 'office');
    $answers = input($data, 'answers');
    $training = $data['training'] ?? null;
    $finished = $data['finished'] ?? null;
    $duration = $data['duration'] ?? null;
    $max = $data['maximum'] ?? null;
    if (!preg_match('/\A[a-f0-9]{32}\z/', $id) || !isset(PERMISSIONS[$permission])
        || $exam === '' || strlen($exam) > 160 || $title === '' || mb_strlen($title) > 350
        || !in_array($office, ['2016', '2019', '365'], true) || !is_bool($training)
        || !is_int($finished) || $finished < 1 || $finished > 253402300799
        || !is_int($duration) || $duration < 0 || $duration > 2147483647
        || !in_array($max, [100, 1000], true) || ($max === 100 && !str_starts_with($permission, 'mos-'))
        || !preg_match('/\A[01?]{1,4096}\z/', $answers)) {
        throw new InvalidArgumentException('Dữ liệu điểm không hợp lệ.');
    }

    // Same rounding and unrounded pass threshold as ExamScoring.Evaluate.
    $total = strlen($answers);
    $correct = substr_count($answers, '1');
    $pending = substr_count($answers, '?');
    $score = (int)round($correct * $max / $total, 0, PHP_ROUND_HALF_EVEN);
    $verdict = $correct * 10 >= $total * 7 ? 'pass'
        : (($correct + $pending) * 10 < $total * 7 ? 'fail' : 'pending');

    query('INSERT INTO exam_scores
        (account_id, attempt_id, permission, exam_id, title, office, training, finished, received,
         duration, answers, correct, pending, score, maximum, verdict)
        VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?) ON CONFLICT(account_id, attempt_id) DO NOTHING',
        [$accountId, $id, $permission, $exam, $title, $office, (int)$training, $finished,
         time(), $duration, $answers, $correct, $pending, $score, $max, $verdict]);
    return $id;
}
