"""Human-readable Actions result. Only reads artifacts, never executes PR data."""
import html
import json
import os
from datetime import datetime, timezone
from pathlib import Path
from resolution_ui import write_resolution_ui


def render(directory, outcome, repo, number, fork=False):
    directory = Path(directory)
    context_path = directory / 'context.json'
    if context_path.exists():
        context = json.loads(context_path.read_text(encoding='utf-8'))
        fork, number = context['fork'], context['number']
    report_path = directory / 'report.json'
    report = json.loads(report_path.read_text(encoding='utf-8')) if report_path.exists() else {}
    validation_path = directory / 'validation.json'
    validation = json.loads(validation_path.read_text(encoding='utf-8')) if validation_path.exists() else None
    proposed_path = directory / 'pr-changes.json'
    proposed = json.loads(proposed_path.read_text(encoding='utf-8')) if proposed_path.exists() else {}
    proposed_changes = proposed.get('changes')
    conflicts = report.get('conflicts', [])
    unresolved = [c for c in conflicts if c.get('choice') is None]
    esc = lambda value: html.escape(str(value))
    url = 'https://github.com/' + repo + '/actions/workflows/'
    result_path = directory / 'result.json'
    result = json.loads(result_path.read_text(encoding='utf-8')) if result_path.exists() else {}
    if outcome == 'success':
        title = '✅ Книгу удалось объединить'
        message = 'Проверка успешна. Автоматическая проверка не меняет ветки. Перед использованием результата откройте книгу в Excel, пересчитайте и сохраните.'
    elif validation and validation['errors']:
        title = '❌ Нужно исправить данные компонентов'
        message = f"Найдено ошибок: {validation['errors']}. Слияние остановлено до записи в ветку. Подробности — в таблице проверки компонентов ниже."
    elif unresolved:
        title = '⚠️ Не удалось объединить книгу: нужен выбор стороны'
        message = f'Неразрешённых конфликтов: {len(unresolved)}. Это расхождения между версиями, а не ошибка запуска.'
    else:
        title = '❌ Проверка не завершилась'
        error = directory / 'failure.txt'
        message = report.get('message') or (error.read_text(encoding='utf-8') if error.exists() else 'Проверка книги не запускалась или остановилась раньше. Откройте красный шаг в разделе Jobs.')
    if outcome != 'success' and 'existing rows moved' in str(report.get('message', '')):
        title = '⚠️ Слияние остановлено: перемещены строки компонентов'
        message = 'Изменилось положение существующего компонента. Автоматический перенос связанных формул пока не поддерживается. Конфликты не проверены полностью. Техническая причина: ' + report['message']
    if outcome == 'success' and result:
        message = 'Объединение подготовлено. Перед использованием пересчитайте книгу в Excel и проверьте diff результата.'
    parts = [f'<h2>{title}</h2><p>{esc(message)}</p>', f'<p>PR: <a href="https://github.com/{esc(repo)}/pull/{esc(number)}">#{esc(number)}</a>. Наше (ours) — ветка PR; их (theirs) — целевая ветка.</p>']
    conflict_status = (f'Найдено нерешённых конфликтов {len(unresolved)}; проверка не завершена'
                       if unresolved else 'Поиск конфликтов не завершён')
    changes = report.get('changes')
    if outcome == 'success' and changes is not None:
        modified = changes.get('modified', [])
        count = len({(c['sheet'], str(c['part'])) for c in modified})
        parts.insert(1, f"<p><strong>Добавлено {len(changes.get('added', []))} · Изменено {count} · Удалено {len(changes.get('deleted', []))} · Конфликтов {len(unresolved)}</strong></p>")
    elif proposed_changes is not None:
        modified = proposed_changes.get('modified', [])
        count = len({(c['sheet'], str(c['part'])) for c in modified})
        parts.insert(1, f"<p><strong>В PR: добавлено {len(proposed_changes.get('added', []))} · Изменено {count} · Удалено {len(proposed_changes.get('deleted', []))} · {conflict_status}</strong></p>")
    else:
        parts.insert(1, f'<p><strong>{conflict_status}. Итог изменений пока не рассчитан.</strong></p>')
    sha = os.environ.get('GITHUB_SHA', '')
    run = os.environ.get('GITHUB_RUN_ID', '')
    attempt = os.environ.get('GITHUB_RUN_ATTEMPT', '1')
    checked = datetime.now(timezone.utc).isoformat(timespec='seconds')
    if sha:
        parts.append(f'<p>Версия проверяющего кода: <a href="https://github.com/{esc(repo)}/commit/{esc(sha)}">{esc(sha[:12])}</a>. Проверено: {esc(checked)} (UTC).</p>')
    if run:
        parts.append(f'<p><a href="https://github.com/{esc(repo)}/actions/runs/{esc(run)}/attempts/{esc(attempt)}">Открыть запуск проверки, попытка {esc(attempt)}</a>. Re-run использует прежнюю версию кода; для обновлённой версии выберите Run workflow.</p>')
    def display(value):
        if value == {'missing': True}:
            return 'Удалено / отсутствует'
        if isinstance(value, dict) and 'sha256' in value:
            return 'Бинарная версия ' + value['sha256'][:12]
        text = value if isinstance(value, str) else json.dumps(value, ensure_ascii=False)
        return esc(text[:500])
    if proposed_changes is not None:
        parts.append('<h3>Изменения автора PR</h3><p>Сравнение с общей исходной версией веток. Это предложения автора, включая спорные поля; выбор ours/theirs к этому списку не применяется. Окончательный результат определяется после разрешения конфликтов.</p>')
        for heading, key in [('Добавленные компоненты', 'added'), ('Удалённые компоненты', 'deleted'), ('Изменённые поля', 'modified')]:
            records = proposed_changes.get(key, [])
            if not records:
                continue
            parts.append(f'<h4>{heading}: {len(records)}</h4><table><tr><th>Лист</th><th>Компонент</th><th>Строка</th><th>Поле</th><th>Было в общей версии</th><th>Стало в PR</th></tr>')
            for c in records[:200]:
                parts.append('<tr>' + ''.join('<td>' + display(c.get(k, '')) + '</td>' for k in ('sheet', 'part', 'row', 'field', 'before', 'after')) + '</tr>')
            parts.append('</table>')
            if len(records) > 200:
                parts.append('<p>Показаны первые 200 записей. Полный список — в pr-changes.json в Artifacts.</p>')
        if not any(proposed_changes.get(k) for k in ('added', 'deleted', 'modified')):
            parts.append('<p>Автор не изменял значения и формулы компонентов.</p>')
    elif proposed.get('message'):
        parts.append('<h3>Изменения автора PR</h3><p>Не удалось составить достоверный список: ' + esc(proposed['message']) + '</p>')
    for heading, records in [('Нерешённые конфликты', unresolved),
                             ('Разрешённые конфликты', [c for c in conflicts if c.get('choice') is not None])]:
        if not records:
            continue
        parts.append(f'<h3>{heading}: {len(records)}</h3><table><tr><th>Место</th><th>Исходное</th><th>Наше</th><th>Их</th><th>Решение</th></tr>')
        for c in records:
            place = ' / '.join(str(c[k]) for k in ('sheet', 'part', 'field') if k in c)
            if c.get('kind') == 'binary_part':
                place = 'VBA: макросы различаются (выбираются целиком)'
            elif c.get('kind') == 'row_order':
                place += ' / Порядок строк листа'
            elif c.get('kind') == 'cell_style':
                place += ' / Оформление ячейки'
            elif c.get('kind') == 'conditional_format':
                place += ' / Все правила условного оформления листа'
            elif c.get('kind') == 'sheet_layout':
                place += ' / Параметры листа'
            elif c.get('kind') == 'hyperlink':
                place += ' / Гиперссылка'
            elif c.get('kind') == 'style_definition':
                place += ' / Определение стиля'
            elif c.get('kind') == 'column_layout':
                place += ' / Оформление колонок'
            elif c.get('kind') == 'record':
                place += ' / Запись целиком (добавление, изменение или удаление)'
            parts.append(f'<tr><td>{esc(place)}</td><td>{display(c.get("base"))}</td><td>{display(c.get("ours"))}</td><td>{display(c.get("theirs"))}</td><td>{esc(c.get("choice") or "Не выбрано")}</td></tr>')
        parts.append('</table>')
    changes = report.get('changes')
    if outcome == 'success' and changes is not None:
        parts.append('<h3>Итог слияния: изменения в книге</h3><p>Относительно целевой ветки PR. Учитываются значения и формулы; оформление не входит в этот список.</p>')
        added, deleted, modified = (changes.get(k, []) for k in ('added', 'deleted', 'modified'))
        components = {(c['sheet'], str(c['part'])) for c in modified}
        parts.append(f'<p>Добавлено компонентов: {len(added)}. Удалено: {len(deleted)}. Изменено: {len(components)} (полей: {len(modified)}).</p>')
        for heading, records in [('Добавленные компоненты', added), ('Удалённые компоненты', deleted), ('Изменённые поля', modified)]:
            if not records:
                continue
            parts.append(f'<h4>{heading}</h4><table><tr><th>Лист</th><th>Компонент</th><th>Строка</th><th>Поле</th><th>Было</th><th>Стало</th></tr>')
            for c in records[:200]:
                parts.append('<tr>' + ''.join('<td>' + display(c.get(k, '')) + '</td>' for k in ('sheet', 'part', 'row', 'field', 'before', 'after')) + '</tr>')
            parts.append('</table>')
            if len(records) > 200:
                parts.append('<p>Показаны первые 200 записей. Полный список — в report.json в Artifacts.</p>')
        if not any((added, deleted, modified)):
            parts.append('<p>Изменений значений и формул нет.</p>')
    elif outcome != 'success':
        parts.append('<p>Итоговый список изменений будет доступен после успешного объединения книги.</p>')
    if validation is not None:
        parts.append(f"<h3>Проверка компонентов</h3><p>Ошибок: {validation['errors']} · Предупреждений: {validation['warnings']}. Проверена версия: {esc(validation['phase'])}.</p>")
        issues = validation.get('issues', [])
        current = [i for i in issues if not i.get('existing') or i['severity'] == 'error']
        existing = [i for i in issues if i.get('existing') and i['severity'] != 'error']
        def issue_table(records):
            parts.append('<table><tr><th>Уровень</th><th>Лист</th><th>Компонент</th><th>Ячейка</th><th>Причина</th></tr>')
            for issue in records[:200]:
                level = 'Ошибка' if issue['severity'] == 'error' else 'Предупреждение'
                parts.append('<tr>' + ''.join('<td>' + esc(v) + '</td>' for v in (level, issue['sheet'], issue['part'], issue['cell'], issue['message'])) + '</tr>')
            parts.append('</table>')
            if len(records) > 200:
                parts.append('<p>Показаны первые 200 записей раздела.</p>')
        if current:
            parts.append('<h4>Требуют внимания в этой проверке</h4>')
            issue_table(sorted(current, key=lambda i: i['severity'] != 'error'))
        elif issues:
            parts.append('<p>Новых замечаний нет.</p>')
        else:
            parts.append('<p>Ошибок компонентов не найдено.</p>')
        if existing:
            parts.append(f'<details><summary>Замечания целевой ветки: {len(existing)} — не блокируют слияние</summary><p>Эти замечания уже присутствуют в целевой ветке и не добавлены автором PR.</p>')
            issue_table(existing)
            parts.append('</details>')
        if issues:
            parts.append('<p>Полный список — в validation.json в Artifacts.</p>')
        if validation['errors']:
            parts.append('<p>Исправьте ошибки и отправьте новый коммит. Выбор ours/theirs не обходит проверку компонентов.</p>')
    if conflicts:
        run_id = os.environ.get('GITHUB_RUN_ID', '')
        artifacts_url = f'https://github.com/{repo}/actions/runs/{run_id}#artifacts' if run_id else url + 'xlsm-check.yml'
        parts.append('<h3>Индивидуальный выбор сторон</h3><p>Скачайте артефакт этого запуска и откройте <b>resolve-conflicts.html</b> в браузере. Выберите ours/theirs для каждого конфликта и нажмите «Скопировать решения». Затем в workflow объединения выберите <b>manual</b> и вставьте текст в <b>resolutions_json</b>. Редактировать JSON вручную не нужно.</p>')
        parts.append(f'<p><a href="{esc(artifacts_url)}">Открыть артефакты запуска</a>. Решения привязаны к этим версиям книг; после изменения PR нужен новый отчёт.</p>')
    style_changes = report.get('style_changes', [])
    if outcome == 'success' and style_changes:
        parts.append(f'<h3>Изменения оформления: {len(style_changes)}</h3><table><tr><th>Лист</th><th>Компонент</th><th>Поле</th><th>Было</th><th>Стало</th></tr>')
        for c in style_changes[:100]:
            parts.append('<tr>' + ''.join('<td>' + display(c.get(k, '')) + '</td>' for k in ('sheet', 'part', 'field', 'before', 'after')) + '</tr>')
        parts.append('</table><p>Полный список изменений оформления — в report.json.</p>')
    if outcome != 'success' and not unresolved and not (validation and validation['errors']):
        parts.append('<h3>Что мешает завершить слияние</h3><p>' + esc(message) + '</p>')
    if outcome == 'success':
        for heading, records, fields in [
                ('Перемещения компонентов', report.get('row_moves', []), ('sheet', 'part', 'before', 'after')),
                ('Перенесённые ссылки в формулах', report.get('formula_moves', []), ('sheet', 'cell', 'before', 'after'))]:
            if not records:
                continue
            parts.append(f'<h3>{heading}: {len(records)}</h3><table><tr><th>Лист</th><th>Компонент / ячейка</th><th>Было</th><th>Стало</th></tr>')
            for record in records[:100]:
                parts.append('<tr>' + ''.join('<td>' + display(record.get(k, '')) + '</td>' for k in fields) + '</tr>')
            parts.append('</table><p>Полный список — в report.json.</p>')
    parts.append('<h3>Что делать дальше</h3>')
    if result.get('mode') == 'fork_result':
        parts.append(f'<p>PR с результатом: <a href="{esc(result["url"])}">#{esc(result["number"])}</a>. Исходный PR и личный форк не изменены. Проверьте и примите новый PR; затем исходный можно закрыть вручную.</p>')
    elif result.get('mode') == 'updated':
        parts.append('<p>Объединение записано в ветку исходного PR.</p>')
    elif fork and (unresolved or outcome == 'success'):
        parts.append(f'<p>PR из форка. Откройте <a href="{url}xlsm-update.yml">Объединить XLSM</a> → Run workflow → номер PR {esc(number)} → ours/theirs. Результат будет в новой ветке и новом PR общего репозитория. Личный форк и исходный PR не изменятся.</p>')
    elif unresolved:
        parts.append(f'<p>Откройте <a href="{url}xlsm-update.yml">Объединить XLSM</a> → Run workflow → master → номер PR {esc(number)} → ours или theirs → Run workflow. Независимые изменения сохранятся. При расхождении VBA выбирается весь VBA-проект стороны.</p>')
    elif outcome != 'success' and 'existing rows moved' in str(report.get('message', '')):
        parts.append('<p>Нужно вручную объединить книгу с проверкой ссылок либо использовать обработчик с поддержкой переноса строк. Выбор ours/theirs не снимает это ограничение. Для повторной проверки используйте новый Run workflow после исправления книги.</p>')
    elif outcome != 'success' and not (validation and validation['errors']):
        parts.append('<p>Если причина — структура книги или неподдерживаемые расширения оформления, нужен ручной разбор. Выбор ours/theirs не обходит эти ограничения.</p>')
    parts.append(f'<p><a href="{url}xlsm-check.yml">Повторить проверку по номеру PR</a>. Подробности и исходные книги находятся в Artifacts этого запуска.</p>')
    return '\n'.join(parts)


if __name__ == '__main__':
    write_resolution_ui('xlsm-artifacts', os.environ['GITHUB_REPOSITORY'], os.environ.get('PR_NUMBER', ''))
    output = render('xlsm-artifacts', os.environ.get('MERGE_OUTCOME', 'failure'),
                    os.environ['GITHUB_REPOSITORY'], os.environ.get('PR_NUMBER', ''),
                    os.environ.get('IS_FORK') == 'true')
    Path('xlsm-artifacts').mkdir(exist_ok=True)
    Path('xlsm-artifacts/summary.html').write_text(output, encoding='utf-8')
    with open(os.environ['GITHUB_STEP_SUMMARY'], 'a', encoding='utf-8') as stream:
        stream.write(output)
