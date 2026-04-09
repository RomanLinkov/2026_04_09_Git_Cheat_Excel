import pandas as pd
import subprocess
import os
import re
from deep_translator import GoogleTranslator

def get_pro_structured_guide():
    file_name = "Git_Ultimate_Pro_Guide.xlsx"
    
    # 20 ТОП-АЛИАСОВ (Ваши суперсилы)
    top_aliases = {
        "lg": ["Цветной лог-граф", "log --color --graph --pretty=format:'%Cred%h%Creset -%C(yellow)%d%Creset %s %Cgreen(%cr) %C(bold blue)<%an>%Creset' --abbrev-commit"],
        "st": ["Короткий статус", "status -s"],
        "co": ["Быстрый переход (checkout)", "checkout"],
        "undo": ["Отменить коммит (мягко)", "reset --soft HEAD~1"],
        "zip": ["Создать архив проекта", "archive --format=zip HEAD -o repo.zip"],
        "up": ["Умное обновление (rebase)", "pull --rebase --autostash"],
        "last": ["Последний коммит", "log -1 HEAD"],
        "br": ["Ветки с деталями", "branch -v"],
        "unstage": ["Убрать из индекса", "reset HEAD --"],
        "amend": ["Быстро поправить коммит", "commit --amend --no-edit"],
        "save": ["Быстрое сохранение (stash)", "stash save"],
        "pop": ["Вернуть сохраненное (stash)", "stash pop"],
        "cleanup": ["Удалить мусор и ветки", "fetch -p && git branch -vv | grep 'gone' | awk '{print $1}' | xargs git branch -d"],
        "alias": ["Список всех алиасов", "config --get-regexp ^alias\\."],
        "who": ["Кто автор строки (blame)", "blame"],
        "today": ["Мои коммиты за сегодня", "log --since='00:00:00' --all --no-merges --oneline --author=\"$(git config user.name)\""],
        "sync": ["Полная синхронизация", "fetch --all && git pull"],
        "desc": ["Описание веток", "branch -av"],
        "r-hard": ["Сброс до состояния сервера", "reset --hard @{u}"],
        "outgoing": ["Что еще не улетело на сервер", "log @{u}.."]
    }

    plumbing_logic = {
        "credential": "Служба хранения паролей",
        "http-": "Передача данных по сети",
        "merge-": "Алгоритмы слияния веток",
        "remote-": "Драйверы связи с сервером",
        "upload-": "Службы отправки данных",
        "gui": "Графический интерфейс",
        "lfs": "Работа с большими файлами"
    }

    official_manual_data = {
        "init": "Создаёт новый локальный репозиторий",
        "clone": "Скачивает репозиторий с историей изменений",
        "status": "Список новых или изменённых файлов",
        "diff": "Различия в ещё не проиндексированных файлах",
        "add": "Индексирует файл для коммита",
        "commit": "Фиксирует изменения в истории версий",
        "reset": "Отмена индексации или откат коммитов",
        "branch": "Работа с ветками коммитов",
        "switch": "Переключение на выбранную ветку",
        "merge": "Слияние веток",
        "stash": "Временное сохранение незавершенных изменений",
        "push": "Загрузка изменений в удаленный репозиторий",
        "pull": "Загрузка и объединение (fetch + merge)",
        "fetch": "Скачивание истории из удаленного репозитория"
    }

    print("🚀 Собираю данные из Git...")
    res_all = subprocess.run(['git', 'help', '--all'], capture_output=True, text=True, encoding='utf-8')
    res_cmds = subprocess.run(['git', '--list-cmds=main,others,alias'], capture_output=True, text=True, encoding='utf-8')
    
    all_names = set(res_cmds.stdout.split())
    all_names.update(top_aliases.keys())
    
    official_docs, groups = {}, {}
    curr_group = "3. Дополнительные (Редкие)"
    
    for line in res_all.stdout.split('\n'):
        if "Main Porcelain" in line: curr_group = "1. Основные (Официальный гайд)"
        elif "Ancillary" in line: curr_group = "2. Вспомогательные"
        
        match = re.match(r'^\s\s\s?([a-z0-9-]+)\s+(.+)$', line)
        if match:
            official_docs[match.group(1)] = match.group(2)
            groups[match.group(1)] = curr_group

    translator = GoogleTranslator(source='en', target='ru')
    final_data = []

    print("🧠 Обрабатываю и перевожу...")
    for cmd in sorted(all_names):
        is_top = cmd in top_aliases
        group = "0. ТОП АЛИАСЫ (Суперсилы)" if is_top else groups.get(cmd, "4. Системные (Мусор)")
        
        if is_top:
            desc_ru = top_aliases[cmd][0]
            activation = f"git config --global alias.{cmd} \"{top_aliases[cmd][1]}\""
            rank = 0
        elif cmd in official_manual_data:
            desc_ru = official_manual_data[cmd]
            activation = "Уже встроено"
            rank = 1
        elif cmd in official_docs:
            try: desc_ru = translator.translate(official_docs[cmd])
            except: desc_ru = official_docs[cmd]
            activation = "Уже встроено"
            rank = 2 if group.startswith("1") else 3
        else:
            match_key = next((k for k in plumbing_logic if k in cmd), None)
            desc_ru = plumbing_logic[match_key] if match_key else "Внутренний механизм Git"
            activation = "Вызывается автоматически"
            rank = 5

        risk = "🔴" if any(x in cmd for x in ["reset", "clean", "rm", "delete", "hard"]) else "🟢"
        final_data.append([group, rank, f"git {cmd}", desc_ru, risk, activation])

    writer = pd.ExcelWriter(file_name, engine='xlsxwriter')
    df = pd.DataFrame(final_data, columns=["Группа", "Ранг", "Команда", "Что делает", "Риск", "Инструкция"])
    df.sort_values(by=["Группа", "Ранг", "Команда"]).to_excel(writer, sheet_name='Git Guide', index=False)

    # Рецепты
    recipes = [
        ["Исправить последний коммит", "Добавить файл или сменить текст", "git commit --amend --no-edit"],
        ["Всё вернуть как было", "Отменить все локальные правки", "git reset --hard HEAD"],
        ["Случайно удалил ветку", "Вернуть удаленную ветку", "git reflog -> найти хеш -> git checkout -b ветка хеш"]
    ]
    pd.DataFrame(recipes, columns=["Задача", "Ситуация", "Код"]).to_excel(writer, sheet_name='Рецепты', index=False)

    # Дизайн
    workbook, ws = writer.book, writer.sheets['Git Guide']
    yellow = workbook.add_format({'bg_color': '#FFFF00', 'border': 1})
    grey = workbook.add_format({'font_color': '#A0A0A0'}) 

    ws.set_column('A:A', 25)
    ws.set_column('C:C', 18)
    ws.set_column('D:D', 45)
    ws.set_column('F:F', 65)
    ws.freeze_panes(1, 0)
    ws.autofilter(0, 0, len(df), 5)

    sorted_df = df.sort_values(by=["Группа", "Ранг", "Команда"])
    for r_idx, row in enumerate(sorted_df.itertuples()):
        if row.Группа.startswith("0"):
            ws.set_row(r_idx + 1, None, yellow)
        if row.Группа.startswith("4"):
            ws.set_row(r_idx + 1, None, grey)

    writer.close()
    print(f"✨ Готово! Файл: {file_name}")
    os.startfile(file_name)

if __name__ == "__main__":
    get_pro_structured_guide()
