import pandas as pd
import subprocess
import os
import re
from deep_translator import GoogleTranslator
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

def get_golden_git_guide():
    # Топ-20 Алиасов
    top_aliases = {
        "lg": ["Красивый цветной лог-граф", "git config --global alias.lg \"log --color --graph --pretty=format:'%Cred%h%Creset -%C(yellow)%d%Creset %s %Cgreen(%cr) %C(bold blue)<%an>%Creset' --abbrev-commit\""],
        "st": ["Короткий статус", "git config --global alias.st \"status -s\""],
        "unstage": ["Убрать файл из индекса", "git config --global alias.unstage \"reset HEAD --\""],
        "last": ["Показать последний коммит", "git config --global alias.last \"log -1 HEAD\""],
        "amend": ["Добавить в последний коммит без правок", "git config --global alias.amend \"commit --amend --no-edit\""],
        "br": ["Ветки с деталями", "git config --global alias.br \"branch -v\""],
        "co": ["Быстрый переход (checkout)", "git config --global alias.co checkout"],
        "zip": ["Создать архив проекта", "git config --global alias.zip \"archive --format=zip HEAD -o repository.zip\""],
        "undo": ["Отменить коммит (мягко)", "git config --global alias.undo \"reset --soft HEAD~1\""],
        "clear": ["Удалить весь мусор (clean)", "git config --global alias.clear \"clean -fdx\""],
        "save": ["Быстрый stash", "git config --global alias.save \"stash save\""],
        "pop": ["Вернуть из stash", "git config --global alias.pop \"stash pop\""],
        "today": ["Мои коммиты за сегодня", "git config --global alias.today \"log --since=00:00:00 --all --no-merges --oneline\""],
        "incoming": ["Что нового на сервере?", "git config --global alias.incoming \"!git fetch && git log ..origin/master\""],
        "outgoing": ["Что я еще не отправил?", "git log origin/master..HEAD"],
        "aliases": ["Список всех моих алиасов", "git config --get-regexp ^alias\."],
        "up": ["Умное обновление (rebase)", "git pull --rebase --autostash"],
        "rem": ["Удалить ветку везде", "git config --global alias.rem \"!f() { git branch -d $1 && git push origin --delete $1; }; f\""],
        "who": ["Кто сколько накодил", "shortlog -s -n"],
        "fix": ["Быстрый commit -am", "git config --global alias.fix \"commit -am\""]
    }

    print("🤖 Собираю все 400+ команд...")
    res_a = subprocess.run(['git', 'help', '-a'], capture_output=True, text=True, encoding='utf-8')
    all_names = set(re.findall(r'\b[a-z0-9-]{2,}\b', res_a.stdout))
    all_names.update(top_aliases.keys())
    all_names = sorted([n for n in all_names if not n.startswith('git')])

    res_all = subprocess.run(['git', 'help', '--all'], capture_output=True, text=True, encoding='utf-8')
    descriptions, groups = {}, {}
    curr_group = "5. Внешние"
    for line in res_all.stdout.split('\n'):
        if "Main" in line: curr_group = "1. Основные"
        elif "Ancillary" in line: curr_group = "2. Вспомогательные"
        elif "Low-level" in line: curr_group = "3. Низкоуровневые"
        match = re.match(r'^\s\s\s?([a-z0-9-]+)\s+(.+)$', line)
        if match:
            descriptions[match.group(1)] = match.group(2)
            groups[match.group(1)] = curr_group

    translator = GoogleTranslator(source='en', target='ru')
    final_data = []

    for cmd in all_names:
        is_top = cmd in top_aliases
        group = "0. ТОП АЛИАСЫ" if is_top else groups.get(cmd, "5. Внешние")
        
        if is_top:
            desc_ru, activation = top_aliases[cmd][0], top_aliases[cmd][1]
        else:
            desc_en = descriptions.get(cmd, "External/Custom command")
            try: desc_ru = translator.translate(desc_en) if "External" not in desc_en else "Внешняя команда"
            except: desc_ru = "—"
            
            if group.startswith(("1","2","3")):
                activation = "Уже встроено в Git"
            else:
                activation = f"Создать алиас: git config --global alias.{cmd} 'аргументы' или установить git-{cmd}"

        final_data.append([group, f"git {cmd}", desc_ru, activation])
        if len(final_data) % 50 == 0: print(f"--- Прогресс: {len(final_data)}...")

    # Сохранение и раскраска
    file_name = "Git_Golden_Guide.xlsx"
    df = pd.DataFrame(final_data, columns=["Группа", "Команда", "Описание", "Инструкция / Активация"])
    df.sort_values(by=["Группа", "Команда"]).to_excel(file_name, index=False)

    print("🎨 Раскрашиваю топ-команды в желтый...")
    wb = load_workbook(file_name)
    ws = wb.active
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    
    for row in range(2, ws.max_row + 1):
        if ws.cell(row=row, column=1).value == "0. ТОП АЛИАСЫ":
            for cell in ws[row]:
                cell.fill = yellow_fill

    wb.save(file_name)
    print(f"✅ Готово! Файл: {file_name}")
    os.startfile(file_name)

get_golden_git_guide()
