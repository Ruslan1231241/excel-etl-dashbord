import os, random
import pandas as pd

os.makedirs("input", exist_ok=True)
categories = ["Электроника", "Одежда", "Дом и сад", "Спорт", "Книги"]

for part in [1, 2]:
    rows = []
    for _ in range(150):
        rows.append({
            "Дата": f"2026-{random.randint(1, 11):02d}-{random.randint(1, 28):02d}",
            "Категория": random.choice(categories),
            "Сумма": random.choice([random.randint(500, 15000), -500, None]) # Добавляем грязь в данные
        })
    df = pd.DataFrame(rows)
    df = pd.concat([df, df.iloc[:10]]) # Добавляем 10 дубликатов
    df.to_excel(f"input/sales_part_{part}.xlsx", index=False)

print("Тестовые файлы созданы в папке input!")
