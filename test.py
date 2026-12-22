from pathlib import Path
import pandas as pd
import json

ROOT = Path("input")
OUT_ROOT = Path("output")

OUT_ROOT.mkdir(exist_ok=True)

def excel_to_json_dict(xls_path: Path):

    df = pd.read_excel(xls_path, engine="xlrd")

    df = df.replace(r'^\s*$', pd.NA, regex=True)
    df = df.dropna(how="all")
    df = df.dropna(axis=1, how="all")

    rows = df.to_dict(orient="records")

    clean_rows = [
        {k: v for k, v in row.items() if pd.notna(v)}
        for row in rows
    ]

    if not clean_rows:
        return {}

    res = {
        "name": clean_rows[0][list(clean_rows[0].keys())[0]],
        "group": clean_rows[0][list(clean_rows[0].keys())[0]],
        "subjects": {
            f"subj_{(i-3)//4 + 1}": {
                "name": clean_rows[i].get("Unnamed: 1"),
                "period": clean_rows[i+2].get("Unnamed: 1"),
                "nchet": {
                    "plane": {
                        "monday": {
                            "classroom": {f"par_{j-3}": clean_rows[i].get(f"Unnamed: {j}") for j in range(4, 10)},
                            "type":      {f"par_{j-3}": clean_rows[i+1].get(f"Unnamed: {j}") for j in range(4, 10)}
                        },
                        "tuesday": {
                            "classroom": {f"par_{j-9}": clean_rows[i].get(f"Unnamed: {j}") for j in range(10, 16)},
                            "type":      {f"par_{j-9}": clean_rows[i+1].get(f"Unnamed: {j}") for j in range(10, 16)}
                        },
                        "wednesday": {
                            "classroom": {f"par_{j-15}": clean_rows[i].get(f"Unnamed: {j}") for j in range(16, 22)},
                            "type":      {f"par_{j-15}": clean_rows[i+1].get(f"Unnamed: {j}") for j in range(16, 22)}
                        },
                        "thursday": {
                            "classroom": {f"par_{j-21}": clean_rows[i].get(f"Unnamed: {j}") for j in range(22, 28)},
                            "type":      {f"par_{j-21}": clean_rows[i+1].get(f"Unnamed: {j}") for j in range(22, 28)}
                        },
                        "friday": {
                            "classroom": {f"par_{j-27}": clean_rows[i].get(f"Unnamed: {j}") for j in range(28, 34)},
                            "type":      {f"par_{j-27}": clean_rows[i+1].get(f"Unnamed: {j}") for j in range(28, 34)}
                        },
                        "saturday": {
                            "classroom": {f"par_{j-33}": clean_rows[i].get(f"Unnamed: {j}") for j in range(34, 40)},
                            "type":      {f"par_{j-33}": clean_rows[i+1].get(f"Unnamed: {j}") for j in range(34, 40)}
                        }
                    }
                },
                "chet": {
                    "plane": {
                        "monday": {
                            "classroom": {f"par_{j-3}": clean_rows[i+2].get(f"Unnamed: {j}") for j in range(4, 10)},
                            "type":      {f"par_{j-3}": clean_rows[i+3].get(f"Unnamed: {j}") for j in range(4, 10)}
                        },
                        "tuesday": {
                            "classroom": {f"par_{j-3}": clean_rows[i+2].get(f"Unnamed: {j}") for j in range(10, 16)},
                            "type":      {f"par_{j-3}": clean_rows[i+3].get(f"Unnamed: {j}") for j in range(10, 16)}
                        },
                        "wednesday": {
                            "classroom": {f"par_{j-3}": clean_rows[i+2].get(f"Unnamed: {j}") for j in range(16, 22)},
                            "type":      {f"par_{j-3}": clean_rows[i+3].get(f"Unnamed: {j}") for j in range(16, 22)}
                        },
                        "thursday": {
                            "classroom": {f"par_{j-3}": clean_rows[i+2].get(f"Unnamed: {j}") for j in range(22, 28)},
                            "type":      {f"par_{j-3}": clean_rows[i+3].get(f"Unnamed: {j}") for j in range(22, 28)}
                        },
                        "friday": {
                            "classroom": {f"par_{j-3}": clean_rows[i+2].get(f"Unnamed: {j}") for j in range(28, 34)},
                            "type":      {f"par_{j-3}": clean_rows[i+3].get(f"Unnamed: {j}") for j in range(28, 34)}
                        },
                        "saturday": {
                            "classroom": {f"par_{j-3}": clean_rows[i+2].get(f"Unnamed: {j}") for j in range(34, 40)},
                            "type":      {f"par_{j-3}": clean_rows[i+3].get(f"Unnamed: {j}") for j in range(34, 40)}
                        }
                    }
                },
                "teacher": clean_rows[i].get("Unnamed: 40")
            }
            for i in range(3, len(clean_rows), 4)
            if i + 3 < len(clean_rows)
        }
    }

    return res


# ищем все excel во всех подпапках
excel_files = list(ROOT.rglob("*.xls")) + list(ROOT.rglob("*.xlsx"))

print(f"Найдено файлов: {len(excel_files)}")

for src in excel_files:

    try:

        res = excel_to_json_dict(src)

        rel = src.relative_to(ROOT)
        out_path = (OUT_ROOT / rel).with_suffix(".json")

        out_path.parent.mkdir(parents=True, exist_ok=True)

        with open(out_path, "w", encoding="utf-8") as f:
            json.dump(res, f, ensure_ascii=False, indent=2)

        print(f"✅ {src}")

    except Exception as e:

        print(f"❌ Ошибка обработки файла: {src}")
        print(f"   Причина: {e}")