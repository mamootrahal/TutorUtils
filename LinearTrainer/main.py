#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import argparse
import random
import re
import time
from datetime import datetime
from fractions import Fraction
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter


ATTEMPTS_SHEET = "Attempts"
STATS_SHEET = "Stats"

# Деноминаторы, которые дают КОНЕЧНУЮ десятичную запись (2^a * 5^b)
# 8 -> 0.125 (3 знака), 40 -> 0.025 (3 знака) и т.п.
ALLOWED_DENOMS = (1, 2, 4, 5, 8, 10, 20, 25, 40)


# ---------- форматирование (Fraction -> аккуратная десятичная строка) ----------

def _factor_count(n: int, p: int) -> int:
    c = 0
    while n % p == 0:
        n //= p
        c += 1
    return c


def frac_to_decimal_str(x: Fraction) -> str:
    """
    Точное преобразование Fraction -> конечная десятичная строка
    (без float). Работает корректно, если знаменатель имеет только 2 и 5.
    """
    x = Fraction(x)  # normalize
    if x.denominator == 1:
        return str(x.numerator)

    sign = "-" if x < 0 else ""
    p = abs(x.numerator)
    q = x.denominator

    a2 = _factor_count(q, 2)
    a5 = _factor_count(q, 5)

    # Проверка конечной десятичной записи
    остаток = q // (2 ** a2) // (5 ** a5)
    if остаток != 1:
        # На практике у нас такого не будет из-за ALLOWED_DENOMS
        # но пусть будет честная защита.
        return sign + f"{p}/{q}"

    k = max(a2, a5)  # число знаков после запятой
    scale = (10 ** k) // q  # q гарантированно делит 10^k
    n = p * scale

    s = str(n)
    if k == 0:
        return sign + s

    if len(s) <= k:
        s = s.zfill(k + 1)

    int_part = s[:-k]
    frac_part = s[-k:].rstrip("0")
    if not frac_part:
        return sign + int_part
    return sign + int_part + "." + frac_part


def fmt_ax(a: Fraction) -> str:
    """Format a*x as 'x', '-x', '0.5x', '-1.25x'."""
    if a == 1:
        return "x"
    if a == -1:
        return "-x"
    return f"{frac_to_decimal_str(a)}x"


def fmt_expr(ax_coeff: Fraction, b: Fraction) -> str:
    """Format 'ax + b' nicely, omitting +0."""
    left = fmt_ax(ax_coeff)
    if b == 0:
        return left
    sign = "+" if b > 0 else "-"
    return f"{left} {sign} {frac_to_decimal_str(abs(b))}"


# ---------- генерация "адекватных" десятичных дробей ----------

def rand_dec_fraction(
    rng: random.Random,
    num_min: int,
    num_max: int,
    *,
    allow_zero: bool = True,
    prefer_nonint: bool = True,
) -> Fraction:
    """
    Возвращает Fraction с знаменателем из ALLOWED_DENOMS.
    prefer_nonint=True: чаще выбирает denom > 1 (т.е. нецелые).
    """
    while True:
        if prefer_nonint and rng.random() < 0.75:
            denom = rng.choice([d for d in ALLOWED_DENOMS if d != 1])
        else:
            denom = rng.choice(ALLOWED_DENOMS)

        num = rng.randint(num_min, num_max)
        if not allow_zero and num == 0:
            continue

        f = Fraction(num, denom)
        if allow_zero or f != 0:
            return f


def build_equation_two_sides(rng: random.Random) -> tuple[str, Fraction]:
    """
    ax + b = cx + d
    Все коэффициенты/ответы — конечные десятичные.
    Решение x задаём заранее, потом подгоняем d.
    """
    while True:
        x = rand_dec_fraction(rng, -40, 40, allow_zero=True, prefer_nonint=True)

        a = rand_dec_fraction(rng, -30, 30, allow_zero=False, prefer_nonint=True)
        c = rand_dec_fraction(rng, -30, 30, allow_zero=False, prefer_nonint=True)
        if c == a:
            continue

        b = rand_dec_fraction(rng, -40, 40, allow_zero=True, prefer_nonint=True)

        d = (a - c) * x + b  # гарантируем, что x — решение

        # ограничим "размер" констант, чтобы выглядело школьно
        if abs(d) > 50:
            continue

        eq = f"{fmt_expr(a, b)} = {fmt_expr(c, d)}"
        return eq, x


def build_equation_one_side(rng: random.Random) -> tuple[str, Fraction]:
    """ax + b = c (все десятичные), x конечный десятичный."""
    while True:
        x = rand_dec_fraction(rng, -40, 40, allow_zero=True, prefer_nonint=True)
        a = rand_dec_fraction(rng, -30, 30, allow_zero=False, prefer_nonint=True)
        b = rand_dec_fraction(rng, -40, 40, allow_zero=True, prefer_nonint=True)

        c = a * x + b
        if abs(c) > 60:
            continue

        eq = f"{fmt_expr(a, b)} = {frac_to_decimal_str(c)}"
        return eq, x


# ---------- парсинг ответа ученика ----------

def parse_answer_to_fraction(user_input: str) -> Fraction | None:
    """
    Принимает:
      '3', '-2', 'x=3', 'x = -2', '0.5', '0,5', '3/2'
    Возвращает Fraction или None.
    """
    s = user_input.strip().lower()
    if not s:
        return None

    if "=" in s:
        s = s.split("=", 1)[1].strip()

    s = re.sub(r"^\s*x\s*", "", s).strip()
    s = s.replace(",", ".")
    if not s:
        return None

    try:
        return Fraction(s)  # строка '0.5' -> Fraction(1,2) точно
    except Exception:
        return None


# ---------- Excel лог и статистика ----------

def autosize_columns(ws):
    for col in range(1, ws.max_column + 1):
        max_len = 0
        col_letter = get_column_letter(col)
        for cell in ws[col_letter]:
            if cell.value is None:
                continue
            max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = min(max(10, max_len + 2), 70)


def open_or_create_workbook(path: Path):
    if path.exists():
        wb = load_workbook(path)
    else:
        wb = Workbook()
        wb.active.title = ATTEMPTS_SHEET

    if ATTEMPTS_SHEET not in wb.sheetnames:
        wb.create_sheet(ATTEMPTS_SHEET, 0)
    ws_a = wb[ATTEMPTS_SHEET]

    # header
    if ws_a.max_row == 1 and ws_a.max_column == 1 and ws_a["A1"].value is None:
        ws_a.append([
            "timestamp",
            "session_id",
            "q_in_session",
            "equation",
            "correct_x_decimal",
            "user_input_raw",
            "user_answer_decimal",
            "is_correct",
            "answer_time_sec",
        ])
        ws_a.freeze_panes = "A2"
        autosize_columns(ws_a)

    if STATS_SHEET not in wb.sheetnames:
        wb.create_sheet(STATS_SHEET)
    ws_s = wb[STATS_SHEET]

    return wb, ws_a, ws_s


def compute_stats_from_sheet(ws_attempts, session_id: str):
    total = 0
    correct = 0
    total_time = 0.0

    s_total = 0
    s_correct = 0
    s_total_time = 0.0

    best_streak = 0
    current_streak = 0

    for r in ws_attempts.iter_rows(min_row=2, values_only=True):
        if r[0] is None:
            continue

        total += 1
        is_corr = (str(r[7]) == "1")
        t = float(r[8]) if r[8] is not None else 0.0
        total_time += t

        if is_corr:
            correct += 1
            current_streak += 1
            best_streak = max(best_streak, current_streak)
        else:
            current_streak = 0

        if str(r[1]) == session_id:
            s_total += 1
            s_total_time += t
            if is_corr:
                s_correct += 1

    def pct(a, b):
        return 0.0 if b == 0 else (100.0 * a / b)

    return {
        "overall_total": total,
        "overall_correct": correct,
        "overall_accuracy_pct": round(pct(correct, total), 2),
        "overall_avg_time_sec": round((total_time / total) if total else 0.0, 3),
        "overall_best_streak": best_streak,

        "session_total": s_total,
        "session_correct": s_correct,
        "session_accuracy_pct": round(pct(s_correct, s_total), 2),
        "session_avg_time_sec": round((s_total_time / s_total) if s_total else 0.0, 3),
    }


def write_stats_sheet(ws_stats, stats: dict, session_id: str):
    ws_stats.delete_rows(1, ws_stats.max_row)

    ws_stats["A1"] = "Generated at"
    ws_stats["B1"] = datetime.now().isoformat(timespec="seconds")

    ws_stats["A3"] = "Session ID"
    ws_stats["B3"] = session_id

    ws_stats["A5"] = "OVERALL"
    ws_stats["A6"] = "Total"
    ws_stats["B6"] = stats["overall_total"]
    ws_stats["A7"] = "Correct"
    ws_stats["B7"] = stats["overall_correct"]
    ws_stats["A8"] = "Accuracy, %"
    ws_stats["B8"] = stats["overall_accuracy_pct"]
    ws_stats["A9"] = "Avg answer time, sec"
    ws_stats["B9"] = stats["overall_avg_time_sec"]
    ws_stats["A10"] = "Best correct streak"
    ws_stats["B10"] = stats["overall_best_streak"]

    ws_stats["A12"] = "THIS SESSION"
    ws_stats["A13"] = "Total"
    ws_stats["B13"] = stats["session_total"]
    ws_stats["A14"] = "Correct"
    ws_stats["B14"] = stats["session_correct"]
    ws_stats["A15"] = "Accuracy, %"
    ws_stats["B15"] = stats["session_accuracy_pct"]
    ws_stats["A16"] = "Avg answer time, sec"
    ws_stats["B16"] = stats["session_avg_time_sec"]

    autosize_columns(ws_stats)


# ---------- main ----------

def main():
    parser = argparse.ArgumentParser(description="CLI-тренажёр линейных уравнений (десятичные коэффициенты/ответы).")
    parser.add_argument("--seed", type=int, default=None, help="Seed для рандома (повторяемость).")
    parser.add_argument("--log", type=str, default="trainer.xlsx", help="Excel (.xlsx) для логов и статистики.")
    parser.add_argument("--save-each", type=int, default=1, help="Сохранять файл каждые N задач (по умолчанию 1).")
    args = parser.parse_args()

    rng = random.Random(args.seed)

    log_path = Path(args.log)
    wb, ws_attempts, ws_stats = open_or_create_workbook(log_path)

    session_id = datetime.now().strftime("%Y%m%d-%H%M%S")

    print("Линейные уравнения (бесконечно).")
    print("Коэффициенты и ответы могут быть десятичными (конечными).")
    print("Вводи ответ как: 0.5  или  x=0.5  или  x = -1.25")
    print("Можно и 3/2, но лучше десятичную. Для выхода: exit / q или Ctrl+C / Ctrl+D.\n")

    q = 0
    try:
        while True:
            q += 1

            if rng.random() < 0.6:
                equation, correct_x = build_equation_two_sides(rng)
            else:
                equation, correct_x = build_equation_one_side(rng)

            print(f"[{q}] Реши: {equation}")
            t0 = time.perf_counter()

            raw = input("Твой ответ (x = ...): ").strip()
            if raw.lower() in {"q", "quit", "exit", "выход"}:
                print("\nВыход по команде.")
                break

            ans = parse_answer_to_fraction(raw)
            while ans is None:
                raw = input("Не понял ввод. Пример: x = 0.5 / -1.25. Повтори: ").strip()
                if raw.lower() in {"q", "quit", "exit", "выход"}:
                    raise KeyboardInterrupt
                ans = parse_answer_to_fraction(raw)

            dt = time.perf_counter() - t0
            is_correct = (ans == correct_x)

            correct_str = frac_to_decimal_str(correct_x)
            user_str = frac_to_decimal_str(ans)

            if is_correct:
                print("✅ Верно!\n")
            else:
                print(f"❌ Неверно. Правильно: x = {correct_str}\n")

            ws_attempts.append([
                datetime.now().isoformat(timespec="seconds"),
                session_id,
                q,
                equation,
                correct_str,
                raw,
                user_str,
                1 if is_correct else 0,
                round(dt, 3),
            ])

            if q % max(1, args.save_each) == 0:
                autosize_columns(ws_attempts)
                wb.save(log_path)

    except EOFError:
        print("\nВыход (EOF).")
    except KeyboardInterrupt:
        print("\nОстановлено пользователем.")

    stats = compute_stats_from_sheet(ws_attempts, session_id=session_id)
    write_stats_sheet(ws_stats, stats, session_id=session_id)

    autosize_columns(ws_attempts)
    wb.save(log_path)

    print("\nСтатистика сохранена на листе 'Stats'.")
    print(f"Файл: {log_path.resolve()}")


if __name__ == "__main__":
    main()
