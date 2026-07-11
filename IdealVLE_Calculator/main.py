# imports

import math
from openpyxl.styles import Font, Alignment
from openpyxl import Workbook
import os
from openpyxl.worksheet.table import Table, TableStyleInfo

# Part A functions


def cal_p_sat(a, b, c, t):
    p_sat = math.exp(a - (b / (t + c)))
    return p_sat


def cal_p_t1(x_1, p_sat_1, x_2, p_sat_2):
    p_t = x_1 * p_sat_1 + x_2 * p_sat_2
    return p_t


def cal_y_i(x, p_sat, p_t):
    y_i = (x * p_sat) / p_t
    return y_i


# Part B functions


def cal_p_t2(y_1, p_sat_1, y_2, p_sat_2):
    p_t = 1 / (y_1 / p_sat_1 + y_2 / p_sat_2)
    return p_t


def cal_x(y, p_t, p_sat):
    x_1 = (y * p_t) / p_sat
    return x_1


# Run function part A


def run_a():

    x_1 = float(input("مقدار جزء مولی مایع بنزن را وارد کنید:"))
    x_2 = 1 - x_1

    try:
        t_k_1 = float(input(f"لطفا مقدار دما را به کلوین (k) وارد کنید:"))
        t_c_1 = t_k_1 - 273.15

    except ValueError:
        print("لطفا مقدار دما را به درستی وارد کنید.")

    p_sat_1 = cal_p_sat(13.7819, 2726.81, 217.572, t=t_c_1)
    p_sat_2 = cal_p_sat(13.9854, 3311.19, 202.694, t=t_c_1)

    p_t = cal_p_t1(x_1=x_1, x_2=x_2, p_sat_1=p_sat_1, p_sat_2=p_sat_2)

    y_1 = cal_y_i(x=x_1, p_sat=p_sat_1, p_t=p_t)
    y_2 = cal_y_i(x=x_2, p_sat=p_sat_2, p_t=p_t)

    data = [
        ["Parameter", "Value"],
        ["Benzene liquid Mole Fraction (x1)", round(x_1, 4)],
        ["Nonane liquid Mole Fraction (x2)", round(x_2, 4)],
        ["Total Pressure [kPa]", round(p_t, 4)],
        ["Benzene Vapor Mole Fraction (y1)", round(y_1, 4)],
        ["Nonane Vapor Mole Fraction (y2)", round(y_2, 4)],
    ]

    try:
        wb = Workbook()
        ws = wb.active

        for row in data:
            ws.append(row)

        for row in range(1, ws.max_row + 1):
            cell = ws[f"B{row}"]
            cell.alignment = Alignment(horizontal="left", vertical="center")

        for col in ["A", "B"]:
            ws[f"{col}1"].font = Font(bold=True)
            ws[f"{col}1"].alignment = Alignment(horizontal="center")

        ws.column_dimensions["A"].width = 32.56
        ws.column_dimensions["B"].width = 32.56

        wb.save("IdealVLE_Calculator_A.xlsx")
        print(f"Part A Excel saved to: {os.getcwd()}")
    except:
        print("Error happened: Couldn't save excel.")


# Run functions part B


def run_b():
    y_1 = float(input("مقدار جزء مولی بخار بنزن را وارد کنید:"))
    y_2 = 1 - y_1

    try:
        t_k_2 = float(input(f"لطفا مقدار دما را به کلوین (k) وارد کنید:"))
        t_c_2 = t_k_2 - 273.15
    except ValueError:
        print("لطفا مقدار دما را به درستی وارد کنید.")

    p_sat_1 = cal_p_sat(13.7819, 2726.81, 217.572, t=t_c_2)
    p_sat_2 = cal_p_sat(13.9854, 3311.19, 202.694, t=t_c_2)

    p_t = cal_p_t2(y_1=y_1, p_sat_1=p_sat_1, y_2=y_2, p_sat_2=p_sat_2)

    x_1 = cal_x(y_1, p_t=p_t, p_sat=p_sat_1)
    x_2 = 1 - x_1

    data = [
        ["Parameter", "Value"],
        ["Benzene Vapor Mole Fraction (y1)", round(y_1, 4)],
        ["Nonane Vapor Mole Fraction (y2)", round(y_2, 4)],
        ["Total Pressure [kPa]", round(p_t, 4)],
        ["Benzene Liquid Mole Fraction (x1)", round(x_1, 4)],
        ["Nonane Liquid Mole Fraction (x2)", round(x_2, 4)],
    ]

    try:
        wb = Workbook()
        ws = wb.active

        for row in data:
            ws.append(row)

        for row in range(1, ws.max_row + 1):
            cell = ws[f"B{row}"]
            cell.alignment = Alignment(horizontal="left", vertical="center")

        for col in ["A", "B"]:
            ws[f"{col}1"].font = Font(bold=True)
            ws[f"{col}1"].alignment = Alignment(horizontal="center")

        ws.column_dimensions["A"].width = 32.56
        ws.column_dimensions["B"].width = 32.56

        wb.save("IdealVLE_Calculator_B.xlsx")
        print(f"Part B Excel saved to: {os.getcwd()}")
    except:
        print("Error happened: Couldn't save excel.")


# Run the program

if __name__ == "__main__":
    print("خوش آمدید!")

    run_a()
    run_b()

    print("پایان عملیات!")
