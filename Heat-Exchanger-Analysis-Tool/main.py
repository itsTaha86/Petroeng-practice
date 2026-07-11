# این کد به صورت تابع گرا نوشته شده
# با گرفتن ورودی‌های مورد نیاز، خروجی‌های مدرنظر را تحویل میدهد
# ورودی ها شامل: دبی لوله، دبی پوسته، دمای ورودی لوله، دمای خروجی لوله، دمای ورودی پوسته
# خروجی ها شامل: دمای خروجی پوسته، اختلاف دمای لگاریتمی، ضریب انتقال حرارت کلی
# همچنین میتوان دبی را به صورت واحدهای پراستفاده در صنعت وارد کرد
# از آنجایی که مبدل ما کاملا خلاف جریان نیست باید ضریب تصحیح برای آن در نظر گرفت که با تقریب مناسب محاسبه می‌شود
# در نهایت هم میتوان اطلاعات ورودی و خروجی تا به صورت اکسل تحویل گرفت


# Imports

import math
from openpyxl.styles import Font, Alignment
from openpyxl import Workbook
import os


# Func-0
def flow_rate(fr_type, value):
    """
    Convert flow rate to molar flow rate (kmol/h) for water.
    """

    if fr_type == 3:  # Molar--Unit: kmol/h
        return value
    elif fr_type == 2:  # Volumetric--m^3/h
        return value * 1000 / 18
    elif fr_type == 1:  # Mass--kg/h
        return value / 18


# Func-1
def tube(ndot, c_p, t_in, t_out):
    """
    Calculate Q for tube.
    """
    q = ndot * c_p * (t_in - t_out)
    return q


# Func-2
def shell(ndot, c_p, t_in, q):
    """
    Calculate T_out for shell
    """
    t_out = (q / (ndot * c_p)) + t_in
    return t_out


# Func-3
def delta_t(hot, cold):
    """
    Calculate Delta (Difference)
    """
    return hot - cold


# Func-4
def f_factor(t_h_in, t_h_out, t_c_in, t_c_out):
    """
    Calculate F-factor
    """

    p = (t_c_out - t_c_in) / (t_h_in - t_c_in)
    r = (t_h_in - t_h_out) / (t_c_out - t_c_in)

    if r == 1:
        f = 1.0
    else:
        a = math.sqrt(r**2 + 1) * math.log((1 - p * r) / (1 - p))
        b = (1 - r) * math.log(
            (2 - p * (r + 1 - math.sqrt(r**2 + 1)))
            / (2 - p * (r + 1 + math.sqrt(r**2 + 1)))
        )
        f = a / b

    return f


# Func-5
def cal_lmtd(f_factor, dt1, dt2):
    """
    Calculate LMTD
    """
    if dt1 == dt2:
        lmtd = dt1
    else:
        lmtd = (dt1 - dt2) / math.log(dt1 / dt2)

    return abs(lmtd) * f_factor


# Func-6
def u_value(q, a, lmtd):
    """
    Calculate U
    """
    u = q / (a * lmtd)
    return u


# Func-xl
def getxl():
    pass


# Func-Run
def run():

    data = {}  # ذخیره داده‌ها

    print("سلام، به نرم افزار مبدل گرمایی خوش آمدید")
    try:  # نوع دبی (حجمی، جرمی یا مولی) و سپس مقادیر دبی برای لوله و پوسته گرفته می‌شود
        fr_type_t = int(
            input(
                "نوع دبی لوله را وارد کنید:\n1.دبی جرمی (کیلوگرم بر ساعت)\n2.دبی حجمی (متر مکعب بر ساعت)\n3.دبی مولی (کیلومول بر ساعت)\nعدد مورد نظر را وارد کنید: "
            )
        )

        # تعیین واحد دبی لوله
        if fr_type_t == 1:
            fr_t_unit_fa = "کیلوگرم بر ساعت"
            fr_t_unit_en = "kg/h"
        elif fr_type_t == 2:
            fr_t_unit_fa = "متر مکعب بر ساعت"
            fr_t_unit_en = "m³/h"
        elif fr_type_t == 3:
            fr_t_unit_fa = "کیلومول بر ساعت"
            fr_t_unit_en = "kmol/h"

        fr_value_t = float(
            input(f"لطفا مقدار دبی لوله را بر حسب {fr_t_unit_fa} وارد کنید: ")
        )

        fr_type_s = int(
            input(
                "نوع دبی پوسته را وارد کنید:\n1.دبی جرمی\n2.دبی حجمی\n3.دبی مولی\nعدد مورد نظر را وارد کنید: "
            )
        )

        # تعیین واحد پوسته
        if fr_type_s == 1:
            fr_s_unit_fa = "کیلوگرم بر ساعت"
            fr_s_unit_en = "kg/h"
        elif fr_type_s == 2:
            fr_s_unit_fa = "متر مکعب بر ساعت"
            fr_s_unit_en = "m³/h"
        elif fr_type_s == 3:
            fr_s_unit_fa = "کیلومول بر ساعت"
            fr_s_unit_en = "kmol/h"

        fr_value_s = float(
            input(f"لطفا مقدار دبی پوسته را بر حسب {fr_s_unit_fa} وارد کنید: ")
        )

        data[f"Tube Flow rate ({fr_t_unit_en})"] = f"{fr_value_t}"
        data[f"Shell Flow rate ({fr_s_unit_en})"] = f"{fr_value_s}"

    except ValueError:
        print("لطفا شماره دبی مدنظر را به درستی وارد کنید")

    try:  # مقادیر ورودی شامل: «دمای ورودی و خروجی لوله و دمای ورودی پوسته» گرفته می‌شوند
        t_h_in = float(
            input("مقدار دمای ورودی لوله را بر حسب درجه سانتی‌گراد وارد کنید: ")
        )
        t_h_out = float(
            input("مقدار دمای خروجی لوله را بر حسب درجه سانتی‌گراد وارد کنید: ")
        )
        t_c_in = float(
            input("مقدار دمای ورودی پوسته را بر حسب درجه سانتی‌گراد وارد کنید: ")
        )
    except ValueError:
        print("مقادیر دبی، دمای ورودی و دمای خروجی باید عددی باشند")

    # ذخیره داده‌ها
    data["Tube inlet Temperature (°C)"] = f"{t_h_in}"
    data["Tube outlet Temperature (°C)"] = f"{t_h_out}"
    data["Shell inlet Temperature (°C)"] = f"{t_c_in}"
    data[""] = ""  # Space_holder

    fr_t = flow_rate(fr_type_t, fr_value_t)  # مقدار دبی لوله (kmol/h)
    fr_s = flow_rate(fr_type_s, fr_value_s)  # مقدار دبی پوسته (kmol/h)

    a = 100  # مساحت سطح مقطع مبدل 100 متر مربع در نظر گرفته شده

    q = tube(fr_t, 75.3, t_h_in, t_h_out)  # گرمای تولیدی (kJ/h)

    t_c_out = shell(fr_s, 75.3, t_c_in, q)  # دمای خروجی پوسته (degree of C)

    # از آنجایی که مبدل ما کاملا خلاف جریان نیست باید یک ضریب تصحیح برای اختلاف دمای لگاریتمی در نظر گرفته شود
    f = f_factor(t_h_in, t_h_out, t_c_in, t_c_out)  #  محاسبه ضریب تصحیح

    dt_1 = delta_t(t_h_in, t_c_out)
    dt_2 = delta_t(t_h_out, t_c_in)

    lmtd = cal_lmtd(f, dt_1, dt_2)  # محاسبه اختلاف دمای لگاریتمی

    u = u_value(q, a, lmtd) / 3.6  # محاسبه ضریب انتقال حرارت

    print(
        f"دمای خروجی از پوسته: {t_c_out} °C\nاختلاف دمای لگاریتمی: {lmtd} °C\nضریب انتقال حرارت کلی: {u} W/(m²·K)"
    )

    # ذخیره داده‌ها
    data["Shell outlet Temperature (°C)"] = f"{t_c_out}"
    data["LMTD"] = f"{lmtd}"
    data["U-Value"] = f"{u}"

    wb = Workbook()
    ws = wb.active

    ws["A1"] = "Parameter"
    ws["B1"] = "Value"

    row = 2

    for k, v in data.items():
        ws[f"A{row}"] = k
        ws[f"B{row}"] = v
        row += 1

    for col in ["A", "B"]:
        ws[f"{col}1"].font = Font(bold=True)
        ws[f"{col}1"].alignment = Alignment(horizontal="center")

    ws.column_dimensions["A"].width = 32.56
    ws.column_dimensions["B"].width = 32.56

    wb.save("heat_exchanger_result.xlsx")
    print(f"Excel saved: {os.getcwd()}")


# Run the program
if __name__ == "__main__":
    run()
