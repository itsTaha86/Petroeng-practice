# هدف از این پروژه مدیریت مته های حفاری و مقایسه آنها از نظر کارکرد و بهره می باشد #
# برخی مقادیر داخل این پروژه وابسته به مکان حفاری هستند که در این پروژه به صورت تقریبی در نظر گرفته شده #
# مقایسه و بهره وری کمی مته ها در یک مکان ثابت انجام می شود و ممکن است در مکان های مختلف این مقادیر متفاوت باشند #
# اما مقایسه کیفی تقریبا در شرایط ایده‌آل درست است #
# برای افزایش کیفیت کد و عدم برخورد با مشکلات نوشتاری، متن ها به انگلیسی نوشته شده است #

# | برای تمیز بودن کد توضیحات لازم در ابتدا نوشته می‌شود | #
# مطابق منوی ساخته شده ابتدا منو به کاربر نمایش داده می‌شود و با وارد کردن عدد می‌توان بین قابلیت‌ها انتخاب کرد #
# قابلیت اول: اضافه کردن مته
# از کاربر مقادیر دور چرخش مته، قطر حفاری و عمق مدنظر حفاری گرفته می‌شود، شیئ مته ساخته شده و اطلاعات وارد متغیر دیتا می‌شود #
# این اطلاعات شامل تمامی ورودی‌ها و همینطور نرخ حفاری و مدت زمان حفاری می‌باشد که به صورت دیکشنری داخل یک لیست ذخیره می‌شوند #
# #
# قابلیت دوم: گرفتن خروجی اکسل #
# با انتخاب این گزینه یک فایل اکسل در محل برنامه ذخیره می‌شود #
# این فایل برای هر مته یک صفحه دارد که اطلاعات مربوط به حفاری با آن مته داخل صفحه نوشته شده #
# ارور هندلینگ هم در تابع ساختن فایل اکسل رعایت شده و در صورت بروز ارور برنامه کرش نکرده و ارور را می‌نویسد #
# در نهایت هم محل ذخیره فایل اکسل را می‌نویسد #
# #
# قابلیت سوم: گرفتن نمودار #
# با انتخاب این گزینه یک نمودار از مدت زمان حفاری با هر یک از مته ها نمایش داده می‌شود #

# #
# گزینه چهارم: خروج #
# برنامه طوری طراحی شده که به صورت بی نهایت پس از انجام هر کار به مکان اولیه بازگشته و از کاربر می‌خواهد که گزینه‌ای انتخاب کند #
# بنابراین گزینه‌ای برای خروج از برنامه و ریست شدن آن در نظر گرفته شده که با انتخاب آن این اتفاق رقم میخورد #
# لازم به ذکر مجدد است که با خروج از برنامه دیتای برنامه نیز پاکسازی می‌شود #


# imports
from openpyxl.styles import Font, Alignment
from openpyxl import Workbook
import os
import matplotlib.pyplot as plt

# global variables
DATA = []


# Bit class
class Bit:

    # constant variables
    w = 24000  # N
    w_0 = 7000  # N
    k = 0.38
    s = 680000  # N

    def __init__(self, diameter, rpm, height):
        """
        diameter: Bit's diameter [m]
        rpm: RPM [rev/min]
        height: Drilling Depth [m]
        """

        self.d = diameter
        self.n = rpm
        self.h = height
        self.r = self.cal_r()
        self.t = self.cal_t()

    # calculate Rate of Penetration
    def cal_r(self):
        w_db = Bit.w / self.d
        w_db0 = Bit.w_0 / self.d
        r = (((self.k) / (self.s**2)) * (w_db - w_db0) ** 2) * self.n
        return r

    # calculate Penetration time
    def cal_t(self):
        t = self.h / self.r
        return t


# add a new bit function
def add_bit():
    try:
        rpm = int(input("Enter bit's RPM: "))
        diameter = float(input("Enter drilling diameter: "))
        height = float(input("Enter drilling depth: "))
    except Exception as e:
        print(f"Error: {e}")
    bit = Bit(diameter=diameter, rpm=rpm, height=height)
    global DATA
    DATA.append(
        {
            "Parameter": "Value",
            "RPM": round(rpm, 0),
            "Depth [m]": round(height, 1),
            "Penetreation Diameter [m]": round(diameter, 2),
            "Needed Time [Hour]": round(bit.t / 60, 0),
            "Rate of Penetration [m/hour]": round(bit.r, 1),
        }
    )


# excel export function
def xl():
    try:
        wb = Workbook()
        wb.remove(wb.active)

        for i, bit in enumerate(DATA, start=1):

            ws = wb.create_sheet(f"Bit_{i}")

            for row, (key, value) in enumerate(bit.items(), start=1):
                ws.cell(row=row, column=1, value=key)
                ws.cell(row=row, column=2, value=value)

            for row in range(1, ws.max_row + 1):
                cell = ws[f"B{row}"]
                cell.alignment = Alignment(horizontal="left", vertical="center")

            for col in ["A", "B"]:
                ws[f"{col}1"].font = Font(bold=True)
                ws[f"{col}1"].alignment = Alignment(horizontal="center")

            ws.column_dimensions["A"].width = 32.56
            ws.column_dimensions["B"].width = 32.56

        wb.save("Bits_Calculator.xlsx")
        print(f"Part B Excel saved to: {os.getcwd()}")
    except Exception as e:
        print(e)
        print("Error happened: Couldn't save excel.")


# chart function (with matplotlib)
def chart():
    names = [f"Bit {i+1}" for i in range(len(DATA))]
    time = [d["Needed Time [Hour]"] for d in DATA]

    plt.barh(names, time)
    plt.xlabel("Needed Time (Hour)")
    plt.title("Drilling Time Comparison")

    plt.show()


# main program run & menu
def run():
    while True:
        print("| --------------------------")
        print("| what do you need?")
        print("| --------------------------")
        print("| 1- Add a new Bit\n| 2- Excel export\n| 3- See chart\n| 4- Exit")
        print("| --------------------------")
        try:
            entry = int(input("| Enter number: "))
            print("| --------------------------")
        except ValueError:
            print("| Please enter a valid number.")

        if entry == 1:
            add_bit()
        elif entry == 2:
            xl()
        elif entry == 3:
            chart()
        elif entry == 4:
            print("| Goodbye!")
            print("| --------------------------")
            break


# run
if __name__ == "__main__":
    run()
