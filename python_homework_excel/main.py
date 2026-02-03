from openpyxl import load_workbook, Workbook


# ---------- ЗАДАНИЕ 1. Калькулятор деления ----------

def run_calculator():
    try:
        a = float(input("Введите a: "))
        b = float(input("Введите b: "))
        print("Результат:", a / b)

    except ValueError:
        print("Ошибка: введено не число")

    except ZeroDivisionError:
        print("Ошибка: деление на ноль")

    finally:
        print("Завершено")


# ---------- ЗАДАНИЕ 2. Товары ----------

class Product:
    def __init__(self, title, price, quantity):
        self.title = title
        self.price = price
        self.quantity = quantity

    def total(self):
        return self.price * self.quantity


def make_products_report():
    wb = load_workbook("products.xlsx")
    ws = wb.active

    report_wb = Workbook()
    report_ws = report_wb.active
    report_ws.append(["Title", "LineTotal"])

    total_sum = 0

    for row in ws.iter_rows(min_row=2, values_only=True):
        _, title, price, quantity = row

        try:
            price = float(price)
            quantity = int(quantity)

            product = Product(title, price, quantity)
            line_total = product.total()

            report_ws.append([title, line_total])
            total_sum += line_total

        except (ValueError, TypeError):
            continue

    report_ws.append(["TOTAL", total_sum])
    report_wb.save("products_report.xlsx")


# ---------- ЗАДАНИЕ 3. Студенты ----------

class Student:
    def __init__(self, name):
        self.name = name
        self.scores = []

    def add_score(self, score):
        self.scores.append(score)

    def avg(self):
        return sum(self.scores) / len(self.scores)


def make_students_report():
    wb = load_workbook("students2.xlsx")
    ws = wb.active

    report_wb = Workbook()
    report_ws = report_wb.active
    report_ws.append(["Name", "Avg"])

    for row in ws.iter_rows(min_row=2, values_only=True):
        _, name, s1, s2, s3 = row
        student = Student(name)

        try:
            for s in (s1, s2, s3):
                student.add_score(float(s))

            report_ws.append([name, student.avg()])

        except (ValueError, TypeError, ZeroDivisionError):
            continue

    report_wb.save("report_students.xlsx")


# ---------- ЗАПУСК ----------

if __name__ == "__main__":
    run_calculator()
    make_products_report()
    make_students_report()
