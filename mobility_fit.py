"""
通过线性化拟合流度与孔隙度、含水饱和度关系的简单工具。

模型形式：
    Mobility = a * (porosity ** n) / (water_saturation ** m)

其中 a、m、n 通过最小二乘在对数空间拟合得到。
运行脚本将使用示例数据演示拟合结果。
"""
from __future__ import annotations

import argparse
import math
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, List, Tuple


@dataclass
class MobilityFitResult:
    """存储拟合得到的参数。"""

    coefficient: float
    exponent_porosity: float
    exponent_saturation: float
    rmse: float


def _to_list(array: Iterable[float], name: str) -> List[float]:
    values = [float(v) for v in array]
    if not values:
        raise ValueError(f"{name} 为空，无法进行拟合")
    if any(v <= 0 for v in values):
        raise ValueError(f"{name} 中存在非正值，无法计算对数")
    return values


def _solve_3x3(matrix: List[List[float]], vector: List[float]) -> Tuple[float, float, float]:
    """使用高斯消元解 3x3 线性方程组。"""

    # 拷贝数据，避免修改输入
    a = [row[:] for row in matrix]
    b = vector[:]

    for col in range(3):
        # 选取主元
        pivot_row = max(range(col, 3), key=lambda r: abs(a[r][col]))
        if abs(a[pivot_row][col]) < 1e-12:
            raise ValueError("设计矩阵不可逆，无法求解")
        if pivot_row != col:
            a[col], a[pivot_row] = a[pivot_row], a[col]
            b[col], b[pivot_row] = b[pivot_row], b[col]

        pivot = a[col][col]
        # 归一化主元行
        for j in range(col, 3):
            a[col][j] /= pivot
        b[col] /= pivot

        # 消元
        for r in range(3):
            if r == col:
                continue
            factor = a[r][col]
            for j in range(col, 3):
                a[r][j] -= factor * a[col][j]
            b[r] -= factor * b[col]

    return b[0], b[1], b[2]


def fit_mobility(
    water_saturation: Iterable[float],
    porosity: Iterable[float],
    mobility: Iterable[float],
) -> MobilityFitResult:
    """拟合 Mobility = a * porosity^n / water_saturation^m 模型。

    参数
    ----
    water_saturation, porosity, mobility: Iterable[float]
        含水饱和度、孔隙度、流度序列。长度必须一致，且均为正值。

    返回
    ----
    MobilityFitResult
        拟合出的 a、n、m 以及对数空间的 RMSE。
    """

    sw = _to_list(water_saturation, "water_saturation")
    phi = _to_list(porosity, "porosity")
    mu = _to_list(mobility, "mobility")

    if not (len(sw) == len(phi) == len(mu)):
        raise ValueError("water_saturation、porosity 与 mobility 的长度必须一致")

    x1 = [math.log(p) for p in phi]
    x2 = [-math.log(s) for s in sw]
    y = [math.log(m) for m in mu]

    # 构造正规方程的矩阵和向量
    s11 = sum(v * v for v in x1)
    s12 = sum(a * b for a, b in zip(x1, x2))
    s13 = sum(x1)
    s22 = sum(v * v for v in x2)
    s23 = sum(x2)
    s33 = float(len(x1))

    b1 = sum(a * b for a, b in zip(x1, y))
    b2 = sum(a * b for a, b in zip(x2, y))
    b3 = sum(y)

    matrix = [
        [s11, s12, s13],
        [s12, s22, s23],
        [s13, s23, s33],
    ]
    vector = [b1, b2, b3]

    n, m, ln_a = _solve_3x3(matrix, vector)

    predicted = [n * a + m * b + ln_a for a, b in zip(x1, x2)]
    rmse = math.sqrt(sum((p - t) ** 2 for p, t in zip(predicted, y)) / len(y))

    return MobilityFitResult(
        coefficient=math.exp(ln_a),
        exponent_porosity=n,
        exponent_saturation=m,
        rmse=rmse,
    )


def predict_mobility(
    water_saturation: Iterable[float],
    porosity: Iterable[float],
    result: MobilityFitResult,
) -> List[float]:
    """使用拟合结果计算流度。"""

    sw = _to_list(water_saturation, "water_saturation")
    phi = _to_list(porosity, "porosity")
    if len(sw) != len(phi):
        raise ValueError("water_saturation 与 porosity 的长度必须一致")

    return [
        result.coefficient
        * (p ** result.exponent_porosity)
        / (s ** result.exponent_saturation)
        for p, s in zip(phi, sw)
    ]


def _column_index(column: str | int, name: str) -> int:
    """将列字母或 1-based 列号转换为 0-based 索引。"""

    if isinstance(column, int):
        if column < 1:
            raise ValueError(f"{name} 列号需要从 1 开始")
        return column - 1

    column = column.strip().upper()
    if not column.isalpha():
        raise ValueError(f"{name} 列需要是字母或数字")

    index = 0
    for char in column:
        index = index * 26 + (ord(char) - ord("A") + 1)
    return index - 1


def load_mobility_data_from_excel(
    path: Path | str,
    sheet: str | int | None = None,
    mobility_col: str | int = "C",
    porosity_col: str | int = "J",
    saturation_col: str | int = "N",
) -> Tuple[List[float], List[float], List[float]]:
    """从 Excel 文件读取含水饱和度、孔隙度和流度数据。

    参数
    ----
    path: Path | str
        Excel 文件路径。
    sheet: str | int | None
        读取的工作表名称或索引，默认为活动表。
    mobility_col, porosity_col, saturation_col: str | int
        列位置，可使用 Excel 字母或从 1 开始的列号。

    返回
    ----
    Tuple[List[float], List[float], List[float]]
        water_saturation, porosity, mobility 三列数据。
    """

    from openpyxl import load_workbook

    workbook = load_workbook(Path(path), data_only=True)
    if sheet is None:
        worksheet = workbook.active
    elif isinstance(sheet, int):
        worksheet = workbook.worksheets[sheet]
    else:
        worksheet = workbook[sheet]

    mobility_index = _column_index(mobility_col, "mobility")
    porosity_index = _column_index(porosity_col, "porosity")
    saturation_index = _column_index(saturation_col, "water_saturation")

    mobility_values: List[float] = []
    porosity_values: List[float] = []
    saturation_values: List[float] = []

    for row in worksheet.iter_rows():
        try:
            mobility_cell = row[mobility_index]
            porosity_cell = row[porosity_index]
            saturation_cell = row[saturation_index]
        except IndexError:
            continue

        if mobility_cell.value is None or porosity_cell.value is None or saturation_cell.value is None:
            continue

        try:
            mobility_values.append(float(mobility_cell.value))
            porosity_values.append(float(porosity_cell.value))
            saturation_values.append(float(saturation_cell.value))
        except (TypeError, ValueError):
            continue

    return saturation_values, porosity_values, mobility_values


def launch_gui():
    """使用 Tkinter 创建可视化表单选择 Excel 与列号并执行拟合。"""

    import tkinter as tk
    from tkinter import filedialog, messagebox

    root = tk.Tk()
    root.title("流度拟合工具")

    tk.Label(root, text="Excel 路径:").grid(row=0, column=0, sticky="e", padx=5, pady=5)
    path_var = tk.StringVar()
    path_entry = tk.Entry(root, textvariable=path_var, width=40)
    path_entry.grid(row=0, column=1, padx=5, pady=5)

    def choose_file():
        filename = filedialog.askopenfilename(filetypes=[("Excel 文件", "*.xlsx *.xlsm"), ("所有文件", "*.*")])
        if filename:
            path_var.set(filename)

    tk.Button(root, text="选择...", command=choose_file).grid(row=0, column=2, padx=5, pady=5)

    tk.Label(root, text="工作表(名称或序号，可留空):").grid(row=1, column=0, sticky="e", padx=5, pady=5)
    sheet_var = tk.StringVar()
    tk.Entry(root, textvariable=sheet_var, width=20).grid(row=1, column=1, padx=5, pady=5, sticky="w")

    tk.Label(root, text="流度列 (如 C 或 3):").grid(row=2, column=0, sticky="e", padx=5, pady=5)
    mobility_col_var = tk.StringVar(value="C")
    tk.Entry(root, textvariable=mobility_col_var, width=10).grid(row=2, column=1, padx=5, pady=5, sticky="w")

    tk.Label(root, text="孔隙度列 (如 J 或 10):").grid(row=3, column=0, sticky="e", padx=5, pady=5)
    porosity_col_var = tk.StringVar(value="J")
    tk.Entry(root, textvariable=porosity_col_var, width=10).grid(row=3, column=1, padx=5, pady=5, sticky="w")

    tk.Label(root, text="含水饱和度列 (如 N 或 14):").grid(row=4, column=0, sticky="e", padx=5, pady=5)
    saturation_col_var = tk.StringVar(value="N")
    tk.Entry(root, textvariable=saturation_col_var, width=10).grid(row=4, column=1, padx=5, pady=5, sticky="w")

    result_box = tk.Text(root, height=12, width=60, state="disabled")
    result_box.grid(row=6, column=0, columnspan=3, padx=5, pady=10)

    def show_result(text: str):
        result_box.configure(state="normal")
        result_box.delete("1.0", tk.END)
        result_box.insert(tk.END, text)
        result_box.configure(state="disabled")

    def do_fit():
        if not path_var.get():
            messagebox.showerror("缺少文件", "请先选择 Excel 文件")
            return

        sheet_arg: str | int | None
        sheet_value = sheet_var.get().strip()
        if not sheet_value:
            sheet_arg = None
        else:
            try:
                sheet_arg = int(sheet_value)
            except ValueError:
                sheet_arg = sheet_value

        try:
            sw_data, phi_data, mobility_data = load_mobility_data_from_excel(
                path_var.get(),
                sheet=sheet_arg,
                mobility_col=mobility_col_var.get() or "C",
                porosity_col=porosity_col_var.get() or "J",
                saturation_col=saturation_col_var.get() or "N",
            )
        except Exception as exc:  # noqa: BLE001 - 提示界面错误信息
            messagebox.showerror("读取失败", str(exc))
            return

        if not mobility_data:
            messagebox.showwarning("无有效数据", "未读取到有效的流度数据，请检查列选择是否正确")
            return

        try:
            fit_result = fit_mobility(sw_data, phi_data, mobility_data)
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("拟合失败", str(exc))
            return

        predicted = predict_mobility(sw_data, phi_data, fit_result)
        lines = ["拟合结果:"]
        lines.append(f"  系数 a: {fit_result.coefficient:.4f}")
        lines.append(f"  孔隙度指数 n: {fit_result.exponent_porosity:.4f}")
        lines.append(f"  含水饱和度指数 m: {fit_result.exponent_saturation:.4f}")
        lines.append(f"  对数空间 RMSE: {fit_result.rmse:.4e}\n")
        lines.append("预测值:")
        for i, value in enumerate(predicted, start=1):
            lines.append(f"  点位 {i}: {value:.2f}")

        show_result("\n".join(lines))

    tk.Button(root, text="开始拟合", command=do_fit).grid(row=5, column=0, columnspan=3, pady=5)

    root.mainloop()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="拟合流度与孔隙度、含水饱和度的关系")
    parser.add_argument(
        "--excel",
        type=str,
        help="包含流度(C列)、孔隙度(J列)、含水饱和度(N列)的 Excel 文件路径",
    )
    parser.add_argument(
        "--sheet",
        type=str,
        help="工作表名称或索引（从 0 开始），不指定则使用活动表",
    )
    parser.add_argument(
        "--mobility-col",
        type=str,
        default="C",
        help="流度所在列，支持字母或从 1 开始的列号，默认 C",
    )
    parser.add_argument(
        "--porosity-col",
        type=str,
        default="J",
        help="孔隙度所在列，支持字母或从 1 开始的列号，默认 J",
    )
    parser.add_argument(
        "--saturation-col",
        type=str,
        default="N",
        help="含水饱和度所在列，支持字母或从 1 开始的列号，默认 N",
    )
    parser.add_argument(
        "--gui",
        action="store_true",
        help="打开图形化界面，选择 Excel 路径和列号后再拟合",
    )

    args = parser.parse_args()

    if args.gui:
        launch_gui()
        raise SystemExit(0)

    if args.excel:
        sheet_arg: str | int | None
        if args.sheet is None:
            sheet_arg = None
        else:
            try:
                sheet_arg = int(args.sheet)
            except ValueError:
                sheet_arg = args.sheet

        sw_data, phi_data, mobility_data = load_mobility_data_from_excel(
            args.excel,
            sheet_arg,
            mobility_col=args.mobility_col,
            porosity_col=args.porosity_col,
            saturation_col=args.saturation_col,
        )
        if not mobility_data:
            raise ValueError("未在 Excel 文件中读取到有效的流度数据")
    else:
        # 示例数据：可以替换为实验数据
        sw_data = [0.2, 0.25, 0.3, 0.35, 0.4, 0.45]
        phi_data = [0.18, 0.2, 0.22, 0.21, 0.19, 0.23]
        mobility_data = [45.0, 34.5, 28.0, 23.8, 20.7, 18.6]

    fit_result = fit_mobility(sw_data, phi_data, mobility_data)
    print("拟合结果：")
    print(f"  系数 a: {fit_result.coefficient:.4f}")
    print(f"  孔隙度指数 n: {fit_result.exponent_porosity:.4f}")
    print(f"  含水饱和度指数 m: {fit_result.exponent_saturation:.4f}")
    print(f"  对数空间 RMSE: {fit_result.rmse:.4e}")

    predicted = predict_mobility(sw_data, phi_data, fit_result)
    print("\n预测值:")
    for i, value in enumerate(predicted, start=1):
        print(f"  点位 {i}: {value:.2f}")
