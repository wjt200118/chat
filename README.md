# 流度拟合示例

该仓库包含一个简单的 Python 脚本，用于根据含水饱和度和孔隙度拟合流度模型：

\[
\text{Mobility} = a \cdot \frac{\phi^n}{S_w^m}
\]

脚本 `mobility_fit.py` 会在对数空间通过最小二乘法求解系数 \(a\)、指数 \(n\)、\(m\)，并给出拟合误差。默认会使用示例数据进行演示，用户可以替换成自己的实验数据，或直接读取 Excel 文件（默认：流度在 C 列、孔隙度在 J 列、含水饱和度在 N 列，列号可自定义）。

## 使用方式
1. 准备含水饱和度 (`water_saturation`)、孔隙度 (`porosity`)、流度 (`mobility`) 数据，长度一致且为正数。
2. 在代码中调用 `fit_mobility` 获取拟合结果，再用 `predict_mobility` 计算预测流度。
3. 直接运行脚本查看示例拟合：
   ```bash
   python mobility_fit.py
   ```
4. 如需从 Excel 文件读取数据（需要安装 `openpyxl`）：
   ```bash
   python mobility_fit.py \
     --excel data.xlsx \
     --sheet Sheet1 \
     --mobility-col C \
     --porosity-col J \
     --saturation-col N
   ```
   列参数支持 Excel 列字母或从 1 开始的列号。
5. 如果希望通过界面选择 Excel 文件与列号，可使用图形化模式：
   ```bash
   python mobility_fit.py --gui
   ```
   打开后在输入框中选择文件、设置各列编号，再点击“开始拟合”即可查看结果。
