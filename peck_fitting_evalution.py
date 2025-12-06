import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from scipy.optimize import curve_fit
import matplotlib

# 设置中文字体，防止绘图乱码
matplotlib.rcParams['font.sans-serif'] = ['SimHei'] 
matplotlib.rcParams['axes.unicode_minus'] = False

class PeckAnalysisApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Peck公式地表沉降反分析程序 v2.0")
        self.root.geometry("1000x850") # 稍微增加高度以容纳新参数

        # 变量存储
        self.file_path = tk.StringVar()
        self.df_data = None
        self.calc_results = {}  # 存储计算结果用于导出

        # UI 初始化
        self.create_widgets()

    def create_widgets(self):
        # === 1. Excel 导入区域 ===
        frame_import = tk.LabelFrame(self.root, text="1. 数据导入", padx=10, pady=10)
        frame_import.pack(fill="x", padx=10, pady=5)

        tk.Label(frame_import, text="Excel文件路径:").pack(side="left")
        tk.Entry(frame_import, textvariable=self.file_path, width=50).pack(side="left", padx=5)
        tk.Button(frame_import, text="选择文件", command=self.select_file).pack(side="left", padx=5)
        tk.Button(frame_import, text="加载数据并绘图", command=self.load_and_plot_raw, bg="#dddddd").pack(side="left", padx=5)

        # === 2. 参数输入区域 ===
        frame_input = tk.LabelFrame(self.root, text="2. 参数输入", padx=10, pady=10)
        frame_input.pack(fill="x", padx=10, pady=5)

        # 布局 Grid
        tk.Label(frame_input, text="项目名称:").grid(row=0, column=0, sticky="e")
        self.entry_name = tk.Entry(frame_input, width=20)
        self.entry_name.grid(row=0, column=1, padx=5, pady=5)

        tk.Label(frame_input, text="隧道埋深 z0 (m):").grid(row=0, column=2, sticky="e")
        self.entry_z0 = tk.Entry(frame_input, width=10)
        self.entry_z0.grid(row=0, column=3, padx=5, pady=5)

        tk.Label(frame_input, text="隧道半径 R (m):").grid(row=0, column=4, sticky="e")
        self.entry_R = tk.Entry(frame_input, width=10)
        self.entry_R.grid(row=0, column=5, padx=5, pady=5)

        tk.Button(frame_input, text="执行拟合分析", command=self.perform_analysis, bg="lightblue", width=20).grid(row=0, column=6, padx=20)

        # === 3. 参数输出结果区域 (新增拟合优度) ===
        frame_output = tk.LabelFrame(self.root, text="3. 参数输出结果", padx=10, pady=10)
        frame_output.pack(fill="x", padx=10, pady=5)

        # 定义输出变量
        self.var_vl = tk.StringVar(value="-")
        self.var_i = tk.StringVar(value="-")
        self.var_smax = tk.StringVar(value="-")
        self.var_K = tk.StringVar(value="-")
        # 新增变量
        self.var_r2 = tk.StringVar(value="-")
        self.var_rmse = tk.StringVar(value="-")

        # 第一行结果: vl, i
        tk.Label(frame_output, text="地层损失率 vl (%):", font=("Arial", 10, "bold")).grid(row=0, column=0, sticky="e", pady=5)
        tk.Label(frame_output, textvariable=self.var_vl, fg="blue").grid(row=0, column=1, padx=10, sticky="w")

        tk.Label(frame_output, text="沉降槽宽度 i (m):", font=("Arial", 10, "bold")).grid(row=0, column=2, sticky="e")
        tk.Label(frame_output, textvariable=self.var_i, fg="blue").grid(row=0, column=3, padx=10, sticky="w")

        # 第二行结果: S_max, K
        tk.Label(frame_output, text="地表最大沉降 S_max (mm):", font=("Arial", 10, "bold")).grid(row=1, column=0, sticky="e", pady=5)
        tk.Label(frame_output, textvariable=self.var_smax, fg="red").grid(row=1, column=1, padx=10, sticky="w")

        tk.Label(frame_output, text="沉降槽宽度系数 K:", font=("Arial", 10, "bold")).grid(row=1, column=2, sticky="e")
        tk.Label(frame_output, textvariable=self.var_K, fg="blue").grid(row=1, column=3, padx=10, sticky="w")

        # 第三行结果: 拟合优度 (新增)
        tk.Label(frame_output, text="拟合优度 R²:", font=("Arial", 10, "bold")).grid(row=2, column=0, sticky="e", pady=5)
        tk.Label(frame_output, textvariable=self.var_r2, fg="green").grid(row=2, column=1, padx=10, sticky="w")

        tk.Label(frame_output, text="均方根误差 RMSE:", font=("Arial", 10, "bold")).grid(row=2, column=2, sticky="e")
        tk.Label(frame_output, textvariable=self.var_rmse, fg="green").grid(row=2, column=3, padx=10, sticky="w")

        # 导出按钮 (跨3行)
        tk.Button(frame_output, text="导出分析结果", command=self.export_data, bg="lightgreen", height=4).grid(row=0, column=4, rowspan=3, padx=30)

        # === 4. 绘图区域 ===
        frame_plot = tk.Frame(self.root)
        frame_plot.pack(fill="both", expand=True, padx=10, pady=5)

        self.figure, self.ax = plt.subplots(figsize=(8, 5))
        self.canvas = FigureCanvasTkAgg(self.figure, master=frame_plot)
        self.canvas.get_tk_widget().pack(fill="both", expand=True)

    def select_file(self):
        filename = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if filename:
            self.file_path.set(filename)

    def load_and_plot_raw(self):
        path = self.file_path.get()
        if not path:
            messagebox.showerror("错误", "请先选择Excel文件")
            return
        
        try:
            self.df_data = pd.read_excel(path)
            if self.df_data.shape[1] < 2:
                messagebox.showerror("错误", "Excel数据格式不正确，至少需要两列数据(x, S(x))")
                return
            
            x_data = self.df_data.iloc[:, 0].values
            y_data = self.df_data.iloc[:, 1].values

            self.ax.clear()
            self.ax.scatter(x_data, y_data, color='black', label='实测数据', s=15, alpha=0.6)
            self.ax.set_title("地表沉降监测数据")
            self.ax.set_xlabel("距离 x (m)")
            self.ax.set_ylabel("沉降 S(x) (mm)")
            self.ax.grid(True, linestyle='--', alpha=0.5)
            self.ax.legend()
            self.canvas.draw()

        except Exception as e:
            messagebox.showerror("读取错误", f"无法读取文件: {str(e)}")

    def perform_analysis(self):
        if self.df_data is None:
            messagebox.showwarning("提示", "请先加载数据")
            return

        # 1. 获取用户输入
        try:
            R_val = float(self.entry_R.get())
            z0_val = float(self.entry_z0.get())
        except ValueError:
            messagebox.showerror("输入错误", "隧道埋深和半径必须为数字")
            return

        # 2. 准备数据
        x_data = self.df_data.iloc[:, 0].values
        y_data = self.df_data.iloc[:, 1].values
        
        # 3. 定义Peck公式
        # S(x) = -10 * pi * R^2 * v_l / (sqrt(2*pi) * i) * exp(-x^2 / (2*i^2))
        def peck_formula(x, v_l, i):
            term1 = -10 * np.pi * (R_val**2) * v_l
            term2 = np.sqrt(2 * np.pi) * i
            term3 = np.exp(-(x**2) / (2 * i**2))
            return (term1 / term2) * term3

        # 4. 执行拟合
        try:
            popt, pcov = curve_fit(peck_formula, x_data, y_data, p0=[1.0, 5.0], maxfev=5000)
            fit_vl = popt[0]
            fit_i = popt[1]

            # 5. 计算衍生参数 (S_max, K)
            val_smax = (10 * np.pi * (R_val**2) * fit_vl) / (np.sqrt(2 * np.pi) * fit_i)
            val_K = fit_i / z0_val

            # === 6. 计算拟合优度 (新增功能) ===
            y_pred = peck_formula(x_data, fit_vl, fit_i) # 预测值
            
            # 计算 R squared
            residuals = y_data - y_pred
            ss_res = np.sum(residuals**2) # 残差平方和
            ss_tot = np.sum((y_data - np.mean(y_data))**2) # 总离差平方和
            r_squared = 1 - (ss_res / ss_tot)

            # 计算 RMSE (Root Mean Square Error)
            rmse = np.sqrt(np.mean(residuals**2))

            # 7. 更新界面显示
            self.var_vl.set(f"{fit_vl:.4f}")
            self.var_i.set(f"{fit_i:.4f}")
            self.var_smax.set(f"{val_smax:.4f}")
            self.var_K.set(f"{val_K:.4f}")
            # 更新拟合优度显示
            self.var_r2.set(f"{r_squared:.4f}")
            self.var_rmse.set(f"{rmse:.4f}")

            # 保存结果到内存
            self.calc_results = {
                "Project": self.entry_name.get(),
                "z0 (m)": z0_val,
                "R (m)": R_val,
                "vl (%)": fit_vl,
                "i (m)": fit_i,
                "S_max (mm)": val_smax,
                "K": val_K,
                "R_squared": r_squared, # 新增
                "RMSE": rmse            # 新增
            }

            # 8. 更新绘图
            self.ax.clear()
            self.ax.scatter(x_data, y_data, color='black', label='实测数据', s=15, alpha=0.6)
            
            # 拟合线
            x_smooth = np.linspace(min(x_data), max(x_data), 500)
            y_smooth = peck_formula(x_smooth, fit_vl, fit_i)
            
            # 在图例中也显示 R2
            label_str = f'Peck拟合 ($R^2$={r_squared:.3f})'
            self.ax.plot(x_smooth, y_smooth, color='red', linewidth=2, label=label_str)
            
            self.ax.set_title("Peck公式拟合分析结果")
            self.ax.set_xlabel("横向距离 x (m)")
            self.ax.set_ylabel("沉降量 S(x)")
            self.ax.legend()
            self.ax.grid(True, linestyle='--', alpha=0.5)
            self.canvas.draw()

        except Exception as e:
            messagebox.showerror("拟合失败", f"拟合过程出错: {str(e)}")

    def export_data(self):
        if not self.calc_results:
            messagebox.showwarning("提示", "没有可导出的结果，请先执行分析。")
            return

        save_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")])
        if not save_path:
            return

        try:
            # 更新导出字典，加入拟合评价指标
            output_dict = {
                "参数项目": [
                    "项目名称", "隧道埋深 z0 (m)", "隧道半径 R (m)", 
                    "地层损失率 vl (%)", "沉降槽宽度 i (m)", 
                    "地表最大沉降 S_max (mm)", "沉降槽宽度系数 K",
                    "拟合优度 R^2", "均方根误差 RMSE" # 新增列名
                ],
                "数值": [
                    self.calc_results["Project"],
                    self.calc_results["z0 (m)"],
                    self.calc_results["R (m)"],
                    self.calc_results["vl (%)"],
                    self.calc_results["i (m)"],
                    self.calc_results["S_max (mm)"],
                    self.calc_results["K"],
                    self.calc_results["R_squared"], # 新增数值
                    self.calc_results["RMSE"]       # 新增数值
                ]
            }
            
            df_out = pd.DataFrame(output_dict)
            
            with pd.ExcelWriter(save_path) as writer:
                df_out.to_excel(writer, sheet_name="分析结果", index=False)
            
            messagebox.showinfo("成功", "数据已成功导出！")

        except Exception as e:
            messagebox.showerror("导出错误", f"导出文件失败: {str(e)}")

if __name__ == "__main__":
    root = tk.Tk()
    app = PeckAnalysisApp(root)
    root.mainloop()