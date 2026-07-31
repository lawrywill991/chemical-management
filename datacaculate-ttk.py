import tkinter as tk
from tkinter import ttk
from tkinter import filedialog
from tkinter import messagebox as msg
import pandas as pd
import tksheet
import numpy as np
import functions as func
import traceback
import sqlite3

# 這個import sys 與print是為了忘記切虛擬環境時檢查用的。
import sys

print(f"目前使用的路徑: {sys.executable}")
# print(dir(tk))

pd.set_option("display.max_columns", None)


# ----這兩個裝飾器外掛先放著，之後有要安裝裝飾器(省打self或從另一個python檔調function)可以用
# 安裝裝飾器方法:在有變數要傳遞進來的函式前面一行加上@auto_self_for_func就安裝外掛完成了。(可以少寫很多self)
# 別忘記如果你有寫好的function在別的py檔裡面，安裝裝飾器的地方記得寫對參數-------------
def auto_self_for_func(func):  # 把函數自動變成self.df的裝飾器  # , *args, **kwargs):
    def wrapper(self):
        return func(self, self.df)  # , *args, **kwargs)

    return wrapper


def save_to_self(func):  ## 執行函數，並把結果存回 self.df的裝飾器
    def wrapper(self, *args, **kwargs):

        result = func(self, *args, **kwargs)
        self.df = result
        return result

    return wrapper


# 這個相較於auto_self_for_func只會固定塞self.df，可以動態傳入你要裝飾器傳哪個df
# 所以使用時就不能只打@auto_self_for_func2，還要加括號才可以。
def auto_self_for_func2(df_attr="df"):  # 預設去抓 self.df
    def decorator(func):
        def wrapper(self, *args, **kwargs):
            # 使用 getattr 動態取得 self 裡面的屬性（例如 self.df 或 self.refer_df）
            target_df = getattr(self, df_attr, None)

            # 安全機制：如果找不到該屬性，拋出錯誤提醒自己
            if target_df is None:
                raise AttributeError(
                    f"在 self 中找不到屬性 '{df_attr}'，或該屬性為 None"
                )

            return func(self, target_df, *args, **kwargs)

        return wrapper

    return decorator


class ZDHC_caculate_and_analyze:
    def __init__(self, root):
        self.root = root
        self.df = None
        self.ZDHC_anylzed_df = None
        self.process_anylzed_df = None
        # self.ZDHC_referd_anylzed_df = None
        # self.process_referd_anylzed_df = None
        # self.tools = ttk_functions()
        self.main_df = None
        self.refer_df = None
        self.main_ZDHC_anylzed_df = None
        self.main_porcess_anylized_df = None
        self.refer_ZDHC_anylzed_df = None
        #
        self.concated_df = None

        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill="both", expand=True)
        self.tab_singlemonth = ttk.Frame(self.notebook)
        self.tab_bimonth = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_singlemonth, text="單月分析")
        self.notebook.add(self.tab_bimonth, text="雙月分析")

        self.btn1 = tk.Button(
            self.tab_singlemonth,
            text="讀檔&整理",
            command=lambda: self.file_choose_and_wash(),
        )
        self.btn1.grid(row=0, column=1)
        self.btn2 = tk.Button(
            self.tab_singlemonth,
            text="檢視資料",
            command=lambda: self.show_data_in_new_window(self.df),
        )
        self.btn2.grid(row=1, column=1)
        self.btn3 = tk.Button(
            self.tab_singlemonth, text="存檔", command=lambda: self.save_file(self.df)
        )
        self.btn3.grid(row=2, column=1)
        self.btn4 = tk.Button(
            self.tab_singlemonth,
            text="分組計算(ZDHC分級)",
            command=lambda: self.ZDHC_ratio_calculator(),
        )
        self.btn4.grid(row=3, column=1)
        self.btn5 = tk.Button(
            self.tab_singlemonth,
            text="ZDHC分組結果",
            command=lambda: self.show_data_in_new_window(self.ZDHC_anylzed_df),
        )
        self.btn5.grid(row=4, column=1)
        self.btn6 = tk.Button(
            self.tab_singlemonth,
            text="分組計算(工藝分級)",
            command=lambda: self.process_ratio_caculator(),
        )
        self.btn6.grid(row=3, column=2)
        self.btn7 = tk.Button(
            self.tab_singlemonth,
            text="工藝分組結果",
            command=lambda: self.show_data_in_new_window(self.process_anylzed_df),
        )
        self.btn7.grid(row=4, column=2)

        self.btn21 = tk.Button(
            self.tab_bimonth, text="分析讀檔", command=lambda: self.import_main_df()
        )
        self.btn21.grid(row=0, column=1)
        self.btn22 = tk.Button(
            self.tab_bimonth,
            text="檢視",
            command=lambda: self.show_data_in_new_window(self.main_df),
        )
        self.btn22.grid(row=1, column=1)
        self.btn23 = tk.Button(
            self.tab_bimonth,
            text="參考讀檔",
            command=lambda: self.import_refer_df(),
        )
        self.btn23.grid(row=0, column=2)
        self.btn24 = tk.Button(
            self.tab_bimonth,
            text="檢視表格",
            command=lambda: self.show_data_in_new_window(self.refer_df),
        )
        self.btn24.grid(row=1, column=2)
        self.btn251 = tk.Button(
            self.tab_bimonth,
            text="分組計算",
            command=lambda: self.main_df_ZDHC_ratio(),
        )
        self.btn251.grid(row=2, column=1)
        self.btn261 = tk.Button(
            self.tab_bimonth,
            text="檢視分組結果",
            command=lambda: self.show_data_in_new_window(self.main_ZDHC_anylzed_df),
        )
        self.btn261.grid(row=3, column=1)
        self.btn252 = tk.Button(
            self.tab_bimonth,
            text="分組計算",
            command=lambda: self.refer_df_ZDHC_ratio(),
        )
        self.btn252.grid(row=2, column=2)
        self.btn262 = tk.Button(
            self.tab_bimonth,
            text="檢視分組結果",
            command=lambda: self.show_data_in_new_window(self.refer_ZDHC_anylzed_df),
        )
        self.btn262.grid(row=3, column=2)

        self.label1 = tk.Label(self.tab_bimonth, text="concatet處理區")
        self.label1.grid(row=4, column=1, columnspan=2)
        # 這個雙表整合也先隱藏掉避免分心無法專注在變化分析上
        self.btn27 = tk.Button(
            self.tab_bimonth,
            text="雙表整合",
            command=lambda: self.concate(self.main_df, self.refer_df),
        )
        self.btn27.grid(row=7, column=1, columnspan=2)

        self.btn27 = tk.Button(
            self.tab_bimonth,
            text="整合表存檔",
            command=lambda: self.save_file(self.concated_df),
        )
        self.btn27.grid(
            row=7,
            column=3,
        )

        self.btn28 = tk.Button(
            self.tab_bimonth,
            text="變化分析",
            command=lambda: self.compare_anylze(self.main_df, self.refer_df),
        )
        self.btn28.grid(row=5, column=1, columnspan=2)

        self.btn291 = tk.Button(
            self.tab_bimonth,
            text="分析檔再存檔",
            command=lambda: self.save_file(self.main_df),
        )
        self.btn291.grid(row=6, column=1)

        # 這個先隱藏掉避免思緒過度分散無法專注在本月表的變化分析上
        self.btn292 = tk.Button(
            self.tab_bimonth,
            text="參考檔再存檔",
            command=lambda: self.save_file(self.refer_df),
        )
        self.btn292.grid(row=6, column=2)

        self.btn2a = tk.Button(
            self.tab_bimonth, text="先拿分析表做groupby", command=lambda:None
        )
        self.btn2a.grid(row=8, column=1)

    def file_choose_and_wash(self):
        file_path = filedialog.askopenfilename(
            title="選擇檔案", filetypes=[("Excel檔", "*.xlsx;*.xlsm")]
        )
        if not file_path:
            msg.showinfo(message="使用者未選擇檔案")

        zdhcresult_path = r"D:\從桌面移過來較無使用的檔案\藥劑刪減會議\不符合bluesign明細\逐月資料\建立db檔\整合資料庫.db"
        try:
            df = pd.read_excel(file_path, sheet_name="Sheet1", engine="openpyxl")
            df, types = func.check_df_columns(df)
            if types != 1:
                raise TypeError("請選擇原始PMXIB5A的資料表!")

            df, row_check = func.data_missing_check(df)
            if row_check == False:
                raise ValueError("資料表有缺值(材料or規格or年用量)")
            msg.showinfo(message="資料載入成功")

            condition = df["材料"].str.startswith(("11-", "12-", "13-"), na=False)
            df = df.loc[
                condition,
                ["材料", "註記", "規格", "名稱", "年度使用量", "單位", "庫存量"],
            ]
            df["註記"] = (
                df["註記"]
                .astype(str)
                .str.strip()
                .str.replace("\u3000", "", regex=False)
            )
            with sqlite3.connect(zdhcresult_path) as conn:
                print("這是使用db檔的匯入")
                query = 'SELECT * FROM "藥劑基本資料"'
                ZDHCresult_df = pd.read_sql_query(query, conn)
            mapping_series = ZDHCresult_df.set_index("材編")["MRSL 3.1版"]
            insert_location = df.columns.get_loc("年度使用量")
            df.insert(
                loc=insert_location,
                column="3.1版",
                value=df["材料"].map(mapping_series),
            )

            conditions = df["註記"].isin(["", "nan", "None"])
            new_status = np.where(conditions, "沒鎖", "鎖了")
            insert_location = df.columns.get_loc("規格")
            df.insert(loc=insert_location, column="鎖檔", value=new_status)

            mapping_series2 = ZDHCresult_df.set_index("材編")["主用工藝"]
            df["主用工藝"] = df["材料"].map(mapping_series2)

            self.df = df
        except Exception as e:
            msg.showerror(message=e)
            traceback.print_exc()

    def show_data_in_new_window(self, df):
        new_window = tk.Toplevel()
        new_window.title("資料預覽")
        new_window.geometry("800x600")
        if type(df) == pd.DataFrame:
            sheet = tksheet.Sheet(
                new_window,
                data=df.values.tolist(),
                headers=df.columns.tolist(),  # 設定標題
                show_row_index=True,
            )
            sheet.pack(expand=True, fill="both")
            tksheet_functions = [
                "single_select",
                "drag_select",
                "multi_select",
                "copy",
                "column_width_resize",
            ]
            sheet.enable_bindings(tksheet_functions)
        elif type(df) == pd.Series:
            msg.showerror(message="傳入的df是Series,請檢查")
            # sheet.pack(expand=True, fill="both")
            # sheet.enable_bindings("all")

    def save_file(self, df):
        try:
            path = filedialog.asksaveasfilename(
                defaultextension=".xlsx", filetypes=[("Excel檔", "*.xlsx;*.xlsm")]
            )
            if path:
                df.to_excel(path, index=False, engine="openpyxl")
                return True
            else:
                return False
        except Exception as e:
            raise ValueError(e)

    @auto_self_for_func
    def ZDHC_ratio_calculator(self, df):
        self.ZDHC_anylzed_df = func.ZDHC_ratio_caculator(df)
        print("第二次裝飾器成功! 請參考這段與btn4")
        return self.refer_ZDHC_anylzed_df

    @auto_self_for_func
    def process_ratio_caculator(self, df):
        self.process_anylzed_df = func.process_ratio_caculator(df)
        print("裝飾器看起來正常? 請拿這段與self.btn6 的command 當範例")
        return self.process_anylzed_df

    @auto_self_for_func
    def import_main_df(self, df):
        self.main_df = func.import_main_df()
        # print(self.main_df)
        return self.main_df

    @auto_self_for_func
    def import_refer_df(self, df):
        self.refer_df = func.import_main_df()
        # print(self.refer_df)
        return self.refer_df

    @auto_self_for_func2(df_attr="main_df")
    def main_df_ZDHC_ratio(self, main_df):
        self.main_ZDHC_anylzed_df = func.ZDHC_ratio_caculator(main_df)
        print(
            "第三次裝飾器不行，請求裝飾器改版，所以Gemini幫我寫了第2種裝飾器，請去研讀該裝飾器寫法"
        )
        return self.main_ZDHC_anylzed_df

    @auto_self_for_func2(df_attr="refer_df")
    def refer_df_ZDHC_ratio(self, refer_df):
        self.refer_ZDHC_anylzed_df = func.ZDHC_ratio_caculator(refer_df)
        print("第四次用裝飾器，知其然不知其所以然")
        return self.refer_ZDHC_anylzed_df

    def concate(self, main_df, refer_df):
        self.concated_df = func.concate_ttk(main_df, refer_df)

        return self.concated_df

    def compare_anylze(self, main_df, refer_df):
        try:
            self.main_df, self.refer_df = func.compare_anylze(main_df, refer_df)
            msg.showinfo(
                message="雙表分析正常無誤，可分開點'檢視'、'檢視表格'看變化結果"
            )
            return self.main_df, self.refer_df
        except Exception as e:
            msg.showerror(message=e)


def choose_file():
    file_path = filedialog.askopenfilename(
        title="選擇檔案", filetypes=[("Excel檔", "*.xlsx;*.xlsm")]
    )
    if not file_path:
        return
    return file_path


if __name__ == "__main__":
    root = tk.Tk()
    root.title("ZDHC比例計算機")
    root.geometry("600x300")
    ZDHC_caculate_and_analyze(root)

    print("開始執行root，看到這行才出mainloop(n)的錯誤，代表Tkinter與視窗管理員衝突了")
    root.mainloop()
