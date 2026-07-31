# -*- coding: utf-8 -*-
"""
請遵守"能動的部分就不要亂改"原則，要擴充功能請去__main__那邊開一個分支，不要動原本的A)對內版 B)對外版 與def read_file():
"""

import json
import pandas as pd
import numpy as np
import os
import sys
import traceback
import re
import sqlite3

from tkinter import filedialog
from tkinter import messagebox as msg

"""
import tkinter as tk
import tksheet 
"""
pd.set_option("display.max_columns", 5)
# 讀檔並map進MRSL 3.1版的資料


def auto_self_for_func(func):  # 利用裝飾器加上self
    def wrapper(app_instance, *args, **kwargs):
        df = app_instance.df
        return func(df, *args, **kwargs)

    return wrapper


class SingleMonth:
    def __init__(self):
        self.main_folder = (
            r"D:\從桌面移過來較無使用的檔案\藥劑刪減會議\不符合bluesign明細\逐月資料"
        )

    def read_file(self):
        sucess = 0
        while sucess < 3:
            print(
                "預設位址:D:\從桌面移過來較無使用的檔案\藥劑刪減會議\不符合bluesign明細\逐月資料"
            )
            # main_folder = 'D:\從桌面移過來較無使用的檔案\藥劑刪減會議\不符合bluesign明細\逐月資料'
            while True:
                analyze_folder = input("請輸入欲分析檔案資料夾:\n")
                if os.path.exists(os.path.join(self.main_folder, analyze_folder)):
                    break
                else:
                    print("找不到資料夾,請重新輸入資料夾")
            folder = os.path.join(self.main_folder, analyze_folder)
            # print(folder)
            file = input("請輸入分析檔名(不須輸入xlsx)\n") + ".xlsx"
            full_path = os.path.join(folder, file)
            # print(full_path)

            try:
                df = pd.read_excel(full_path, sheet_name="Sheet1", engine="openpyxl")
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
                zdhcresult_path = r"D:\從桌面移過來較無使用的檔案\藥劑刪減會議\不符合bluesign明細\逐月資料\建立db檔\整合資料庫.db"
                with sqlite3.connect(zdhcresult_path) as conn:
                    query = 'SELECT * FROM "藥劑基本資料"'
                    ZDHCresult_df = pd.read_sql_query(query, conn)
                mapping_series = ZDHCresult_df.set_index("材編")["MRSL 3.1版"]
                mapping_series2 = ZDHCresult_df.set_index("材編")["主用工藝"]
                # print(mapping_series)
                insert_location = df.columns.get_loc("年度使用量")
                # print(f"位置類型: {type(insert_location)}, 值: {insert_location}")
                df.insert(
                    loc=insert_location,
                    column="3.1版",
                    value=df["材料"].map(mapping_series),
                )
                df["主用工藝"] = df["材料"].map(mapping_series2)

                classfication = ["level 1", "level 3", "不談", "不可能", "未登錄"]
                classfication2 = [
                    "漿紗(Sizing)",
                    "退漿(Desizing)",
                    "染色(Dyeing)",
                    "印花(Printing)",
                    "整理(Padding)",
                    "乾式塗佈(Solven Coating)",
                    "濕式塗佈(Wet Coating)",
                    "通用塗佈(general Coating",
                    "電紡(Electrospinning)",
                    "貼合(Lamination)",
                    "塗佈溶劑(Coating Solvent)",
                    "機台維護(Machine Maintain)",
                    "水質處理(water treatment)",
                ]
                conditions = (
                    df["3.1版"].isna().any()
                    or (~df["3.1版"].isin(classfication)).any()
                    or df["主用工藝"].isna().any()
                    or (~df["主用工藝"].isin(classfication2)).any()
                )

                if conditions:
                    missing_values = df[df["3.1版"].isna()]
                    missing_values = missing_values.loc[
                        :, ["材料", "規格", "3.1版", "主用工藝"]
                    ]
                    print(
                        "3.1版與主用工藝有缺少資料，請到db檔補充資料庫後再重新啟動本程式"
                    )
                    print(f"{missing_values}")
                    sys.exit(1)
                else:
                    print(f"檔案讀取成功")
                    return df, folder
            except FileNotFoundError:
                print("找不到檔案，請重新輸入")
                sucess += 1
            except Exception as e:
                print(f"發生錯誤:{e}")
                traceback.print_exc()
                sucess += 1
        print("找三次找不到，程式中止")
        sys.exit(1)

    # -----分別整理資料------
    # 內部整理只看鎖檔與否
    def internal_data(self, df):
        conditions = df["註記"].isin(["", "nan", "None"])
        new_status = np.where(conditions, "沒鎖", "鎖了")
        insert_location = df.columns.get_loc("規格")
        # print(df.head(1))
        # print(df.loc[df['材料'] == '13-220-15010816-1'])
        df.insert(loc=insert_location, column="鎖檔", value=new_status)
        # print(df)
        return df

    # 外部整理則看有無提報出去
    def incheck_data(self, df):
        path = r"D:\各家化學品管理表單\Adidas\BVE3系統\BVE3系統對照表-202501renew.xlsx"
        mapping_df = pd.read_excel(path, sheet_name="工作表1", engine="openpyxl")

        new_status = np.where(df["材料"].isin(mapping_df["材編"]), "有", "無")
        insert_location = df.columns.get_loc("規格")
        df.insert(loc=insert_location, column="提報", value=new_status)
        print("參照檔讀取與表格整理成功")
        return df

    # ------開始計算(單月計算如功能A與功能B)
    # 先整理計算基礎(排除鎖檔/未提報、基礎化工、用量為0的資料，再計算支數)

    def calculator(self, df):
        if "鎖檔" in df.columns:
            unlock = df[df["鎖檔"] == "沒鎖"]
        if "提報" in df.columns:
            unlock = df[df["提報"] == "有"]
        without_base = unlock[(unlock["3.1版"] != "不談") & (unlock["年度使用量"] != 0)]
        total_acount = without_base.shape[0]

        level_3_acount = without_base["3.1版"].value_counts()["level 3"]
        level_3_ratio = round((level_3_acount / total_acount * 100), 2)

        coating_acount = without_base["3.1版"].value_counts().get("不可能", 0)
        # 原本寫法coating_acount= without_base['3.1版'].value_counts().get['不可能']
        # 這個原本寫法當遇到同奈沒有塗布&C6撥水劑就會Raise KeyError

        without_coating = without_base[without_base["3.1版"] != "不可能"]
        without_coating_acount = without_coating.shape[0]
        level_3_limination = round((without_coating_acount / total_acount * 100), 2)
        level_3_ratio_withoutcoating = round(
            (level_3_acount / without_coating_acount * 100), 2
        )

        # 再做計算用量
        total_amount = without_base["年度使用量"].sum().round(2)
        ZDHC_amount = round(
            (
                without_base.groupby("3.1版")["年度使用量"].sum()["level 3"]
                + without_base.groupby("3.1版")["年度使用量"].sum()["level 1"]
            ),
            2,
        )
        coating_amount = round(
            without_base.groupby("3.1版")["年度使用量"].sum().get("不可能", 0), 2
        )
        # 原本寫法coating_amount = round(without_base.groupby('3.1版')['年度使用量'].sum()['不可能'],2)
        # 這個原本寫法當遇到同奈沒有塗布&C6撥水劑就會Raise KeyError

        ZDHC_amount_ratio = round((ZDHC_amount / total_amount * 100), 2)
        without_coating_amount = without_coating["年度使用量"].sum()
        ZDHC_amount_limination = round((without_coating_amount / total_amount * 100), 2)
        ZDHC_amount_ratio_without_coating = round(
            (ZDHC_amount / without_coating_amount * 100), 2
        )
        # 列印計算結果

        print(f"總支數:{total_acount}")
        print(f"level 3支數:{level_3_acount}")
        print(f"level 3支數比例:{level_3_ratio}%")
        print(f"支數可努力上限:{level_3_limination}%")
        print(f"不計甲苯、DMF的支數比例: {level_3_ratio_withoutcoating}%")
        print(f"總用量:{total_amount}")
        print(f"ZDHC用量:{ZDHC_amount}")
        print(f"ZDHC用量比例: {ZDHC_amount_ratio}%")
        print(f"ZDHC用量可努力上限{ZDHC_amount_limination}%")
        print(f"不計甲苯、DMF的用量比例:{ZDHC_amount_ratio_without_coating}%")

        return {
            "DataFrame": df,
            "account_total": total_acount,
            "acount_level_3": level_3_acount,
            "ratio of level 3(by type):": level_3_ratio,
            "types of limit": level_3_limination,
            "acount_coating": coating_acount,
            "ratio of level 3(excluding Coating)": level_3_ratio_withoutcoating,
            "amount_total": total_amount,
            "amount_ZDHC": ZDHC_amount,
            "amount_coating": coating_amount,
        }


# -------為了擴充跨月分析功能，把原本在read_file()裡面的mapping與檢查缺失值的功能拆出來變成3個功能-------
def import_file():
    """
    這個讀檔成功會做: 1. 把材編只留生產 2. 部分欄位清洗
    回傳1.只有生產性藥劑的df(清洗過) 2.資料夾位址 3.讀檔月份
    """
    sucess = 0
    while sucess < 3:
        print(
            "預設位址:D:\從桌面移過來較無使用的檔案\藥劑刪減會議\不符合bluesign明細\逐月資料"
        )
        main_folder = (
            "D:\從桌面移過來較無使用的檔案\藥劑刪減會議\不符合bluesign明細\逐月資料"
        )
        while True:
            analyze_folder = input("請輸入欲分析檔案資料夾:\n")
            if os.path.exists(os.path.join(main_folder, analyze_folder)):
                break
            else:
                print("找不到資料夾,請重新輸入資料夾")
        folder = os.path.join(main_folder, analyze_folder)
        file = input("請輸入分析檔名(不須輸入xlsx)\n") + ".xlsx"
        match = re.search(r"(\d{4})[-/]?(\d{2})", file)
        # print(match)
        if match:
            year, month = match.groups()
            month_info = year + month

        full_path = os.path.join(folder, file)
        try:
            df = pd.read_excel(full_path, sheet_name="Sheet1", engine="openpyxl")
            condition = df["材料"].str.startswith(("11-", "12-", "13-"), na=False)
            # columns = ['材料','註記','規格','名稱','3.1版','年度使用量','單位','庫存量']
            # for col in df.columns:
            #    if col not in colums:
            #        print('欄位缺少')
            #        break

            # print('跑到這裡了')
            # df=df.loc[condition,columns]
            df = df.loc[condition,]
            if "註記_x" in df.columns:
                df = df.rename(columns={"註記_x": "註記"})
            df["註記"] = (
                df["註記"]
                .astype(str)
                .str.strip()
                .str.replace("\u3000", "", regex=False)
            )  # 資料清洗只洗全形空白
            df["單位"] = df["單位"].astype(str).str.replace(r"\s+", "", regex=True)
            df["材料"] = df["材料"].astype(str).str.strip()  # 資料清洗只洗頭尾頭尾空白
            df["規格"] = df["規格"].astype(str).str.strip()
            df["名稱"] = (
                df["名稱"].astype(str).str.replace(r"\s+", "", regex=True)
            )  # 資料清洗洗所有空白
            print(f"檔案Dataframe讀取成功,這是{month_info}月的資料")
            return df, folder, month_info
        except FileNotFoundError:
            print("找不到檔案，請重新輸入")
            sucess += 1
        except Exception as e:
            print(f"發生錯誤:{e}")
            traceback.print_exc()
            sucess += 1
    print("找三次找不到，程式中止")
    sys.exit(1)


# check_df_columns與data_missing_check是檢查很重要的函式，原則上不要動。只要對檢查結果作處理就好
def check_df_columns(df):
    """
    這個檢查傳入的df有哪幾種
    1=初始匯出的原始檔
    2=經整理過加入3.1版的檔
    3=整理過加入3.1版與主用工藝的檔
    """
    col_type1 = [
        "材料",
        "註記",
        "規格",
        "名稱",
        "年度使用量",
        "單位",
        "庫存量",
    ]  # 未mapping過的檔案，且至少有這些欄位

    col_type2 = col_type1 + ["3.1版"]  # 已mapping過3.1版的檔案
    col_type3 = col_type2 + ["主用工藝"]  # 已mapping過主用工藝的檔案
    if all(col in df.columns for col in col_type3):
        # if set(df.columns).issubset(col_type2):
        # print("有3.1版欄位&使用工藝")
        df = df.loc[:, :]
        types = 3
        return df, types
    elif all(col in df.columns for col in col_type2):
        # if set(df.columns).issubset(col_type2):
        # print("有3.1版欄位")
        df = df.loc[:, :]
        types = 2
        return df, types
    elif all(col in df.columns for col in col_type1):
        # elif set(df.columns),issbutset(col_type1):
        # print("無3.1版欄位")
        df = df.loc[:, :]
        types = 1
        return df, types
    else:
        print("別亂用，欄位就這三種")
        raise KeyError("別亂用欄位就這三種")


def data_missing_check(df):
    df, types = check_df_columns(df)  # 先檢查欄位正不正確並分類
    check_columns1 = ["材料", "規格", "年度使用量"]
    check_columns2 = ["3.1版"]
    check_columns3 = ["主用工藝"]
    columns2_classfication = ["level 1", "level 3", "不談", "不可能", "未登錄"]
    columns3_classfication = [
        "漿紗(Sizing)",
        "退漿(Desizing)",
        "染色(Dyeing)",
        "印花(Printing)",
        "整理(Padding)",
        "乾式塗佈(Solven Coating)",
        "濕式塗佈(Wet Coating)",
        "通用塗佈(general Coating",
        "電紡(Electrospinning)",
        "貼合(Lamination)",
        "塗佈溶劑(Coating Solvent)",
        "機台維護(Machine Maintain)",
        "水質處理(water treatment)",
    ]

    mask1 = df[["材料", "規格", "年度使用量"]].isna().any(axis=1)
    if mask1.any() == True:
        missing_values = df[mask1].loc[:, ["材料", "規格", "年度使用量"]]
        return missing_values, False
    if types == (2 or 3):
        mask2 = ~df["3.1版"].isin(columns2_classfication)
        if mask2.any() == True:
            missing_values = df[mask2].loc[:, ["材料", "規格", "3.1版"]]
            return missing_values, False
    if types == 3:
        mask3 = ~df["主用工藝"].isin(columns3_classfication)
        if mask3.any() == True:
            missing_values = df[mask3].loc[:, ["材料", "規格", "主用工藝"]]
            return missing_values, False
    return df, True


def mapping(df, types=1):  # 讀檔狀態必須有"材料","MRSL 3.1版",兩個欄位
    zdhcresult_path = r"D:\從桌面移過來較無使用的檔案\藥劑刪減會議\不符合bluesign明細\逐月資料\建立db檔\整合資料庫.db"
    with sqlite3.connect(zdhcresult_path) as conn:
        query = 'SELECT * FROM "藥劑基本資料"'
        ZDHCresult_df = pd.read_sql_query(query, conn)
    if types == 1:
        mapping_series = ZDHCresult_df.set_index("材料")["MRSL 3.1版"]
        insert_location = df.columns.get_loc("年度使用量")
        df.insert(
            loc=insert_location, column="3.1版", value=df["材料"].map(mapping_series)
        )
    if types == 3:
        print("這張df已經是有3.1版與使用工藝的表格了")

    mapping_series2 = ZDHCresult_df.set_index("材料")["主要使用工藝"]
    df["主用工藝"] = df["材料"].map(mapping_series2)
    return df


def mapping_check(df):
    """
    檢查3.1版欄位有沒有缺失值
    """
    try:
        check_columns = ["3.1版"]
        for col in check_columns:
            if col in df.columns:
                classfication = ["level 1", "level 3", "不談", "不可能", "未登錄"]
                if df["3.1版"].isna().any() or (~df["3.1版"].isin(classfication)).any():
                    missing_values = df[df["3.1版"].isna()]
                    missing_values = missing_values.loc[:, ["材料", "規格", "3.1版"]]
                    print("3.1版有缺少資料，請到檔案再重新啟動本程式")
                    print(f"{missing_values}")
                    sys.exit(1)
        print("mapping check過，3.1版欄位無缺失值，回傳完整df")
        return df, True
    except KeyError as e:
        print("這個資料沒有(3.1版)欄位")


def mapping_check2(df):  # 不想動舊的mapping_check避免出問題。
    """
    檢查3.1版與主用工藝有沒有缺失值
    這個當初給terminal式的C類功能，後來寫了data_missing_check，應該要能夠取代這個。
    """
    try:
        check_columns = ["3.1版", "主用工藝"]
        if not all(col in df.columns for col in check_columns):
            print("錯誤：資料表中缺少必要的欄位 '3.1版' 或 '主用工藝'")
            sys.exit(1)

        for col in check_columns:
            if col in df.columns:
                classfication = ["level 1", "level 3", "不談", "不可能", "未登錄"]
                classfication2 = [
                    "漿紗(Sizing)",
                    "退漿(Desizing)",
                    "染色(Dyeing)",
                    "印花(Printing)",
                    "整理(Padding)",
                    "乾式塗佈(Solven Coating)",
                    "濕式塗佈(Wet Coating)",
                    "通用塗佈(general Coating",
                    "電紡(Electrospinning)",
                    "貼合(Lamination)",
                    "塗佈溶劑(Coating Solvent)",
                    "機台維護(Machine Maintain)",
                    "水質處理(water treatment)",
                ]
                if df["3.1版"].isna().any() or (~df["3.1版"].isin(classfication)).any():
                    missing_values = df[df["3.1版"].isna()]
                    missing_values = missing_values.loc[:, ["材料", "規格", "3.1版"]]
                    print("3.1版有缺少資料，請到檔案再重新啟動本程式")
                    print(f"{missing_values}")
                    sys.exit(1)
                if (
                    df["主用工藝"].isna().any()
                    or (~df["主用工藝"].isin(classfication2)).any()
                ):
                    missing_values = df[df["主用工藝"].isna()]
                    missing_values = missing_values.loc[:, ["材料", "規格", "主用工藝"]]
                    print("主用工藝有缺少，請到Excel更新再重新啟動本程式")
                    print(f"{missing_values}")
                    sys.exit(1)
        print("mapping check過，3.1版與主要工藝欄位無缺失值，回傳完整df")
        return df, True
    except KeyError as e:
        print("這個df沒有(3.1版)或(主要工藝)欄位")


def savefile(df, folder):
    """
    存成Excel
    """
    filename = input("請輸入存檔檔名\n") + ".xlsx"
    path = os.path.join(folder, filename)
    if not os.path.exists(path):
        df.to_excel(path, sheet_name="Sheet1", index=False, engine="openpyxl")
    else:
        with pd.ExcelWriter(
            path, engine="openpyxl", mode="a", if_sheet_exists="error"
        ) as writer:
            existing_sheets = writer.book.sheetnames
            target_sheet = "Sheet1 (2)"
            while target_sheet in existing_sheets:
                target_sheet = input(f"{target_sheet}已存在，請重新輸入新工作表名稱\n")
            df.to_excel(writer, sheet_name=target_sheet, engine="openpyxl", index=False)
            print(f"資料已存入{filename}的{target_sheet}中")


def save_file2(df):
    folder = "D:\從桌面移過來較無使用的檔案\藥劑刪減會議\不符合bluesign明細\逐月資料\測試python資料夾"
    filename = "測試裝飾器.xlsx"
    path = os.path.join(folder, filename)
    if not os.path.exists(path):
        df.to_excel(path, sheet_name="Sheet1", index=False, engine="openpyxl")
    else:
        sys.exit(0)


# ------跨月分析(功能C)------
def cross_check_df(df1, df2, df1_month_info):  # 將兩個df交叉比對產生各種df
    """
    只有使用材編合併&交叉比對
    交叉比對會有1and2,1or2, 1+2,2+1
    只有先回傳1+2與1or2 其他只是拿來shape取得筆數，需要請在自己加return用。
    """
    df1["單位"] = df1["單位"].astype(str).str.replace(r"\s+", "", regex=True)
    df2["單位"] = df2["單位"].astype(str).str.replace(r"\s+", "", regex=True)

    df1["材料"] = df1["材料"].astype(str).str.strip()
    df2["材料"] = df2["材料"].astype(str).str.strip()

    df1["鎖檔"] = df1["鎖檔"].astype(str).str.replace(r"\s+", "", regex=True)
    df2["鎖檔"] = df2["鎖檔"].astype(str).str.replace(r"\s+", "", regex=True)
    df1["名稱"] = df1["名稱"].astype(str).str.replace(r"\s+", "", regex=True)
    df2["名稱"] = df2["名稱"].astype(str).str.replace(r"\s+", "", regex=True)
    df1["規格"] = df1["規格"].astype(str).str.strip()
    df2["規格"] = df2["規格"].astype(str).str.strip()

    intersection_df = pd.merge(df1, df2, on=["材料", "單位"], how="inner")  # 交集

    df1_with2 = pd.merge(
        df1, df2, on=["材料", "單位"], how="left", indicator=True
    )  # 1主體2比對
    df1_not2 = df1_with2[df1_with2["_merge"] == "left_only"]

    df2_not1 = pd.merge(
        df2, df1, on=["材料", "單位"], how="left", indicator=True
    )  # 2主體1比對
    df2_not1 = df2_not1[df2_not1["_merge"] == "left_only"]

    df1_and_df2 = pd.merge(
        df1, df2, on=["材料", "單位"], how="outer", indicator=True
    )  # 聯集

    count_intersec = intersection_df.shape[0]
    count_anob = df1_not2.shape[0]
    count_bnoa = df2_not1.shape[0]
    print(
        f"交集{count_intersec }筆，{df1_month_info}月新增{count_anob}筆,沒用{count_bnoa}筆"
    )
    return df1_with2, df1_and_df2


def corss_check_df2(df1, df2):  # 要先跑過data_chaged_check2() return False再餵入
    """
    先用data_chaged_check2 確認過"註記", "鎖檔", "規格", "名稱", "3.1版都一樣才合併的。
    """
    df1["鎖檔"] = df1["鎖檔"].astype(str).str.replace(r"\s+", "", regex=True)
    df2["鎖檔"] = df2["鎖檔"].astype(str).str.replace(r"\s+", "", regex=True)
    df1_with2 = pd.merge(
        df1,
        df2,
        on=["材料", "單位", "註記", "鎖檔", "規格", "名稱", "3.1版"],
        how="left",
        indicator=True,
    )  # 1主體2比對
    df1_not2 = df1_with2[df1_with2["_merge"] == "left_only"]

    return df1_not2


def ZDHC_analyzer(df):
    if not ("鎖檔" in df.columns or "提報" in df.columns):
        # df=internal_data(df)
        print("請勿直接使用row data進行分析，ZDHC Gateway資料可能有更新")
        sys.exit(1)
    col_type1 = ["材料", "鎖檔", "單位", "規格", "年度使用量", "3.1版"]
    col_type2 = ["材料", "鎖檔_x", "單位", "規格_x", "年度使用量_x", "3.1版_x"]
    col_type3 = ["材料", "提報", "單位", "規格", "年度使用量", "3.1版"]
    if set(col_type1).issubset(df.columns):
        print("這是單月表")
    elif set(col_type2).issubset(df.columns):
        df = df.rename(
            columns={
                "規格_x": "規格",
                "年度使用量_x": "年度使用量",
                "3.1版_x": "3.1版",
                "鎖檔_x": "鎖檔",
            }
        )
        print("這是雙月表")
    elif set(col_type3).issubset(df.columns):
        print("這是對外表")
    else:
        print("表格傳入格式不對，請檢查後再執行本程式")
        sys.exit(1)
    """
    #這是較笨基礎寫法，Gemini建議用agg寫法
    level_anylze = df.groupby('3.1版')['年度使用量'].sum().reset_index()
    print(level_anylze) #這變成新的表格物件唷~所以要寫print 來看
    level_anylze_quantity = df.groupby('3.1版')['年度使用量'].count().reset_index()
    print(level_anylze_quantity)
    """
    if "鎖檔" in df.columns:
        df = df[df["鎖檔"] != "鎖了"]
    if "提報" in df.columns:
        df = df[df["提報"] != "無"]
    level_anylze = (
        df.groupby("3.1版")["年度使用量"]
        .agg([("年度使用量", "sum"), ("數量", lambda x: (x > 0).sum())])
        .reset_index()
    )
    # agg&lambda x 是指計數時不要把0也計入
    level_anylze.columns = ["3.1版", "年度使用量", "數量"]
    # print(level_anylze)
    return level_anylze


def ZDHC_analyzer2(df):
    if ("鎖檔" or "提報" or "主用工藝" or "3.1版") not in df.columns:
        # df=internal_data(df)
        print("請勿直接使用row data進行分析，ZDHC Gateway資料可能有更新")
        sys.exit(1)
    if "鎖檔" in df.columns:
        df = df[df["鎖檔"] != "鎖了"]
    level_anylze = (
        df.groupby("3.1版")["年度使用量"]
        .agg([("年度使用量", "sum"), ("數量", lambda x: (x > 0).sum())])
        .reset_index()
    )
    # agg&lambda x 是指計數時不要把0也計入
    level_anylze.columns = ["3.1版", "年度使用量", "數量"]
    # print(level_anylze)
    return level_anylze


def df_clean(df):
    if ("鎖檔" or "提報" or "主用工藝" or "3.1版") not in df.columns:
        print("要整理的欄位有缺少，請檢查再使用df_clean函式")
        sys.exit(1)
    df = df[df["鎖檔"] != "鎖了"]
    temp_series = pd.to_numeric(df["年度使用量"], errors="coerce")
    df = df[
        (temp_series != 0) & (temp_series.notna())
    ]  # 沒有df=df[df[年度使用量] !=[0,Nan,None]] 用法，要這樣寫才對
    # df = df[df["3.1版"] != "不談"]
    return df


def concate(df1, df2, month_info1="df1", month_info2="df2"):
    df1["來源"] = month_info1
    df2["來源"] = month_info2
    df_all = pd.concat([df1, df2])
    return df_all


def compare_calculator(df1, df2, month_info1, month_info2):
    """
    這個是用來計算本月與上月之間ZDHC 3.1版的結果變化，回傳分析完成的表格。
    """
    merged_df = pd.merge(df1, df2, on="3.1版", how="left")
    merged_df = merged_df.rename(
        columns={
            "年度使用量_x": f"{month_info1}月用量",
            "數量_x": f"{month_info1}月支數",
            "年度使用量_y": f"{month_info2}月用量",
            "數量_y": f"{month_info2}月支數",
        }
    )

    merged_df["支數差異"] = (
        merged_df[f"{month_info1}月支數"] - merged_df[f"{month_info2}月支數"]
    )
    merged_df["用量差異"] = (
        merged_df[f"{month_info1}月用量"] - merged_df[f"{month_info2}月用量"]
    )
    merged_df["用量差異比"] = round(
        merged_df["用量差異"] / merged_df[f"{month_info2}月用量"], 4
    )

    merged_df_without_base = merged_df[merged_df["3.1版"] != "不談"]
    analitic_total = merged_df_without_base.sum(numeric_only=True)
    analitic_total["3.1版"] = "總和(不談不計)"
    merged_df = pd.concat([merged_df, analitic_total.to_frame().T])
    # print(merged_df)
    return merged_df


def data_changed_check(df1, df2):
    cols = ["材料", "註記", "鎖檔", "規格", "名稱", "3.1版"]
    df1 = df1.loc[:, cols]
    df2 = df2.loc[:, cols]
    df1_index = df1.set_index("材料")
    df2_index = df2.set_index("材料")
    intersected = df1_index.index.intersection(
        df2_index.index
    )  # compare函式很嚴格(row數、column都要一樣才能比對內容)，所以先取交集intersection
    df1_sub = df1_index.loc[intersected]
    df2_sub = df2_index.loc[intersected]
    changed_result = df1_sub.compare(df2_sub)
    if changed_result.empty:
        print(f"兩張表的{cols}無變化")
        return False
    else:
        # compare函式結果的df如果要存Excel，index不能用False。
        print(changed_result)
        print(f"兩張表的{cols}有變化，先查看一下再做後續處理")
        sys.exit(1)


def data_changed_check2(df1, df2, folder):
    cols = ["材料", "註記", "鎖檔", "規格", "名稱", "3.1版"]
    df1 = df1.loc[:, cols]
    df2 = df2.loc[:, cols]
    comparsion = pd.merge(df1, df2, on="材料", suffixes=("_df1", "_df2"))
    mask = (
        # (comparsion["註記_df1"] != comparsion["註記_df2"]) #這行NaN 會不等於NaN 然後全部成立。
        (comparsion["鎖檔_df1"] != comparsion["鎖檔_df2"])
        | (comparsion["規格_df1"] != comparsion["規格_df2"])
        | (comparsion["名稱_df1"] != comparsion["名稱_df2"])
        | (comparsion["3.1版_df1"] != comparsion["3.1版_df2"])
    )
    result = comparsion[mask]
    if result.empty:
        print(f"兩張表的{cols}無變化")
        return False
    else:
        print(result)
        choose = input("以上有變動，要存檔變化部分嗎? Y/N \n").upper()
        if choose == "Y":
            savefile(result, folder)
            return True
        else:
            print("不存檔，程式中止")
            sys.exit(1)


# --------------tkinter專用函式區(在tkinter中就要用裝飾器加上self唷)----------------
def import_main_df():
    file_path = filedialog.askopenfilename(
        title="選擇檔案", filetypes=[("Excel檔", "*.xlsx;*.xlsm")]
    )
    if not file_path:
        msg.showinfo(message="使用者未選擇檔案")

    try:
        df = pd.read_excel(file_path, sheet_name="Sheet1", engine="openpyxl")
        df, types = check_df_columns(df)
        if types != 2 | 3:
            raise TypeError("請選擇經整理過的資料表!(ZDHC的level可能會變動!)")

        df, row_check = data_missing_check(df)
        if row_check == False:
            raise ValueError("資料表有缺值(材料or規格or年用量)")
        msg.showinfo(message="資料載入成功")
        return df
    except Exception as e:
        msg.showerror(message=e)
        traceback.print_exc()


def process_ratio_caculator(df):
    try:
        df, types = check_df_columns(df)
        if types != (2 | 3):
            raise TypeError("分析的表格格式錯誤")
        df, mapping_check = data_missing_check(df)
        if mapping_check == False:
            msg.showerror(message="資料表有缺少值，請按分組結果查看缺少資料")
            process_anylzed_df = df

            return  # 直接return看缺少的df就不計算了
        calculator_condition = (
            (df["年度使用量"] > 0) & (df["3.1版"] != "不談") & (df["鎖檔"] == "沒鎖")
        )
        conditioned_df = df.loc[calculator_condition, :]

        grouped_process = conditioned_df.groupby("主用工藝", as_index=False)[
            "年度使用量"
        ].agg(["count", "sum"])
        grouped_process = grouped_process.rename(
            columns={"count": "支數", "sum": "用量"}
        )
        # count_level_3 = grouped_ZDHC.loc[
        #     grouped_ZDHC["3.1版"] == "level 3", "支數"
        # ].values[0]
        msg.showinfo(message="資料分析正常，請按分組結果查看")
        return grouped_process

    except Exception as e:
        msg.showerror(message=e)
        traceback.print_exc()


def ZDHC_ratio_caculator(df):
    try:
        df, types = check_df_columns(df)
        if types != (2 | 3):
            raise TypeError("分析的表格格式錯誤")
        df, mapping_check = data_missing_check(df)
        if mapping_check == False:
            msg.showerror(message="資料表有缺少值，請按分組結果查看缺少資料")

            return df  # 直接return看缺少的df就不計算了

        calculator_condition = (
            (df["年度使用量"] > 0) & (df["3.1版"] != "不談") & (df["鎖檔"] == "沒鎖")
        )
        conditioned_df = df.loc[calculator_condition, :]

        grouped_ZDHC = conditioned_df.groupby("3.1版", as_index=False)[
            "年度使用量"
        ].agg(["count", "sum"])
        grouped_ZDHC = grouped_ZDHC.rename(columns={"count": "支數", "sum": "用量"})
        count_level_3 = grouped_ZDHC.loc[
            grouped_ZDHC["3.1版"] == "level 3", "支數"
        ].values[0]

        amount_ZDHC = round(
            grouped_ZDHC.loc[grouped_ZDHC["3.1版"] == "level 3", "用量"].values[0]
            + grouped_ZDHC.loc[grouped_ZDHC["3.1版"] == "level 1", "用量"].values[0],
            0,
        )
        ZDHC_count_ratio = round((count_level_3 / grouped_ZDHC["支數"].sum()) * 100, 2)
        ZDHC_amount_ratio = round((amount_ZDHC / grouped_ZDHC["用量"].sum()) * 100, 2)
        addtion_row = pd.DataFrame(
            {
                "3.1版": ["總計", "ZDHC", "比例"],
                "支數": [
                    grouped_ZDHC["支數"].sum(),
                    count_level_3,
                    ZDHC_count_ratio,
                ],
                "用量": [
                    round(grouped_ZDHC["用量"].sum(), 0),
                    amount_ZDHC,
                    ZDHC_amount_ratio,
                ],
            }
        )
        anylized_df = pd.concat([grouped_ZDHC, addtion_row], ignore_index=True)
        # print(anylized_df)
        # -----------------老闆機車硬要算不含甲苯DMF的比例只好多下面的程式碼---------
        without_coat = grouped_ZDHC.loc[grouped_ZDHC["3.1版"] != "不可能", :]
        # print(without_coat)
        coating_acount = grouped_ZDHC.loc[grouped_ZDHC["3.1版"] == "不可能", "支數"]
        coating_acount = next(
            iter(list(coating_acount)), 0
        )  # 刻意練習用迭代器寫法(遇到同奈無"不可能的"的修bug法)
        coating_amount = grouped_ZDHC.loc[grouped_ZDHC["3.1版"] == "不可能", "用量"]
        if (
            coating_amount.empty
        ):  # 還是回來用if寫法比較正規(遇到同奈無"不可能的"的修bug法)
            coating_amount = 0
        else:
            coating_amount = coating_amount.values[0]
        # print(type(coating_acount))
        limit_ratio_of_count = round(
            (1 - (coating_acount / grouped_ZDHC["支數"].sum())) * 100, 2
        )
        # print(limit_ratio_of_count)
        limit_ratio_of_amount = round(
            (1 - (coating_amount / grouped_ZDHC["用量"].sum())) * 100, 2
        )
        # print(limit_ratio_of_amount)
        without_coat_count = round(
            (count_level_3 / without_coat["支數"].sum()) * 100, 2
        )
        without_coat_amount = round((amount_ZDHC / without_coat["用量"].sum()) * 100, 2)
        addtion_row2 = pd.DataFrame(
            {
                "3.1版": ["可努力上限", "不計比例"],
                "支數": [limit_ratio_of_count, without_coat_count],
                "用量": [limit_ratio_of_amount, without_coat_amount],
            }
        )
        finalized_df = pd.concat([anylized_df, addtion_row2], ignore_index=True)

        # self.ZDHC_anylzed_df = finalized_df

        msg.showinfo(message="資料分析正常，請按分組結果查看")
        return finalized_df
    except Exception as e:
        msg.showerror(message=e)
        traceback.print_exc()


def concate_ttk(df1, df2):
    _, recheck1 = check_df_columns(df1)
    _, recheck2 = check_df_columns(df2)
    if recheck1 != 3 and recheck2 != 3:
        raise TypeError("兩個df有匯入錯誤格式，請檢查")
    _, recheck3 = data_missing_check(df1)
    _, recheck4 = data_missing_check(df2)
    if recheck3 == False or recheck4 == False:
        raise ValueError("兩個df欄位(年度使用量、3.1版、主用工藝)有缺失值，請檢查")

    df1["鎖檔"] = df1["鎖檔"].astype(str).str.replace(r"\s+", "", regex=True)
    df2["鎖檔"] = df2["鎖檔"].astype(str).str.replace(r"\s+", "", regex=True)
    # df1 = df1.loc[df1["年度使用量"] > 0]
    # df2 = df2.loc[df2["年度使用量"] > 0]
    df1["來源"] = "cacul_body"
    df2["來源"] = "reference"
    df_all = pd.concat([df1, df2], ignore_index=True)
    return df_all


""" 概念失敗重新組構了compare_anylize()，先全部註解掉避免誤用
def data_change_check(concated_df):
    cols_to_check = ["材料", "主用工藝"]
    is_duplicated = concated_df.duplicated(subset=cols_to_check, keep=False)
    # print(is_duplicated)
    both_exist = concated_df[is_duplicated]
    cols_to_check2 = ["材料", "主用工藝", "鎖檔", "規格", "3.1版"]
    change_check = both_exist.duplicated(subset=cols_to_check2, keep=False)
    df_info_changed = both_exist[~change_check]
    if df_info_changed.empty:
        # raise ValueError("檢查合併表(鎖檔、規格、3.1版)並無變動")
        return concated_df, True

    return df_info_changed, False


def cross_anylze_infochange(concated_df):
    infochanged_df, recheck = data_change_check(concated_df)
    if recheck == True:
        raise ValueError("合併表(鎖檔、規格、3.1版)並無變動")

    # infochanged_df[]
    return infochanged_df

    # ------ 上面來把變動影響做敏感性分析；下面做兩表增減分析


def cross_anylze_usechange(concated_df):
    df, recheck = data_change_check(concated_df)
    if recheck == False:
        raise ValueError("合併表(鎖檔、規格、3.1版)有變動")
    cols_to_check = ["材料", "主用工藝"]
    is_duplicated = concated_df.duplicated(subset=cols_to_check, keep=False)

    body_only = concated_df[(concated_df["來源"] == "cacul_body") & ~is_duplicated]
    refer_only = concated_df[(concated_df["來源"] == "reference") & ~is_duplicated]
    return


def cross_data_anylze(concated_df):
    pass
"""


def compare_anylze(df1, df2):
    try:
        if not isinstance(df1, pd.DataFrame) or (not isinstance(df2, pd.DataFrame)):
            raise TypeError("df1 或df2 其中之一不是DataFrame")
        concated_df = concate_ttk(df1, df2)
        pivoted_table = concated_df.pivot_table(
            index="材料", columns="來源", values=["年度使用量","3.1版","鎖檔","規格"],aggfunc={"年度使用量":"mean","3.1版":"first","鎖檔":"first","規格":"first"}
        ).fillna(0)
        
        # print(pivoted_table)
       
        # print("處理3.1版等級變動")
        level_order = ["不可能", "不談", "未登錄", "level 1","level 3"] #先設定等級順序，
        pivoted_table[("3.1版", "cacul_body")] = pd.Categorical(
            pivoted_table[("3.1版", "cacul_body")], categories=level_order, ordered=True
            )
        pivoted_table[("3.1版", "reference")] = pd.Categorical(
            pivoted_table[("3.1版", "reference")], categories=level_order, ordered=True
            )
        condition1=[
            pivoted_table[("3.1版", "reference")].isna(),
            pivoted_table[("3.1版", "cacul_body")].isna(),
            pivoted_table[("3.1版", "cacul_body")] > pivoted_table[("3.1版", "reference")],
            pivoted_table[("3.1版", "cacul_body")] < pivoted_table[("3.1版", "reference")],  
            ]
        choice1 = ["cacul_only", "refer_only", "提升", "下降"]
        pivoted_table["3.1等級變動"] = np.select(condition1, choice1, default="持平")
        # print("處理鎖檔變動")
        level_order2 = ["鎖了", "沒鎖"]
        pivoted_table[("鎖檔", "cacul_body")] = pd.Categorical(
            pivoted_table[("鎖檔", "cacul_body")], categories=level_order2, ordered=True
            )
        pivoted_table[("鎖檔", "reference")] = pd.Categorical(
            pivoted_table[("鎖檔", "reference")], categories=level_order2, ordered=True
            )
        condition2=[pivoted_table[("鎖檔", "reference")].isna(),
            pivoted_table[("鎖檔", "cacul_body")].isna(),
            pivoted_table[("鎖檔", "cacul_body")] < pivoted_table[("鎖檔", "reference")],
            pivoted_table[("鎖檔", "cacul_body")] > pivoted_table[("鎖檔", "reference")],
            ]
        choice2=["cacul_only", "refer_only", "上鎖","解鎖"]
        pivoted_table["鎖檔變動"] = np.select(condition2, choice2, default="沒動")
        # print("處理規格變動,但因為原本我的conditon3邏輯錯了，isna(0)讓結果都不會顯示兩個only，先改用成Gemini的版本讓程式可以跑再說)
        
        # 重新定義更嚴格的條件
        condition3 = [
        # 1. reference 是空的，但 cacul_body 有值 -> 只有 cacul 有
            (pivoted_table[("規格", "reference")] == 0) & (pivoted_table[("規格", "cacul_body")] != 0),
    
        # 2. cacul_body 是空的，但 reference 有值 -> 只有 refer 有
            (pivoted_table[("規格", "cacul_body")] == 0) & (pivoted_table[("規格", "reference")] != 0),
    
        # 3. 兩邊都有值，但是值不相等 -> 品名有改
            (pivoted_table[("規格", "cacul_body")] != pivoted_table[("規格", "reference")])
            ]
        choice3=["cacul_only", "refer_only", "品名有改"]
        pivoted_table["規格變動"] = np.select(condition3, choice3, default="沒動")
        #最後處理用量與支數變化
        pivoted_table["用量變化"] = (
            pivoted_table[("年度使用量","cacul_body")] - pivoted_table[("年度使用量","reference")]
        )
        diff_series = (pivoted_table[("年度使用量","cacul_body")] > 0).astype(int) - (
            pivoted_table[("年度使用量","reference")] > 0
        ).astype(int)
        #支數變化例外邏輯---------------------
        # print(pivoted_table)
        #這裡有點反直覺鎖檔變動兩個都是解鎖或兩個都是上鎖，是因為前面取得解鎖或上鎖的結果時，兩列都會是同樣顯示為解鎖或上鎖
        #要改要從前面改，目前先不要去看refer_df比較不會誤解。
        except_condition=[(pivoted_table["鎖檔變動"] =="解鎖"),
                          (pivoted_table["鎖檔變動"] =="上鎖"),
                          (pivoted_table["3.1等級變動"] =="提升"),
                          (pivoted_table["3.1等級變動"] =="下降")]
        except_choice=[1,-1,-1,+1]
        pivoted_table["支數變化"]=np.select(except_condition,except_choice,default=diff_series) 

        #其實可以直接把上面的np.select寫在原表的欄位而不用寫在pivot_table。但我一開始這樣寫+map就先不改嚕
        # print("開始mapping回去")
        mapping_series1 = pivoted_table["用量變化"]
        mapping_series2 = pivoted_table["支數變化"]
        df1["用量變化"] = df1["材料"].map(mapping_series1).fillna(0)
        df1["支數變化"] = df1["材料"].map(mapping_series2).fillna(0)
        # print(main_df)
        df2["用量變化"] = df2["材料"].map(-mapping_series1).fillna(0)
        df2["支數變化"] = df2["材料"].map(mapping_series2).fillna(0)
        #
        mapping_series3 = pivoted_table["3.1等級變動"]
        mapping_series4 = pivoted_table["鎖檔變動"]
        mapping_series5 = pivoted_table["規格變動"]
        df1["3.1等級變動"] = df1["材料"].map(mapping_series3)
        df1["鎖檔變動"] = df1["材料"].map(mapping_series4)
        df1["規格變動"] = df1["材料"].map(mapping_series5)
        df2["3.1等級變動"] = df2["材料"].map(mapping_series3)
        df2["鎖檔變動"] = df2["材料"].map(mapping_series4)
        df2["規格變動"] = df2["材料"].map(mapping_series5)

        print("雙表分析正常無誤，可分開點'檢視'、'檢視表格'看變化結果")
        return df1, df2
    except Exception :
        raise 


def contribute_caculate_amount(df):
    # 先檢查df格式是否正確&有無缺值
    columns = [
        "用量變化",
        "支數變化",
        "3.1等級變動",
        "鎖檔變動",
        "規格變動"
    ]
    if not all(col in df.columns for col in columns):
        raise TypeError("傳入的df未完成變動分析無法用於貢獻度計算")
    target_columns = ["3.1版", "主用工藝", "用量變化", "支數變化","3.1等級變動","鎖檔變動","規格變動"]
    if df[target_columns].isna().any().any():
        raise ValueError("關鍵欄位中含有空值（NaN）")
    if "來源" in df.columns:
        raise TypeError("做contribute時，不可以用concate過的")
    analyze_condition = (
        (df["年度使用量"] > 0) & (df["3.1版"] != "不談") & (df["鎖檔"] == "沒鎖")
    )
    conditioned_df = df.loc[analyze_condition, :]

    conditioned_df["3.1類別量變"] = conditioned_df.groupby("3.1版")[
        "年度使用量"
    ].transform("sum")
    conditioned_df["3.1類別支變"] = conditioned_df.groupby("3.1版")[
        "年度使用量"
    ].transform("size")
    # df["3.1類別量變率"]=df.map().fillna(0)


    return conditioned_df


# def table_pivot(df,):


# --------將B行註記引之判斷有沒有鎖檔中，並插入在D行的寫法-------
# 使用np.where(condition, X,Y)寫法:
# conditions = doliu['註記'].isna()
# new_status = np.where(conditions,'沒鎖', '鎖了')

# 使用np.select(condition,choice_list,default)寫法:
##choice_list = ['沒鎖']
##condition = [doliu['註記'].isna()]
##select_value = np.select(condition,choice_list,'鎖了')

if __name__ == "__main__":
    """
    #測試功能區， 不再更新。請去main.py確認正確運行方式
    """
    print("別再耍笨直接執行這個function.py檔了拉!")
