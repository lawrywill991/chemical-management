import functions as fns
from functions import SingleMonth
import sys
import pandas as pd

if __name__ == "__main__":
    while True:
        # choice = 'B'
        choice = input(
            "請選擇進行何計算 A):公司內 B):對外版 \nC:)ZDHC比例變化分析版(含變化明細) D:)工藝變化分析版(含變化明細) \n"
        ).upper()
        while choice == "A":
            print("計算對內版")
            month_df = SingleMonth()
            df, folder = month_df.read_file()
            df = month_df.internal_data(df)
            finished_df = month_df.calculator(df)
            save = input("是否需要存檔運算的資料Y/N\n").upper()
            if save == "Y":
                finished_df = finished_df["DataFrame"]
                fns.savefile(finished_df, folder)
            keep_cal = input("是否繼續計算Y/N\n").upper()
            if keep_cal != "Y":
                print("中止對內版運算")
                break
        while choice == "B":
            print("計算對外版")
            outer_df = SingleMonth()
            df, folder = outer_df.read_file()
            mapping_df = outer_df.incheck_data(df)
            print("參照檔讀取與表格整理成功")
            incheck_result = outer_df.calculator(mapping_df)["DataFrame"]
            # print(mapping_df)
            save = input("是否需要存檔整理完畢的表格Y/N\n").upper()
            if save == "Y":
                fns.savefile(incheck_result, folder)
            keep_cal = input("是否繼續計算Y/N\n").upper()
            if keep_cal != "Y":
                print("中止對外版運算")
                break
        while choice == "Z":
            print("變化分析版初完工請測試穩定度")
            df1, folder1, month_info1 = fns.import_file()
            # print(f'讀檔步驟{df1.columns}')#檢查column在哪段被改到用
            df1, type1 = fns.check_df_columns(df1)
            if type1 == 1:
                df1 = fns.mapping(df1)
                print(f"檔案{month_info1}沒3.1欄位所以有執行mapping")
            else:
                print("有3.1版欄位所以沒執行mapping")
            # print(f"加入mapping步驟{df1.columns}")  # 檢查column在哪段被改到用
            df1, check_result1 = fns.mapping_check(df1)
            total_acount1 = df1.shape[0]
            print(f"第一個檔案共{total_acount1}筆")
            # print(f'mapping確認步驟{df1.columns}')#檢查column在哪段被改到用

            df2, _, month_info2 = fns.import_file()
            df2, type2 = fns.check_df_columns(df2)
            if type2 == 1:
                df2 = fns.mapping(df2)
                print(f"{month_info2}檔案沒3.1欄位所以有執行mapping")
            else:
                print("有3.1版欄位所以沒執行mapping")
            df2, check_result2 = fns.mapping_check(df2)
            total_acount2 = df2.shape[0]
            print(f"第2個檔案共{total_acount2}筆")
            # -----兩個檔案讀取正常後再開始分析------
            # print(df1.columns)#檢查column在哪段被改到用
            df1_analyze = fns.ZDHC_analyzer(df1)
            df2_analyze = fns.ZDHC_analyzer(df2)
            compare_df = fns.compare_calculator(
                df1_analyze, df2_analyze, month_info1, month_info2
            )

            fns.savefile(compare_df, folder1)

            break
        while choice == "D":
            print("變化明細分析新開發中")
            df1, folder1, month_info1 = fns.import_file()
            df1, type1 = fns.check_df_columns(df1)
            if type1 == 1:
                print(f"檔案{month_info1}是原始檔，不可用來跨月分析，程式中止")
                sys.exit(1)
            df1, check_result1 = fns.mapping_check(df1)
            # 檢查3.1版欄位後精簡可分析的df
            df1 = df1[
                (df1["鎖檔"] == "沒鎖")
                & (df1["3.1版"] != "不談")
                & (df1["年度使用量"] != 0)
            ]
            total_acount1 = df1.shape[0]
            print(f"第一個檔案共{total_acount1}筆")

            df2, _, month_info2 = fns.import_file()
            df2, type2 = fns.check_df_columns(df2)
            if type2 == 1:
                print(f"{month_info2}檔案是原始檔，不可用來跨月分析，程式中止")
                sys.exit(1)

            df2, check_result2 = fns.mapping_check(df2)
            # 檢查3.1版欄位後精簡可分析的df
            df2 = df2[
                (df2["鎖檔"] == "沒鎖")
                & (df2["3.1版"] != "不談")
                & (df2["年度使用量"] != 0)
            ]
            total_acount2 = df2.shape[0]
            print(f"第2個檔案共{total_acount2}筆")
            # -----兩個檔案讀取正常後再開始分析------
            result = fns.data_changed_check2()
            if result == False:
                pass
            df1_with2, df1_and_df2 = fns.cross_check_df(df1, df2, month_info1)
            fns.savefile(df1_with2, folder1)
            fns.savefile(df1_and_df2, folder1)
            break
        while choice == "C":
            df1, folder1, month_info1 = fns.import_file()
            df1, type1 = fns.check_df_columns(df1)
            df2, folder2, month_info2 = fns.import_file()
            df2, type2 = fns.check_df_columns(df2)
            print(type(type1), type(type2))
            if type1 == 1 or type2 == 1:
                print("請勿使用原始檔做跨月分析")
                sys.exit(1)
            # if type1 == 2 or type2 == 2:
            #     print("分析檔沒有使用工藝，程式尚未強化自動補足功能，先終止")
            #     sys.exit(1)
            df1, _ = fns.mapping_check2(df1)
            df2, _ = fns.mapping_check2(df2)

            # ------兩個檔案讀取正常後再開始分析 ZDHC比例變化------
            data_change_check = fns.data_changed_check2(df1, df2, folder1)
            if data_change_check:
                choose = input(
                    "就算有差異還是要繼續計算嗎?(計算結果可能有落差) Y/N \n"
                ).upper()
                if choose == "Y":
                    pass
                else:
                    sys.exit(1)

            df1grouped_ZDHC = fns.ZDHC_analyzer2(df1)
            df2grouped_ZDHC = fns.ZDHC_analyzer2(df2)
            compare_df = fns.compare_calculator(
                df1grouped_ZDHC, df2grouped_ZDHC, month_info1, month_info2
            )
            print("ZDHC level變化分析完成")
            fns.savefile(compare_df, folder1)
            # ------兩個檔案讀取正常後再開始分析 變化明細------
            df1 = fns.df_clean(df1)
            df2 = fns.df_clean(df2)
            df_all = fns.concate(df1, df2, month_info1, month_info2)
            mask_both = df_all.duplicated(
                subset=df_all.columns.difference(["材料"]), keep=False
            )  # 先用duplicated +keep=False找出有重複的值標記為True

            fns.savefile(df_all, folder1)
            break
        if not (choice in ["A", "B", "C", "D"]):
            break

    leave = input("請按Enter鍵離開程式")
