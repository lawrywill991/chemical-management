import pandas as pd
import os
"""
這個程式是每次查完處方資料後，要去整合成不重複的list而使用的(手動在Excel很麻煩)
所以我的概念是分染色工程與整理塗布工程去逐一調藥劑資料並分成column存放，然後在轉成資料集的用藥總表
(印花另案處理)

"""
"""
換不同檔案時(變更使用案子)要檢查下面的0、1、7
"""
# 0取Excel時要從下面修改1.檔案位址；2.Excel資料表名
filepath=r'D:\各家化學品管理表單\VF(TNF)\BHive\VF靠邀太多次只好給出\OW1356A斗六TNF訂單2025全年.xlsx'
sheetname= '色號'
df=pd.read_excel(filepath,engine='openpyxl',
                 sheet_name=sheetname,header=0)

# 1. 先指定要合併的欄位 (換不同處理法時記得檢查欄位標題)
cols = ['染料A','染料B','染料C','染料D','染料E','染料F','助劑A','助劑B','助劑C','助劑D','助劑E','助劑F']
#cols = ['整理1','整理2','整理3','整理4','整理5','整理6','塗布1','塗布2','塗布3','塗布4','塗布5','塗布6']

# 2. 把所有欄位轉字串，避免數字被當數字
df[cols] = df[cols].astype(str)

# 3. 合併成 list（這裡會把每一行的該欄位值合併成 list）
df['combined'] = df[cols].apply(lambda row: list(row.values), axis=1)

# 4. explode 扁平化 combined 欄（變成一列一個元素）
df_exploded = df.explode('combined')

# 5. 去掉空字串、NaN
df_exploded = df_exploded[(df_exploded['combined'].notna()) &
                          (df_exploded['combined'].str.strip() != '') &
                          (df_exploded['combined'].str.lower() != 'nan')]

# 去重、聚合（例如按 process_code 分組，取得不重複值清單）這功能其實被下面的unique()取代了
#result = df_exploded.groupby('process_code')['combined'].agg(lambda s: list(pd.unique(s))).reset_index()

# 把explode的資料移除重複並在eminal中顯示有幾筆
df_result=df_exploded['combined'].unique()
counts = len(df_result)
print(df_result)
print(counts)


# 7. 記得來檢查1.存檔檔名，2資料表頭
# 存檔位址會跟這程式放置位址一樣r"D:\各家化學品管理表單\GORE"
export_df = pd.DataFrame(df_result,columns=['Dyeprocess'])
export_df.to_excel('測試.xlsx',sheet_name='sheet1',engine='openpyxl',index=False)

leave=input('請按enter鍵離開')
