import pandas as pd
import sqlite3 as sql


def check_voc():
    with sql.connect('RSL.db') as conn:
        df = pd.read_sql_query('SELECT * FROM voc',conn)
        print(df)
        
def new_table(): #新增db檔(RSL)並將voc table建立其中。重新執行就是reset表格。
    with sql.connect('RSL.db') as conn:
        voc_list = {'CAS RN':['108-88-3'],
                    'Name':['Methylbenzene'],
                    'boling point':['110.6']
            }
        voc=pd.DataFrame(voc_list)
        voc.to_sql('voc',con=conn,if_exists='replace',index=False)
        df = pd.read_sql_query('SELECT * FROM voc',conn)
        print(df)
        print(df['CAS RN'].dtype)
        print(df.dtypes)

#new_table()

def add_newchemical(new_cas,new_name,new_bolingpoint):
    with sql.connect('RSL.db') as conn:
        df = pd.read_sql_query('SELECT * FROM voc',conn)
    if df.empty and len(df.columns) == 0:
        df = pd.DataFrame(columns=['CAS RN','Name','boling point'])
    if not df.empty and new_cas in df['CAS RN'].astype(str).str.strip().values:
        print('此CAS No.已存在')
        df_index = df.set_index('CAS RN')
        old_name=df_index.at[new_cas,'Name']
        print(f'名稱為{old_name}')
    else:
        print(f'此CAS No 不存在，正在加入{new_cas}')
        new_data = {'CAS RN': new_cas,'Name':new_name,'boling point':new_bolingpoint}
        new_data = pd.DataFrame(new_data,index=[0])
        new_df = pd.concat([df,new_data],ignore_index =True)
        print(f'{new_cas}加入成功')
        new_df.to_sql('voc',con=conn,if_exists='replace',index=False)
        print(new_df)

def drop_chemical(drop_cas):
    with sql.connect('RSL.db') as conn:
        df = pd.read_sql_query('SELECT * FROM voc',conn)
        print(df)
    if drop_cas in df['CAS RN'].astype(str).str.strip().values:
        confirm = input('此CAS No.已存在,確定刪除?Y/N').upper()
        if confirm == 'Y':
            df=df.set_index('CAS RN')
            new_df = df.drop(index=[drop_cas])
            
            print(new_df)
            new_df.to_sql('voc',con=conn,if_exists='replace',index=False)
            print(f'已自voc表中刪除{drop_cas}')
    else:
        print(f'此CAS No 不存在，無法刪除')

if __name__ == "__main__":
    programe_on = 'Y'
    while programe_on =='Y':
        choice = input('請選擇功能: 0:查詢 1:新增CAS 2:刪除CAS 3:退出')
        if choice == '0':
            while True:
                check_voc()
                keep_check = input("繼續查詢?Y/N").upper()
                if keep_check != 'Y':
                    break
            
        elif choice == '1':
            while True:
                new_cas = input('請輸入CAS No:')
                new_name = input('請輸入化學物名稱')
                new_bolingpoint = float(input('請輸入沸點(度C) '))
                add_newchemical(new_cas,new_name,new_bolingpoint)
                keep_add = input("繼續添加?Y/N").upper()
                if keep_add != 'Y':
                    break
        elif choice == '2':
            while True:
                drop_cas = input('請輸入刪除的CAS No:')
                drop_chemical(drop_cas)
                keep_drop = input("繼續刪除?Y/N").upper()
                if keep_drop != 'Y':
                    break
        elif choice == '3':
            programe_on='N'
        else:
            print('無效選擇，請重新輸入')
    close=input('請按enter結束程式')
    
