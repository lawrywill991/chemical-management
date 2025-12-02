from rdkit import Chem
from rdkit.Chem import Draw
import requests as req

# 定義分子 SMILES 結構
#記得變數名稱限制，不能用減號；開頭不能用數字呀!
#增加一個變數(一個分子)要記得去a.分子物件的列表 b.分子標題的列表 中加入

cloform="C(Cl)(Cl)Cl"
toluene="Cc1ccccc1"
clorotoluene="Cc1c(Cl)cccc1"  #2氯甲苯(臨位)
BPA="CC(C)(C1=CC=C(C=C1)O)C2=CC=C(C=C2)O"
sulfer_naphthaplene_acid = 'C1=C2C(C=CC=C2)=CC=C1S(O)(=O)=O'
product = 'c1c(S(=O)(=O)O)cc2cccc(CO)c2c1'

# 建立分子物件
mols = [Chem.MolFromSmiles(smiles) for smiles in [sulfer_naphthaplene_acid,product]]

# 分子標題
titles = ["sulfer_naphthaplene_acid", "product"]

# 畫圖
img = Draw.MolsToGridImage(mols, molsPerRow=4, subImgSize=(300,300), legends=titles)
img.show()

#進階搭配API (PubChem)

# https://pubchem.ncbi.nlm.nih.gov/rest/pug/<input specification>/<operation specification>/[<output specification>][?<operation_options>]
#pubchem_cas="https://pubchem.ncbi.nlm.nih.gov/rest/pug/"
#smiles=req.get(pubchem_cas,verify=None)
#print(smiles)
