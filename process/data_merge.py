#!/usr/bin/python
# -*- encoding: utf-8 -*-
# File    :   data_merge.py
# Time    :   2026/08/17 10:06:35
# Author  :   Hsu, Liang-Yi 
# Email:   yi75798@gmail.com
# Description :

import pandas as pd
import numpy as np
import pyreadstat

#### 讀取檔案
# raw_data
df1, meta1 = pyreadstat.read_sav(
   r'C:\Users\yi5011\Documents\GitHub\srod_dp\data_a1原始.sav',
   apply_value_formats=False,
   user_missing=True)

df2, meta2 = pyreadstat.read_sav(
   r'C:\Users\yi5011\Documents\GitHub\srod_dp\data_a2原始.sav',
   apply_value_formats=False,
   user_missing=True)

# sample data
sp, meta_sp = pyreadstat.read_sav(
   r'C:\Users\yi5011\Documents\GitHub\srod_dp\第二期全套.sav',
   apply_value_formats=False,
   user_missing=True)

# 修改format
meta1.original_variable_types['id'] = 'A14'
meta2.original_variable_types['id'] = 'A14'

##### 原始檔合併樣本檔
# 確認欄位數量
df1.shape[1] == df2.shape[1]
sp.shape

# 原始資料檔 merge by id
dfa = df1.copy()
dfa = pd.concat([df1, df2], axis=0)

if dfa.shape[0] != df1.shape[0] + df2.shape[0]:
    print('合併後樣本數有誤')
else:
    print('合併後樣本數正確')

# 合併樣本檔  by id
# 樣本取需要的欄位
sp = sp[['id', 'wno',
         'email2026',
         'cellphone2026',
         'gender2026',
         'birth2026',
         'marry2026',
         'marry2026_oth',
         'edu2026',
         'edu2026_oth',
         'city2026',
         'city2026_oth',
         'town2026',
         'agegp',
         'sampling_group',
         'subgroup',
         'group_priority',
         '年齡分組',
         '地理區碼',
         'casenum',
         'source']]

dfa = pd.merge(dfa, sp, on='id', how='left')

if dfa.shape[0] != df1.shape[0] + df2.shape[0]:
    print('合併後樣本數有誤')
else:
    print('合併後樣本數正確')

#### 合併加權檔

#### 檢查是否有重複項目
# id
if dfa.shape[0] != dfa.drop_duplicates().shape[0]:
    print('id數量有誤')
else:
    print('id數量無誤')

dfa.to_pickle('dfa_debug.pkl')

#### 輸出所需檔案(spss)
# 合併 metadata
def merge_metadata(metas):
    merged_column_labels = {}
    merged_value_labels = {}
    merged_missing_ranges = {}
    merged_formats = {}

    for meta in metas:

        # 1. Variable Labels
        if meta.column_names_to_labels:
            for var, label in meta.column_names_to_labels.items():

                if var in merged_column_labels:
                    if merged_column_labels[var] != label:
                        print(
                            f"[Variable Label 衝突] {var}: "
                            f"{merged_column_labels[var]!r} vs {label!r}"
                        )
                else:
                    merged_column_labels[var] = label


        # 2. Value Labels
        if meta.variable_value_labels:
            for var, labels in meta.variable_value_labels.items():

                if var in merged_value_labels:
                    if merged_value_labels[var] != labels:
                        print(
                            f"[Value Label 衝突] {var}: "
                            f"{merged_value_labels[var]} vs {labels}"
                        )
                else:
                    merged_value_labels[var] = labels.copy()


        # 3. Missing Values
        if meta.missing_ranges:
            for var, missing in meta.missing_ranges.items():

                if var in merged_missing_ranges:
                    if merged_missing_ranges[var] != missing:
                        print(
                            f"[Missing 設定衝突] {var}: "
                            f"{merged_missing_ranges[var]} vs {missing}"
                        )
                else:
                    merged_missing_ranges[var] = missing.copy()


        # 4. Variable Formats
        if meta.original_variable_types:
            for var, fmt in meta.original_variable_types.items():

                if var in merged_formats:
                    if merged_formats[var] != fmt:
                        print(
                            f"[Format 衝突] {var}: "
                            f"{merged_formats[var]!r} vs {fmt!r}"
                        )
                else:
                    merged_formats[var] = fmt


    return (
        merged_column_labels,
        merged_value_labels,
        merged_missing_ranges,
        merged_formats
    )

column_labels, value_labels, missing_ranges, variable_formats = merge_metadata(
    [meta1, meta2, meta_sp]
)

# 合併後all檔
pyreadstat.write_sav(
    dfa,
    'dfa_merged1.sav',
    column_labels=column_labels,
    variable_value_labels=value_labels,
    missing_ranges=missing_ranges,
    variable_format=variable_formats
)

# 成功題s檔

