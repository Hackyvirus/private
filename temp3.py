import pandas as pd

df1 = pd.DataFrame({'A': [1, 2, 3, 4, 5], 'B': [6, 7, 8, 9, 10]})
df2 = pd.DataFrame({'X': [11, 12, 13, 14, 15], 'Y': [16, 17, 18, 19, 20]})

df2.loc[0:4, 'Y'] = df1['B'].iloc[0:5].values
print(df2)