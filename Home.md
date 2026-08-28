=TAKE(SORT(FILTER(CHOOSECOLS(DB_Delay!A:AB,1,2,3,4,5,6,7,8,28,27),(DB_Delay!A:A>=$B$1)*(DB_Delay!A:A<=$D$1)),9,-1),10)

