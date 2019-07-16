### サンプルコードの内容(ArrayListとDictionaryのデシリアライズ化)
JSON文字列からArrayList/Dictionary にデシリアライズ化が可能です。  
（UTF8ではないので厳密なJSON形式ではありませんが）
```
Sub desirialize_Sample()

    Dim row As IList
    Dim dic As IDictionary
    Dim Key As Variant

    Set row = JSON.ParseJSON("[{""Field01"":10, ""Field02"":20, ""Field03"":30}, {""Field01"":40, ""Field02"":50, ""Field03"":60}]")

    For Each dic In row
    
        For Each Key In dic.Keys
        
            Debug.Print Key
            Debug.Print dic.Item(Key)
        
        Next
    
    Next

End Sub
```

### 実行結果
```
Field01
 10 
Field02
 20 
Field03
 30 
Field01
 40 
Field02
 50 
Field03
 60 
```