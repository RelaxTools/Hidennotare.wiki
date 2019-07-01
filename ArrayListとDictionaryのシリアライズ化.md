### サンプルコードの内容(ArrayListとDictionaryのシリアライズ化)
ArrayList/Dictionary でシリアライズ化（JSON形式）に変換が可能です。  
（UTF8に変換しないので厳密なJSON形式ではありませんが）
```
Sub Serialize_Sample()

    Dim row As IList
    Dim col As IDictionary
    
    Set row = New ArrayList
    
    Set col = New Dictionary
    
    col.Add "Field01", 10
    col.Add "Field02", 20
    col.Add "Field03", 30

    row.Add col

    Set col = New Dictionary
    col.Add "Field01", 40
    col.Add "Field02", 50
    col.Add "Field03", 60

    row.Add col
    
    Debug.Print row.ToString

End Sub
```

### 実行結果
```
[{"Field01":10, "Field02":20, "Field03":30}, {"Field01":40, "Field02":50, "Field03":60}]
```