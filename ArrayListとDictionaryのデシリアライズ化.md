### サンプルコードの内容(ArrayListとDictionaryのデシリアライズ化)
JSON文字列からArrayList/Dictionary にデシリアライズ化が可能です。  
（UTF8ではないので厳密なJSON形式ではありませんが）
```
Sub desirialize_Sample()

    Dim row As IList

    Set row = JSON.ParseJSON("[{""Field01"":10, ""Field02"":20, ""Field03"":30}, {""Field01"":40, ""Field02"":50, ""Field03"":60}]")

    Debug.Print row.ToString

End Sub
```

### 実行結果
```
[{"Field01":10, "Field02":20, "Field03":30}, {"Field01":40, "Field02":50, "Field03":60}]
```