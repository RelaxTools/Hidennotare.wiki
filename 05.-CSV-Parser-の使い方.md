## RFC4180 (http://www.kasai.fm/wiki/rfc4180jp) 準拠のCSVパーサ

呼び出し方
```
Sub CsvParser_Sample()

    Dim strBuf As String
    Dim Row As Collection
    Dim Col As Collection
    Dim v As Variant
    strBuf = "1, Watanabe, Fukushima, 36, ""カンマがあっても,OK""" & vbCrLf & "2, satoh, chiba, 24, ""改行があっても" & vbLf & "OKやで"""

    Set Row = StringHelper.CsvParser(strBuf, True)

    For Each Col In Row
        For Each v In Col
            Debug.Print v
        Next
    Next

End Sub
```

イミディエイトウィンドウ
```
1
 Watanabe
 Fukushima
 36
 カンマがあっても,OK
2
 satoh
 chiba
 24
 改行があっても
OKやで
```