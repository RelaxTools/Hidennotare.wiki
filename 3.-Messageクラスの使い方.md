### サンプルコードの内容(Messageクラス)

Messageクラスの便利な点は、「\n」などの制御文字やプレースホルダが使えることです。

```
Sub Message_Sample()

    'Information メッセージ
    Message.Information "サンプルです。"

    '改行する場合
    Message.Information "サンプルです。\n改行も簡単に使えます。"

    'リプレースホルダを使用する場合
    Message.Information "サンプルです。{0}のだけでなく{1}もある", "金", "名誉"
    
    'ステータスバー
    Message.StatusBar "サンプルです。{0}のだけでなく{1}もある", "金", "名誉"
    
    'リプレースホルダの文字列を返却
    Debug.Print Message.PlaceHolder("サンプルです。{0}のだけでなく{1}もある", "金", "名誉")

End Sub
```
### 実行結果１

![Message01の内容](./image/Message01.png)

### 実行結果２

![Message02の内容](./image/Message02.png)

### 実行結果３

![Message03の内容](./image/Message03.png)

### 実行結果４

![Message04の内容](./image/Message04.png)

### 実行結果５

```
サンプルです。金のだけでなく名誉もある
```