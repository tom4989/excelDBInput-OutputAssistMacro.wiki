# cls設定値シートの利用方法

## 初期化

```vb
Dim obj設定値シート As Object

Set obj設定値シート = New cls設定値シート
obj設定値シート.ロード

' "★設定値"シート以外を対象にする場合
' obj設定値シート.ロード ("設定値シート名")

```

## 設定値の取得

### 階層なし

#### 単項目

|キー|値|
|---|---|
|key|value|

```vb
Dim txtValue As String
txtValue = obj設定値シート.設定値リスト.Item("key")
```
#### リスト

|キー|値|
|---|---|
|key|value1|
|key|value2|

```vb
Dim varValue As Variant
varValue = obj設定値シート.設定値リスト.Item("key")
```

### 階層あり

#### 単項目

|グループ|キー|値|
|---|---|---|
|group|key|value|

```vb
' Dictionary型
Dim objGroup As Object
Set objGroup = obj設定値シート.設定値リスト.Item("group")

Dim varKeys As Variant
varKeys = objGroup.Keys

Dim varValue As String
varValue = obj設定値シート.設定値リスト.Item("group").Item(varKeys(0))
```

#### リスト

|グループ|キー|値|
|---|---|---|
|group|key|value1|
|group|key|value2|

```vb
' Dictionary型
Dim objGroup As Object
Set objGroup = obj設定値シート.設定値リスト.Item("group")

Dim varKeys As Variant
varKeys = objGroup.Keys

Dim varValue As Variant
varValue = obj設定値シート.設定値リスト.Item("group").Item(varKeys(0))
```

