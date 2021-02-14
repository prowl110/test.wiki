Private Function CollectionToArray(ByVal targetCollection As Collection) As Variant
 
    Dim resultArray()
    Dim arraySize
    Dim index
    Dim val
  
    ' 配列のサイズを取得する
    arraySize = targetCollection.Count
    ' 配列のサイズが0ではない場合
    If arraySize <> 0 Then
     
        ' 取得したサイズで配列を作成する
        arraySize = arraySize - 1
        ReDim resultArray(arraySize)
    End If
     
    ' indexの初期値を設定する
    index = 0
    For Each val In targetCollection
     
        resultArray(index) = val
        index = index + 1
 
    Next
  
    ' 戻り値に設定する
    CollectionToArray = resultArray
 
End Function