Welcome to the vba_module wiki!

２次元配列

    ' 配列の次元を入れ替え。
    array = Application.WorksheetFunction.Transpose(array)

多次元配列

    ' 多次元配列の一部要素の取得。
    array = Application.Index(array, 1)
