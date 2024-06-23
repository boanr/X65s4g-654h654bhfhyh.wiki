== ActiveCell.End(xlDown) 方法及相關衍生 ==
=== 方法介紹 ===
* '''ActiveCell.End(xlDown)'''
  * 說明：在當前活動單元格開始的位置向下移動，直到遇到空白單元格或工作表的末尾。
  * 用法：
    <code>
    Dim rng As Range
    Set rng = ActiveCell.End(xlDown)
    </code>
  * 注意：`xlDown` 是 Excel 中的一個常數，表示向下移動的方向。這個方法常用於查找連續非空單元格的範圍。

=== 衍生用法 ===
* '''向其他方向移動'''
  * `ActiveCell.End(xlUp)`: 向上移動，直到遇到空白單元格或工作表的邊界。
  * `ActiveCell.End(xlToRight)`: 向右移動，直到遇到空白單元格或工作表的邊界。
  * `ActiveCell.End(xlToLeft)`: 向左移動，直到遇到空白單元格或工作表的邊界。
  * 可以根據具體需求選擇不同的移動方向，這些常數在 Excel 中已經定義好，分別對應不同的移動方向。

=== 示例 ===
'''示例 1: 使用 ActiveCell.End(xlDown) 查找範圍'''
<code>
Sub FindRangeDown()
    Dim rng As Range
    Set rng = ActiveCell.End(xlDown)
    MsgBox "找到的範圍是：" & rng.Address
End Sub
</code>

'''示例 2: 使用 ActiveCell.End(xlToRight) 查找範圍'''
<code>
Sub FindRangeToRight()
    Dim rng As Range
    Set rng = ActiveCell.End(xlToRight)
    MsgBox "找到的範圍是：" & rng.Address
End Sub
</code>

這些筆記包括了 `ActiveCell.End(xlDown)` 方法及其在不同方向上的衍生用法的基本介紹、語法和示例，適合用於 MediaWiki 格式的文檔。
