VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisDocument"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Sub MarkAnswer()
    Dim para As Paragraph
    Dim answerText As String
    Dim answerChars As String
    Dim currentParagraphIndex As Long
    Dim i As Long
    Dim foundAnswers As Collection
    Dim rngSearch As Range
    Dim charIndex As Integer
    Dim currentChar As String
    
    currentParagraphIndex = 0
    Set foundAnswers = New Collection ' 初始化集合
    
    For Each para In ActiveDocument.Paragraphs
        currentParagraphIndex = currentParagraphIndex + 1
        
        ' 检测答案行
        If InStr(para.Range.Text, "答案：") > 0 Then
            answerText = Trim(para.Range.Text)
            ' 提取答案部分（去除"答案："前缀）
            answerChars = Mid(answerText, InStr(answerText, "答案：") + 3)
            ' 去除可能存在的空格和标点
            answerChars = Replace(answerChars, " ", "")
            answerChars = Replace(answerChars, "。", "")
            answerChars = Replace(answerChars, ".", "")
            answerChars = Replace(answerChars, "，", "")
            answerChars = Replace(answerChars, ",", "")
            
            ' 创建一个从当前段落到文档开头的搜索范围
            Set rngSearch = ActiveDocument.Range(ActiveDocument.Paragraphs(1).Range.Start, para.Range.Start)
            
            ' 遍历答案中的每个字符
            For charIndex = 1 To Len(answerChars)
                currentChar = Mid(answerChars, charIndex, 1)
                
                ' 反向遍历搜索范围内的段落
                For i = rngSearch.Paragraphs.Count To 1 Step -1
                    With rngSearch.Paragraphs(i)
                        ' 检查段落文本是否匹配选项模式
                        If .Range.Text Like "[A-Z][．.]*" Then
                            If Left(.Range.Text, 1) = currentChar Then
                                ' 设置文字颜色为红色
                                .Range.Font.Color = wdColorRed
                                ' 设置文本突出显示颜色为黄色
                                .Range.HighlightColorIndex = wdYellow ' 黄色高亮:cite[4]:cite[6]
                                foundAnswers.Add currentChar
                                Exit For
                            End If
                        End If
                        
                        ' 如果遇到新题号则停止向上搜索
                        If .Range.Text Like "#[．.]*" Then
                            Exit For
                        End If
                    End With
                Next i
            Next charIndex
            
            ' 检查是否所有答案都找到了对应的选项
            If foundAnswers.Count < Len(answerChars) Then
                Dim missingAnswers As String
                missingAnswers = ""
                For charIndex = 1 To Len(answerChars)
                    currentChar = Mid(answerChars, charIndex, 1)
                    If Not Contains(foundAnswers, currentChar) Then
                        missingAnswers = missingAnswers & currentChar & " "
                    End If
                Next charIndex
                

            End If
            
            ' 清空集合以备下一题使用
            Set foundAnswers = New Collection
        End If
    Next para
    
    MsgBox "答案标记完成！已同时设置文字颜色为红色和黄色高亮。"
End Sub

' 辅助函数：检查集合中是否包含某个值
Function Contains(col As Collection, val As String) As Boolean
    Dim item As Variant
    Contains = False
    For Each item In col
        If item = val Then
            Contains = True
            Exit Function
        End If
    Next item
End Function
