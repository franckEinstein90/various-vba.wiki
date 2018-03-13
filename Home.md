Welcome to the various-vba wiki!

`
Sub Button1_Click()
    Dim atomicTypeSet As IDataSet
    Set atomicTypeSet = New objDataSetExcelRange
    
    Dim processor As IDataProcessor
    Set processor = New IDataProcessor
    
    Dim matcher As New objMatcher
    Set matcher = New objMatcher
    Call matcher.addPattern("ABTy", "(.+)\.(.+)")
    With atomicTypeSet
        .read ("Sheet1\A5:A5")
        While Not .EOF
            'Debug.Print TypeName(matcher)
            'Debug.Print TypeName(atomicTypeSet)
            Call matcher.match(processor, .fieldValue("A"))
            .moveNext
        Wend
        .cl
    End With
    
End Sub`