Option Explicit

' Example helper function
Public Sub ClearSelectionImages()
    Dim sh As InlineShape
    For Each sh In Selection.InlineShapes
        sh.Delete
    Next
End Sub
