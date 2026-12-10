Option Explicit

Public Function fLike(ByVal rng As Range, ByVal match As Range) As Boolean
    Application Volatile
    Debug.Print ">" & rng.Text & "|" & match.Text & "<"
    fLike = rng.Text Like match.Text
End Function


Public Function fL() As Boolean
    Debug.Print "fL"
    fL = True
End Function
