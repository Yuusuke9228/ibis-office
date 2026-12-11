Attribute VB_Name = "JapaneseDatePictureParity"
Option Explicit

Public Sub ProbeJapaneseDatePictures()
    Debug.Print Format$(#4/30/2019#, "gggee"), Format$(#5/1/2019#, "gggee")
    Debug.Print Format$(#1/7/1989#, "ge"), Format$(#1/8/1989#, "ge")
    Debug.Print Format$(#12/24/1926#, "gge"), Format$(#12/25/1926#, "gge")
    Debug.Print Format$(#7/29/1912#, "ggge"), Format$(#7/30/1912#, "ggge")
    Debug.Print Format$(#4/3/2022#, "aaa aaaa oooo"), VBA.Format(#4/3/2022#, "ge (yyyy)")
    Debug.Print Format$(#4/3/2022#, "\g \e \a \o")
End Sub
