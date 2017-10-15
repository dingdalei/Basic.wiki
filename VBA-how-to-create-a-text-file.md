```VBA
Sub CreateTextFile()
 Dim fs As Object
 Dim stream As Object

 Set fs = CreateObject("Scripting.FileSystemObject")

 On Error GoTo fileexists
  Set stream = fs.CreateTextFile("e:\TextFile.txt", False, True)
  fileexists:
  If Err.Number = 58 Then
    MsgBox "File already Exists"
    'Your code here 
  Else
   stream.Write ("No new line character inserted")
   stream.WriteLine ("This will take the cursor to next line.")
   stream.Close
  End If
 On Error GoTo 0

End Sub
```