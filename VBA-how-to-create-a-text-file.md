<div>
<script src="https://gist.github.com/dingdalei/9e7b0d3000881ad482a67c3d2ff7569c.js"></script>
</div>

```VBA
<script src="https://gist.github.com/dingdalei/9e7b0d3000881ad482a67c3d2ff7569c.js"></script>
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
The CreateTextFile function takes 3 arguments.

1. First is the name of the file along with the complete path
1. Overwrite – Second (optional) argument indicates if an existing file can be overwritten. The value is True if the file can be overwritten; False if it can’t be overwritten. Default is false
1. Unicode – Third (optional) argument indicates whether the file is created as a Unicode or ASCII file. The value is True if the file is created as a Unicode file; False if it’s created as an ASCII file. Default is ASCII.
As we have specified overwritten as false, an error will be thrown if the file already exists (Error number 58). So, we are using error handling to check for this condition.

We can use the Write and WriteLine function to write to the file. As you can guess, the WriteLine function will take the cursor to the next line, while the Write function will not.

[Reference](http://software-solutions-online.com/vba-excel-writing-to-a-text-file/)

[Back](https://github.com/dingdalei/Basic/wiki/VBA%E5%AF%B9%E6%96%87%E6%9C%AC%E6%96%87%E4%BB%B6%E7%9A%84%E5%8A%A0%E5%B7%A5%E5%A4%84%E7%90%86)