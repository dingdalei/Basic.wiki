# Example 1, Write One Line of Data to Text File:

The example below creates a text file at the location “D:Temp” under the name “Test.txt” and writes the value in cell A1 in the first line of the text file:

```VBA
Sub Example1()
  Open "D:TempTest.txt" For Output As #1
  Write #1, Cells(1, 1)
  Close #1
End Sub 
```
The first line checks if the file “D:TempTest.txt” exists. If it doesn’t it will create a file named “Test.txt” at the location ” D:Temp”. If it does exist it will overwrite the file.

```VBA
Open "D:TempTest.txt" For Output As #1
```

In our example the file does not exist, therefore a new file is created:

It has 3 parts:

* “D:TempTest.txt”: Specifies the full path of the file.

* Output: Specifies that this file is for writing to. This is opposed to the value Input used in the article Excel VBA, Reading Text Files

* #1: This could be any number between #1 and #511. Whatever number is chosen here should be used in the rest of the program to reference this file.

The next line prints the data in cell A1 to the first line of the text file:

```VBA
Write #1, Cells(1, 1)
```

The last line of code closes the file that has the reference #1:
```VBA
Close #1
```
Had we chosen another number when opening the file, we would have had to choose the same number here when closing it. 
Always remember to close the file at the end of your code. Closing the file does the following:

* Saves the data written to the file.
* Allows other programs to modify the file.
* If the file is not closed, you will not be able to reopen it using another number index.


[Reference](http://software-solutions-online.com/vba-excel-writing-to-a-text-file/)

[Back](https://github.com/dingdalei/Basic/wiki/%E6%96%87%E4%BB%B6%E5%8A%A0%E5%B7%A5%E4%B8%8E%E5%A4%84%E7%90%86)