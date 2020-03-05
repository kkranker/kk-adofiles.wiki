#summary Microsoft Excel macro to 'Paste as Values' and other MS Office macros
#labels Featured,Excel,Word,VBA,macro,paste-values
#sidebar TableOfContents

<wiki:toc max_depth="2" />

=Microsoft Excel - Macro to 'Paste as Values' or 'Paste as Unformatted Text'=
Here is Visual Basic code to use in Microsoft Excel.  Here's the idea: once you have something in your clipboard, I use Control-Shift-V to paste the clipboard contents into my spreadsheet as unformatted text. 

Assume there is something in the clipboard.
  # The code will first try to "Paste as Values." If you have Excel cells copied, it will paste the cells as if you had selected Edit -> Paste Special -> Values -> OK. 
  # If there is an error (e.g. you had hit Copy in another program) it will then try to "Paste as Unformatted Text."  If there is text in your clipboard, it will paste the cells as if you had selected Edit -> Paste Special -> Text -> OK.
  # If that doesn't work (e.g. you are trying to paste a .jpeg image), it will display the error messages you just generated.
  # To install the code.  Just create a new macro (Tools -> Macros ).  Assign it to the keyboard command you wish.  Ideally, you would create the macro in the Personal.xls file so the command is available whenever you open excel.  If you don't know about Excel Macros, just google "Excel Macros."  Paste in the following text and save:

{{{
Sub PasteAsText()
' PasteAsText Macro
' Macro by Keith Kranker 3/4/2008 - Paste Values or Paste as Text
' Keyboard Shortcut: Ctrl+Shift+V

 Dim ErrorRecord1 As Long
 Dim ErrorRecord2 As String

 On Error Resume Next
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
 If Err.Number <> 0 Then
    ErrorRecord1 = Err.Number
    ErrorRecord2 = Err.Description
    On Error Resume Next
    ActiveSheet.PasteSpecial Format:="Text", Link:=False, DisplayAsIcon:=False
    If Err.Number <> 0 Then
        MsgBox "Error Pasting Text:" _
            & Chr(10) & "- Error #" & ErrorRecord1 & " " & ErrorRecord2 _
            & Chr(10) & "- Error #" & Err.Number & " " & Err.Description
        ErrorRecord = 0
    End If
 End If
 'To Clear Clipboard, uncomment next line
 'Application.CutCopyMode = False
End Sub
}}}


There is one drawback to this method: Running a macro will erase your Undo (Ctrl-Z) history. 

=Microsoft Word=
For Microsoft Word, the code is only slightly different:

{{{
Sub Paste_unformatted()
' Paste_unformatted Macro
' Macro 2/1/2008 by Keith Kranker
'
On Error Resume Next
    Selection.PasteAndFormat (wdFormatPlainText)
    If Err.Number <> 0 Then
        MsgBox "Error Pasting Text:" _
            & Chr(10) & "- Error #" & Err.Number & " " & Err.Description
        ErrorRecord = 0
    End If
End Sub
}}}


= Other Stuff = 

== Excel comments ==

Reset the size & location of comments in excel:

{{{
Sub Comments_Reset_Size_Loc()
	' source: http://www.contextures.com/xlcomments03.html
    Dim c  As Object
    For Each c In ActiveSheet.Comments
        c.Shape.Top = c.Parent.Top + 5
        c.Shape.Left = c.Parent.Offset(0, 1).Left + 5
        c.Shape.TextFrame.AutoSize = True
        If c.Shape.Width > 175 Then
            lArea = c.Shape.Width * c.Shape.Height
            c.Shape.Width = 144
            c.Shape.Height = (lArea / 144) * 1.2
      End If
    Next c
End Sub
}}}

Turn on comments in Excel (show comments)

{{{
Sub Comments_On()
    ' source http://www.contextures.com/xlcomments03.html
    Dim c As Comment
    For Each c In ActiveSheet.Comments
      c.Visible = True
    Next
End Sub
}}}

Turn off comments in Excel (hide comments)

{{{
Sub Comments_Off()
'www.contextures.com\xlcomments03.html
'shows all comments on the active sheet
Dim c As Comment
For Each c In ActiveSheet.Comments
  c.Visible = False
Next
End Sub
}}}

==outlook:  for got to attach file to an email?  ==


This Outlook macro will politely remind you to attach a file if it finds the word "attach" in your email and no actual attached file.
Adding a macro to Outlook is easy. Just copy everything below starting with "Private Sub" through "End Sub." In Outlook, select the "Tools / Macro / Visual Basic Editor" menu option. You may need to expand the project by clicking the plus signs under Project1 until you see ThisOutlookSession, and double-click it. Click into the big white empty page and hit Paste.
Click Save and you'll be all set. If you've previously disabled macros you'll need to enable them.

from http://mark.bird.googlepages.com/home

{{{
Private Sub Application_ItemSend(ByVal Item As Object, Cancel As Boolean)
' source: http://mark.bird.googlepages.com/home:
Dim m As Variant
Dim strBody As String
Dim intIn As Long
Dim intAttachCount As Integer, intStandardAttachCount As Integer
On Error GoTo handleError
'Edit the following line if you have a signature on your email that includes images or other files. Make intStandardAttachCount equal the number of files in your signature.
intStandardAttachCount = 0
strBody = LCase(Item.Body)
intIn = InStr(1, strBody, "original message")
If intIn = 0 Then intIn = Len(strBody)
intIn = InStr(1, Left(strBody, intIn), "attach")
intAttachCount = Item.Attachments.Count
If intIn > 0 And intAttachCount <= intStandardAttachCount Then
    m = MsgBox("It appears that you mean to send an attachment," & vbCrLf & "but there is no attachment to this message." & vbCrLf & vbCrLf & "Do you still want to send?", vbQuestion + vbYesNo + vbMsgBoxSetForeground)
    If m = vbNo Then Cancel = True
End If

handleError:
If Err.Number <> 0 Then
    MsgBox "Outlook Attachment Reminder Error: " & Err.Description, vbExclamation, "Outlook Attachment Reminder Error"
End If
End Sub

}}}


#summary How to make a site like this.
#labels Featured,Stata,Mercurial,usersite
#sidebar TableOfContents

Here's what I did to make this site. 

I assume you have Stata and Mercurial/TortoiseHg.

  # Create new project on http://code.google.com  (In my case, http://code.google.com/p/kk-adofiles/)
  # Initialize project on my computer.
{{{
 cd C:\Projects\code.google.com\
 hg init kk-adofiles
}}}
  # Run my -pub2web- program from Stata
{{{
. pub2web pub2web memmax did3 <other packages> ///
    using "C:\Projects\code.google.com\kk-adofiles" ///
    , replace author("Keith Kranker") ///
    intro("Programs by Keith Kranker, Ph.D. Candidate, Department of Economics, University of Maryland ")
}}}
  # Commit repository and push
{{{
 hg add 
 hg commit -m"My message"
 hg push https://kk-adofiles.googlecode.com/hg/kk-adofiles 
}}}
  # Optional: Add project description and wiki pages at code.google.com 

#summary Programs I have found useful for one thing or another
#labels Featured,Stata,Mercurial,Notepad++,Jungledisk
#sidebar TableOfContents

=Workflow=

Aside from Econometrics packages (R, Stata, SAS, Matlab, etc.), spreadsheets, and word processing,
these three programs are at the heart of what I do every day. I never close Notepad++ or the TortoiseHG workbench.   

  * *[http://notepad-plus.sourceforge.net  Notepad++]* - A good Text Editor.  Better than Stata's built-in editor.  (see [http://code.google.com/p/notepad-stats-integration/ my notes] on how to use with Stata)
  * *[http://mercurial.selenic.com/ Mercurial]* and *[http://tortoisehg.bitbucket.org/ TortoiseHG]* - Revision control.  Essential.  Easily track every stage of your research.  It's also fantastic for working with coauthors. `*` 
  * *Online backup* - This is an essential investment for any graduate student, or anyone else. This has saved me multiple from computer problems and my own mistakes.
      * [http://www.jungledisk.com  Jungledisk] - backup to Amazon S3. 
	  * I keep copies of all Mercrial repositories online.  Every time I commit, my work gets pushed to other computers for backup.  You can use your own server and/or keep copies on private (free) repositories like [http://bitbucket.com bitbucket] 


== Utilities ==

These are programs I have found useful for one thing or another. 

  * [http://www.autoitscript.com/  AutoIt] - Automate anything in Windows
  * [http://csved.sjfrancke.nl/  CSVed] - CSV file editor
  * [http://drupal.org  Drupal] - Website CMS
  * [http://www.idiotsdelight.net/minitrue/  MiniTrue] - Text file utility (including find/replace) from command line
  * [http://www.eset.com  Nod32] - Antivirus
  * [http://sourceforge.net/projects/pdfcreator/  PDF Creator] - PDF Distiller
  * [http://www.winscp.net/  WinSCP] - SFTP client using SSH
  * [http://www.zotero.org/  Zotero] - Research tool in Firefox, bibliography and citation manager

Other helpful lists include the AEA's [http://www.rfe.org/ Resources for Economists (RFE)] and Alan Isaac's [http://econpy.googlecode.com/svn/trunk/software4econ.xhtml Software for Economists] page.


`*`[http://git-scm.com/ Git] is similar to Mercurial. It is a little more like a Swiss-army knife. Mercurial is eassier to use for simple projects with only a few authors. That said, it's not a big deal to use both.