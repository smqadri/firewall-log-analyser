VERSION 5.00
Begin VB.Form LogAnalyserM 
   Appearance      =   0  'Flat
   AutoRedraw      =   -1  'True
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   0  'None
   Caption         =   "LogAnalyser - Developed by SCS"
   ClientHeight    =   5115
   ClientLeft      =   105
   ClientTop       =   105
   ClientWidth     =   10170
   Icon            =   "LogAnalyserM.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   Picture         =   "LogAnalyserM.frx":08CA
   ScaleHeight     =   5115
   ScaleWidth      =   10170
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtAccessDB 
      Appearance      =   0  'Flat
      Height          =   330
      Left            =   105
      Locked          =   -1  'True
      TabIndex        =   36
      Top             =   3675
      Width           =   2910
   End
   Begin VB.CheckBox Check1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Policy ID"
      ForeColor       =   &H80000008&
      Height          =   195
      Index           =   12
      Left            =   3315
      TabIndex        =   14
      Top             =   1875
      Value           =   1  'Checked
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Device ID"
      ForeColor       =   &H80000008&
      Height          =   195
      Index           =   11
      Left            =   3315
      TabIndex        =   13
      Top             =   1635
      Value           =   1  'Checked
      Width           =   195
   End
   Begin VB.Data dc1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   3645
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "logs"
      Top             =   4170
      Visible         =   0   'False
      Width           =   2130
   End
   Begin VB.CheckBox Check1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Port"
      ForeColor       =   &H80000008&
      Height          =   195
      Index           =   10
      Left            =   4905
      TabIndex        =   12
      Top             =   2850
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Translated IP"
      ForeColor       =   &H80000008&
      Height          =   195
      Index           =   9
      Left            =   4905
      TabIndex        =   11
      Top             =   2625
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Dst Port"
      ForeColor       =   &H80000008&
      Height          =   195
      Index           =   8
      Left            =   4905
      TabIndex        =   10
      Top             =   2385
      Value           =   1  'Checked
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Src Port"
      ForeColor       =   &H80000008&
      Height          =   195
      Index           =   7
      Left            =   4905
      TabIndex        =   9
      Top             =   2145
      Value           =   1  'Checked
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Dst IP"
      ForeColor       =   &H80000008&
      Height          =   195
      Index           =   6
      Left            =   4905
      TabIndex        =   8
      Top             =   1905
      Value           =   1  'Checked
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Src IP"
      ForeColor       =   &H80000008&
      Height          =   195
      Index           =   5
      Left            =   4905
      TabIndex        =   7
      Top             =   1665
      Value           =   1  'Checked
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Action"
      ForeColor       =   &H80000008&
      Height          =   195
      Index           =   4
      Left            =   3315
      TabIndex        =   6
      Top             =   3075
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Dst Zone"
      ForeColor       =   &H80000008&
      Height          =   195
      Index           =   3
      Left            =   3315
      TabIndex        =   5
      Top             =   2835
      Value           =   1  'Checked
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Src Zone"
      ForeColor       =   &H80000008&
      Height          =   195
      Index           =   2
      Left            =   3315
      TabIndex        =   4
      Top             =   2595
      Value           =   1  'Checked
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Proto"
      ForeColor       =   &H80000008&
      Height          =   195
      Index           =   1
      Left            =   3315
      TabIndex        =   3
      Top             =   2340
      Value           =   1  'Checked
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Service"
      ForeColor       =   &H80000008&
      Height          =   195
      Index           =   0
      Left            =   3315
      TabIndex        =   2
      Top             =   2115
      Value           =   1  'Checked
      Width           =   195
   End
   Begin VB.TextBox txtTextDB 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   120
      TabIndex        =   0
      Top             =   1635
      Width           =   2910
   End
   Begin VB.Label lblReport 
      BackStyle       =   0  'Transparent
      Height          =   435
      Left            =   8895
      TabIndex        =   35
      Top             =   4050
      Width           =   930
   End
   Begin VB.Label lblDBSelect 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      ForeColor       =   &H80000008&
      Height          =   450
      Left            =   2040
      TabIndex        =   34
      Top             =   4080
      Width           =   915
   End
   Begin VB.Label Label15 
      BackStyle       =   0  'Transparent
      Caption         =   "RAM:     512 MB/204 MB Free"
      Height          =   210
      Left            =   6540
      TabIndex        =   33
      Top             =   2040
      Width           =   3210
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "CPU:     Pentium® III @ 995 MHz"
      Height          =   225
      Left            =   6540
      TabIndex        =   32
      Top             =   1665
      Width           =   3165
   End
   Begin VB.Label lblExit 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      ForeColor       =   &H80000008&
      Height          =   435
      Left            =   8175
      TabIndex        =   31
      Top             =   4650
      Width           =   1905
   End
   Begin VB.Label lblAnalyse 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      ForeColor       =   &H80000008&
      Height          =   450
      Left            =   105
      TabIndex        =   30
      Top             =   4650
      Width           =   3240
   End
   Begin VB.Label lblLogSelect 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      ForeColor       =   &H80000008&
      Height          =   405
      Left            =   2025
      TabIndex        =   29
      Top             =   2655
      Width           =   930
   End
   Begin VB.Label lblAbout 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      ForeColor       =   &H80000008&
      Height          =   480
      Left            =   8850
      TabIndex        =   28
      Top             =   2580
      Width           =   960
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Port"
      Height          =   210
      Left            =   5250
      TabIndex        =   27
      Top             =   2850
      Width           =   945
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Translated IP"
      Height          =   225
      Left            =   5235
      TabIndex        =   26
      Top             =   2640
      Width           =   1035
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Dst Port"
      Height          =   225
      Left            =   5235
      TabIndex        =   25
      Top             =   2400
      Width           =   810
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Src Port"
      Height          =   225
      Left            =   5235
      TabIndex        =   24
      Top             =   2160
      Width           =   885
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Dst IP"
      Height          =   255
      Left            =   5235
      TabIndex        =   23
      Top             =   1920
      Width           =   960
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Src IP"
      Height          =   225
      Left            =   5220
      TabIndex        =   22
      Top             =   1665
      Width           =   945
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Action"
      Height          =   225
      Left            =   3645
      TabIndex        =   21
      Top             =   3075
      Width           =   885
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Dst Zone"
      Height          =   240
      Left            =   3615
      TabIndex        =   20
      Top             =   2835
      Width           =   945
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Src Zone"
      Height          =   210
      Left            =   3615
      TabIndex        =   19
      Top             =   2595
      Width           =   900
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Proto"
      Height          =   225
      Left            =   3615
      TabIndex        =   18
      Top             =   2355
      Width           =   930
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Service"
      Height          =   240
      Left            =   3615
      TabIndex        =   17
      Top             =   2115
      Width           =   930
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Policy ID"
      Height          =   240
      Left            =   3615
      TabIndex        =   16
      Top             =   1890
      Width           =   870
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Device ID"
      Height          =   210
      Left            =   3615
      TabIndex        =   15
      Top             =   1635
      Width           =   945
   End
   Begin VB.Label lblDaisy 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Results not available. Click on the analyse button to see results here."
      ForeColor       =   &H80000008&
      Height          =   465
      Left            =   6495
      TabIndex        =   1
      Top             =   3615
      Width           =   3600
      WordWrap        =   -1  'True
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Visible         =   0   'False
      Begin VB.Menu mnuExit 
         Caption         =   "E&xit"
      End
   End
   Begin VB.Menu mnuHelp 
      Caption         =   "&Help"
      NegotiatePosition=   3  'Right
      Visible         =   0   'False
      Begin VB.Menu mnuAbout 
         Caption         =   "&About"
      End
   End
End
Attribute VB_Name = "LogAnalyserM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim startTime
    Dim endTime
    Dim wrkTime
    Dim totTime
    Dim Seconds
    Dim Minutes
    Dim Hours
    Dim wrkRecords As Long
    Dim fieldCount As Integer
    
    
    ' Variables for Database Fields
    Dim deviceid_field
    Dim policyid_field
    Dim service_field
    Dim proto_field
    Dim srczone_field
    Dim dstzone_field
    Dim fwaction_field
    Dim srcip_field
    Dim dstip_field
    Dim srcport_field
    Dim dstport_field
    Dim tranip_field
    Dim tranport_field


Private Sub Form_Load()
    'On Error Resume Next

txtTextDB.Text = App.Path & "\fw1.txt"
dc1.DatabaseName = App.Path & "\LogAnalyser97.mdb"
txtAccessDB.Text = dc1.DatabaseName
' Assignments for Database Fields
    deviceid_field = "device_id"
    policyid_field = "policy_id"
    service_field = "service"
    proto_field = "protocol"
    srczone_field = "src_zone"
    dstzone_field = "dst_zone"
    fwaction_field = "action"
    srcip_field = "src_ip"
    dstip_field = "dst_ip"
    srcport_field = "src_port"
    dstport_field = "dst_port"
    tranip_field = "trans_ip"
    tranport_field = "trans_port"




End Sub



Public Function ChooseFile(argTop As Single, argLeft As Single, argFile As String) As Boolean
'
'  Choose a File using the Common Dialog on the Form frmPxcM
    ChooseFile = False
    On Error Resume Next
    LogAnalyserCD.Left = argLeft + 240
    LogAnalyserCD.Top = argTop + 240
    LogAnalyserCD!CMDialog1.CancelError = True
    On Error GoTo ChooseFileError
    LogAnalyserCD!CMDialog1.Filter = "All Files (*.*)|*.*|Log Files (*.log, *.txt)|*.log; *.txt"
    LogAnalyserCD!CMDialog1.FilterIndex = 2
    LogAnalyserCD!CMDialog1.Flags = &H4&
    LogAnalyserCD!CMDialog1.DefaultExt = "log"
    LogAnalyserCD!CMDialog1.ShowOpen
    argFile = LogAnalyserCD!CMDialog1.FileName
    Unload LogAnalyserCD
    ChooseFile = True
    Exit Function
ChooseFileError:
    Unload LogAnalyserCD
    Exit Function
End Function

Public Function ConvertLogtoCSV() As Integer

'
'  Converts the log file to a CSV file
    Dim wrkError As String
    Dim wrkString As String
    Dim wrkInput As String
    Dim wrkWork As String
    Dim wrkLength As Long
    Dim wrkInputFile As String
    Dim wrkOutputFile As String
    Dim wrkPosition As Long
    Dim wrkPositionMain As Long
    Dim wrkLine As String
    Dim wrkLineNumber As Long
    Dim wrkService As String
    Dim wrkDate As String
    Dim wrkControl As String
    Dim wrkBrowser As String
    Dim wrkUser As String
    Dim wrkBracket As Integer
    Dim wrkOutput As String
    Dim wrkInputPosition As Long
    Dim startTime
    Dim endTime

' Variables for Analysed Values
    Dim deviceid
    Dim policyid
    Dim service
    Dim proto
    Dim srczone
    Dim dstzone
    Dim fwaction
    Dim srcip
    Dim dstip
    Dim srcport
    Dim dstport
    Dim tranip
    Dim tranport

'dc1.Recordset.EditMode


'  Set up Return and Error
    On Error Resume Next
    ConvertLogtoCSV = False
'
'  Check Log File exists
    lblDaisy.Caption = "Opening Log File"
    DoEvents
    wrkInputFile = Trim$(txtTextDB.Text)

'  Read the file into wrkInput
    wrkLength = FileLen(wrkInputFile)
    If (OpenFileInput(wrkInputFile, wrkError) = False) Then
        MsgBox wrkError
        Exit Function
    End If
    lblDaisy.Caption = "Analysing Log File... Please Wait... "
    DoEvents
    wrkInput = Input(wrkLength, 1)
    JMCloseFile 1


        wrkString = ""
        wrkPosition = 0
        wrkLineNumber = 0
        wrkInputPosition = 1
            
  Do
            If (Len(wrkString) < 2000) Then
                wrkString = wrkString & Mid$(wrkInput, wrkInputPosition, 10000)
                wrkInputPosition = wrkInputPosition + 10000
            End If

'  Extract First Record from wrkString and place in wrkLine
            wrkPositionMain = InStr(1, wrkString, vbCrLf, 1)
            If (wrkPositionMain = 0) Then
                'wrkLine = TrimControl(wrkString)
                wrkString = ""
                Exit Do
            Else
                wrkLine = TrimControl(Left$(wrkString, wrkPositionMain - 1))
                wrkString = Mid$(wrkString, wrkPositionMain + 4)
            End If
            
            
            deviceid = ""
            policyid = ""
            service = ""
            proto = ""
            srczone = ""
            dstzone = ""
            fwaction = ""
            srcip = ""
            dstip = ""
            srcport = ""
            dstport = ""
            tranip = ""
            tranport = ""


'   Check the Working Line
            wrkPosition = InStr(wrkLine, " service=")
            If (wrkPosition = 0) Then GoTo NextLoop


' Add new record in the database

dc1.Recordset.AddNew
            
'  Extract and Decode Service

If Check1(0).Value = 1 Then
            wrkPosition = InStr(wrkLine, " service=")
            If (wrkPosition = 0) Then GoTo NextLoop
            wrkService = Trim$(Mid$(wrkLine, wrkPosition + 9))
            wrkPosition = InStr(wrkService, "proto=")
            service = Trim$(Left$(wrkService, wrkPosition - 1))
            dc1.Recordset.Fields(service_field).Value = service

End If

'  Extract and Decode Proto
If Check1(1).Value = 1 Then
            wrkPosition = InStr(wrkLine, " proto=")
            'If (wrkPosition = 0) Then GoTo NextLoop
            wrkService = Trim$(Mid$(wrkLine, wrkPosition + 7))
            wrkPosition = InStr(wrkService, "src zone=")
            proto = Trim$(Left$(wrkService, wrkPosition - 1))
            dc1.Recordset.Fields(proto_field).Value = proto
End If

'  Extract and Decode srczone
If Check1(2).Value = 1 Then
            wrkPosition = InStr(wrkLine, " src zone=")
            'If (wrkPosition = 0) Then GoTo NextLoop
            wrkService = Trim$(Mid$(wrkLine, wrkPosition + 10))
            wrkPosition = InStr(wrkService, "dst zone=")
            srczone = Trim$(Left$(wrkService, wrkPosition - 1))
            dc1.Recordset.Fields(srczone_field).Value = srczone
            
End If

'  Extract and Decode dstzone
If Check1(3).Value = 1 Then
            wrkPosition = InStr(wrkLine, " dst zone=")
            'If (wrkPosition = 0) Then GoTo NextLoop
            wrkService = Trim$(Mid$(wrkLine, wrkPosition + 10))
            wrkPosition = InStr(wrkService, "action=")
            dstzone = Trim$(Left$(wrkService, wrkPosition - 1))
            dc1.Recordset.Fields(dstzone_field).Value = dstzone
End If

'  Extract and Decode fwaction
If Check1(4).Value = 1 Then
            wrkPosition = InStr(wrkLine, " action=")
            'If (wrkPosition = 0) Then GoTo NextLoop
            wrkService = Trim$(Mid$(wrkLine, wrkPosition + 8))
            wrkPosition = InStr(wrkService, "sent=")
            fwaction = Trim$(Left$(wrkService, wrkPosition - 1))
            dc1.Recordset.Fields(fwaction_field).Value = fwaction
End If

'  Extract and Decode srcip
If Check1(5).Value = 1 Then
            wrkPosition = InStr(wrkLine, " src=")
            'If (wrkPosition = 0) Then GoTo NextLoop
            wrkService = Trim$(Mid$(wrkLine, wrkPosition + 5))
            wrkPosition = InStr(wrkService, "dst=")
            srcip = Trim$(Left$(wrkService, wrkPosition - 1))
            dc1.Recordset.Fields(srcip_field).Value = srcip
End If

'  Extract and Decode dstip
If Check1(6).Value = 1 Then
            wrkPosition = InStr(wrkLine, " dst=")
            'If (wrkPosition = 0) Then GoTo NextLoop
            wrkService = Trim$(Mid$(wrkLine, wrkPosition + 5))
            wrkPosition = InStr(wrkService, "src_port=")
            dstip = Trim$(Left$(wrkService, wrkPosition - 1))
            dc1.Recordset.Fields(dstip_field).Value = dstip
End If

'  Extract and Decode srcport
If Check1(7).Value = 1 Then
            wrkPosition = InStr(wrkLine, " src_port=")
            'If (wrkPosition = 0) Then GoTo NextLoop
            wrkService = Trim$(Mid$(wrkLine, wrkPosition + 10))
            wrkPosition = InStr(wrkService, "dst_port=")
            srcport = Trim$(Left$(wrkService, wrkPosition - 1))
            dc1.Recordset.Fields(srcport_field).Value = srcport
End If

'  Extract and Decode dstport
If Check1(8).Value = 1 Then
            wrkPosition = InStr(wrkLine, " dst_port=")
            'If (wrkPosition = 0) Then GoTo NextLoop
            wrkService = Trim$(Mid$(wrkLine, wrkPosition + 10))
            wrkPosition = InStr(wrkService, "translated ip=")
            dstport = Trim$(Left$(wrkService, wrkPosition - 1))
            dc1.Recordset.Fields(dstport_field).Value = dstport
End If

'  Extract and Decode tranip
If Check1(9).Value = 1 Then
            wrkPosition = InStr(wrkLine, " translated ip=")
            'If (wrkPosition = 0) Then GoTo NextLoop
            wrkService = Trim$(Mid$(wrkLine, wrkPosition + 15))
            wrkPosition = InStr(wrkService, "port=")
            tranip = Trim$(Left$(wrkService, wrkPosition - 1))
            dc1.Recordset.Fields(tranip_field).Value = tranip
End If

'  Extract and Decode tranport
If Check1(10).Value = 1 Then
            wrkPosition = InStr(wrkLine, " port=")
            'If (wrkPosition = 0) Then GoTo NextLoop
            wrkService = Trim$(Mid$(wrkLine, wrkPosition + 6))
            wrkPosition = InStr(wrkService, "<000>")
            tranport = Trim$(Left$(wrkService, wrkPosition - 1))
            dc1.Recordset.Fields(tranport_field).Value = tranport
End If


'  Extract and Decode device_id
If Check1(11).Value = 1 Then
            wrkPosition = InStr(wrkLine, " device_id=")
            'If (wrkPosition = 0) Then GoTo NextLoop
            wrkService = Trim$(Mid$(wrkLine, wrkPosition + 11))
            wrkPosition = InStr(wrkService, "system-notification")
            deviceid = Trim$(Left$(wrkService, wrkPosition - 1))
            dc1.Recordset.Fields(deviceid_field).Value = deviceid
End If

'  Extract and Decode policy_id
If Check1(12).Value = 1 Then
            wrkPosition = InStr(wrkLine, " policy_id=")
            'If (wrkPosition = 0) Then GoTo NextLoop
            wrkService = Trim$(Mid$(wrkLine, wrkPosition + 11))
            wrkPosition = InStr(wrkService, "service=")
            policyid = Trim$(Left$(wrkService, wrkPosition - 1))
            dc1.Recordset.Fields(policyid_field).Value = policyid
End If
            'MsgBox service & " " & proto & " " & srczone & " " & dstzone & " " & fwaction & " " & srcip & " " & dstip & " " & srcport & " " & dstport & " " & tranip & " " & tranport
            
            
'Update Database

            dc1.Recordset.Update
            
            
            
            If (wrkLine = "") Then Exit Do
            'MsgBox wrkLine
            
            wrkRecords = wrkRecords + 1
            
NextLoop:
    Loop
    
'Save Database

    dc1.Recordset.Save

    ConvertLogtoCSV = True
    'MsgBox wrkRecords

End Function


Public Function TrimControl(argString As String) As String
'
'  Removes Control Characters from both ends of a string
    Dim wrkString As String
    Dim wrkLength As Long
    On Error Resume Next
    wrkString = Trim$(argString)
    TrimControl = ""
    Do
        Select Case Asc(Left$(wrkString, 1))
        Case 0 To 32
            If (Len(wrkString) <= 1) Then Exit Function
            wrkString = Mid$(wrkString, 2)
        Case Else
            Exit Do
        End Select
    Loop
    Do
        Select Case Asc(Right$(wrkString, 1))
        Case 0 To 32
            wrkLength = Len(wrkString)
            If (wrkLength <= 1) Then Exit Function
            wrkString = Left$(wrkString, wrkLength - 1)
        Case Else
            Exit Do
        End Select
    Loop
    TrimControl = wrkString
End Function

Public Function OpenFileInput(argFile As String, argError As String) As Integer
'
'  Opens a File for Input
    On Error Resume Next
    OpenFileInput = False
    On Error GoTo OpenFileInput_Error
    Open argFile For Binary As #1
    OpenFileInput = True
    Exit Function
OpenFileInput_Error:
    argError = "File [" & argFile & "] can't be opened."
End Function

Sub JMCloseFile(FilNum As Integer)
'
'  Closes an Open File
    On Error Resume Next
    Close FilNum
    Exit Sub
End Sub

Private Sub lblAbout_Click()
frmAbout.Show
End Sub

Private Sub lblAnalyse_Click()

LogAnalyserM.MousePointer = 11

fieldCount = dc1.Recordset.Fields.Count

Dim i

For i = 0 To fieldCount - 1
    'MsgBox dc1.Recordset.Fields(i).Name
Next

    
    'On Error Resume Next
On Error GoTo hell
    
    wrkRecords = 0
    Dim mesgDone As String
    startTime = Time()


dc1.Recordset.OpenRecordset

    DoEvents
    If (ConvertLogtoCSV() <> False) Then
        LogAnalyserM.MousePointer = 0
        DoEvents
        Refresh
        endTime = Time()
        wrkTime = endTime - startTime
            
            If Second(wrkTime) < 10 Then
                Seconds = "0" & Second(wrkTime)
            Else
                Seconds = Second(wrkTime)
            End If
            If Minute(wrkTime) < 10 Then
                Minutes = "0" & Minute(wrkTime)
            Else
                Minutes = Minute(wrkTime)
            End If
            If Hour(wrkTime) < 10 Then
                Hours = "0" & Hour(wrkTime)
            Else
                Hours = Hour(wrkTime)
            End If
        
        
        totTime = Hours & ":" & Minutes & ":" & Seconds
    
        mesgDone = "Log File Analysis Successfully Completed!" & vbCrLf & "The Start Time was: " & startTime & vbCrLf & "And the End Time was: " & endTime & vbCrLf & "Time elapsed to analyse " & wrkRecords & " records: " & totTime
        MsgBox mesgDone
        lblDaisy = wrkRecords & " Records Processed in " & totTime
    Else
        MsgBox "Log File Analysis could not be completed!"
        lblDaisy.Caption = "Log File Analysis could not be completed!"

    End If
        
    

'dc1.Recordset.Close

LogAnalyserM.MousePointer = 0
MousePointer = 0

Exit Sub

hell:
MsgBox Err.Description
lblDaisy.Caption = "Log File Analysis could not be completed!"

End Sub

Private Sub lblDBSelect_Click()
    MsgBox "This feature has not yet been implemented. Check the website for new version.", vbExclamation
End Sub

Private Sub lblExit_Click()
Unload Me
End Sub



Private Sub lblLogSelect_Click()
    Dim wrkFile As String
    On Error Resume Next
    If (ChooseFile(Top, Left, wrkFile) = True) Then
        txtTextDB.Text = wrkFile
    End If
End Sub

Private Sub lblReport_Click()
    MsgBox "This feature has not yet been implemented. Check the website for new version.", vbExclamation
End Sub
