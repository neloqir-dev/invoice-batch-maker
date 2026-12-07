VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Invoice"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'請求書1枚（同じ請求書番号の明細のまとまり）
Option Explicit

Public Number As String
Public CustomerCode As String
Public CustomerName As String
Public Honorific As String
Public Zip As String
Public Address As String
Public Person As String
Public IssueDate As String
Public DueDate As String
Public Lines As Collection    'InvoiceLine
Public Errors As Collection   '直すところ（文字）
Public Reason As String       '作らないときの理由
Public Has10 As Boolean
Public Base10 As Double
Public Tax10 As Double
Public Has8 As Boolean
Public Base8 As Double
Public Tax8 As Double
Public Subtotal As Double
Public TaxTotal As Double
Public Total As Double
Public FileName As String

Private Sub Class_Initialize()
    Set Lines = New Collection
    Set Errors = New Collection
End Sub

Public Function HasReduced() As Boolean
    HasReduced = Has8
End Function
