VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "InvoiceLine"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'明細1行（「請求データ」の1行）
Option Explicit

Public RowNumber As Long
Public InvoiceNumber As String
Public BadNumber As Boolean  '請求書番号のセルが日付に変わっている
Public CustomerCode As String
Public IssueDate As String   'yyyy-mm-dd
Public DueDate As String     'yyyy-mm-dd か空
Public ItemName As String
Public Qty As Double
Public UnitName As String
Public UnitPrice As Double
Public Rate As Long          '10 か 8
Public Note As String
Public Amount As Double
