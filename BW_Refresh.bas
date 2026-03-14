Attribute VB_Name = "BW_Refresh"
Option Explicit

' =========================
' 使い方（最初にここだけ編集）
' =========================
Private Const TEST_FILE_FULLPATH As String = _
    "C:\Users\xxx\OneDrive - xxx\...\MAQ営業利益予実_業績管理自由分析レポート_一般向け.xlsm"

' AOのデータソース名（dsName）
' ※ SAP Analysis for Office で表示されているデータソース名をそのまま入れる
Private Const DS_NAME As String = "業績管理自由分析（一般）"

' 変数名（BWのテクニカル名）と値
' ★ テクニカル名がわからない場合は Debug_ListVariables() を先に実行して確認
' 例: ZBW_VERSION, ZFISCYEAR など（日本語表示名ではなくBW内部名）
Private Const VAR1_NAME As String = "見込バージョン"   ' ← 要確認: テクニカル名に変更
Private Const VAR1_VALUE As String = "F03"
' Private Const VAR2_NAME As String = ""
' Private Const VAR2_VALUE As String = ""

' Refresh後に「変化したか」を見るセル（必ず変わる可能性があるセルにする）
Private Const WATCH_SHEET_NAME As String = "業績管理自由分析レポート"
Private Const WATCH_CELL_ADDR As String = "C40"

' 待機設定
Private Const RESUME_WAIT_SEC As Long = 3           ' ResumeVariableSubmit後の初期待機(秒)
Private Const REFRESH_TIMEOUT_SEC As Long = 1200    ' 最大待機(秒) 例:1200=20分
Private Const REFRESH_POLL_SEC As Long = 2          ' 監視ポーリング(秒)

' 監視方式（True推奨。監視セルがリフレッシュで必ず変わる前提）
Private Const USE_WATCH_CELL As Boolean = True

' =========================
' エントリ
' =========================
Public Sub Run_BW_Refresh()

    Dim wb As Workbook
    Dim wsWatch As Worksheet
    Dim beforeVal As String
    Dim afterVal As String

    On Error GoTo EH

    Debug.Print "==== Run_BW_Refresh START ===="
    Debug.Print "Target: " & TEST_FILE_FULLPATH
    Debug.Print "dsName: " & DS_NAME
    Debug.Print "watch : " & WATCH_SHEET_NAME & "!" & WATCH_CELL_ADDR

    ' ブックを開く
    Set wb = OpenWorkbookSafe(TEST_FILE_FULLPATH, False)
    If wb Is Nothing Then
        Err.Raise vbObjectError + 1000, , "ブックを開けません: " & TEST_FILE_FULLPATH
    End If

    wb.Activate
    DoEvents

    ' 監視セルの初期値を取得
    If USE_WATCH_CELL Then
        Set wsWatch = FindSheetByLooseName(wb, WATCH_SHEET_NAME)
        If wsWatch Is Nothing Then
            Err.Raise vbObjectError + 1001, , "監視シートが見つかりません: " & WATCH_SHEET_NAME
        End If
        wsWatch.Activate
        DoEvents
        beforeVal = CStr(wsWatch.Range(WATCH_CELL_ADDR).Value)
        Debug.Print "Watch before: [" & beforeVal & "]"
    End If

    ' ★ 変数セット＋リフレッシュ起動（Pause → Set → Resume の順）
    ApplyVariablesAndRefresh DS_NAME

    ' Resume後にBWがリフレッシュ処理を開始するまで少し待つ
    Debug.Print "Waiting for BW to start refresh (" & RESUME_WAIT_SEC & "s)..."
    WaitSeconds RESUME_WAIT_SEC

    ' 監視セルが変わるまで待機
    If USE_WATCH_CELL Then
        Debug.Print "Waiting for watch cell to change..."
        If Not WaitUntilCellChanges(wsWatch, WATCH_CELL_ADDR, beforeVal, _
                                    REFRESH_TIMEOUT_SEC, REFRESH_POLL_SEC) Then
            afterVal = CStr(wsWatch.Range(WATCH_CELL_ADDR).Value)
            Err.Raise vbObjectError + 1003, , _
                "タイムアウト: 監視セルが変化しませんでした。" & vbCrLf & _
                "before=[" & beforeVal & "] after=[" & afterVal & "]" & vbCrLf & _
                "・接続状態を確認してください" & vbCrLf & _
                "・VAR1_NAME がBWテクニカル名か確認してください（Debug_ListVariables を実行）" & vbCrLf & _
                "・WATCH_CELL_ADDR がリフレッシュで変わるセルか確認してください"
        End If
        afterVal = CStr(wsWatch.Range(WATCH_CELL_ADDR).Value)
        Debug.Print "Watch after : [" & afterVal & "]"
    Else
        Debug.Print "Fixed wait " & REFRESH_TIMEOUT_SEC & "s..."
        WaitSeconds REFRESH_TIMEOUT_SEC
    End If

    Debug.Print "==== Run_BW_Refresh END (SUCCESS) ===="
    MsgBox "BW Refresh 完了。" & vbCrLf & vbCrLf & _
           "監視セル: " & WATCH_SHEET_NAME & "!" & WATCH_CELL_ADDR & vbCrLf & _
           "before=[" & beforeVal & "]" & vbCrLf & _
           "after =[" & afterVal & "]", vbInformation, "BW Refresh"
    Exit Sub

EH:
    Debug.Print "==== Run_BW_Refresh END (ERROR) ===="
    Debug.Print "Err=" & Err.Number & "  " & Err.Description
    MsgBox "BW Refresh 失敗。" & vbCrLf & vbCrLf & _
           "Err " & Err.Number & ": " & Err.Description, vbExclamation, "BW Refresh"
End Sub

' =========================
' 変数セット＋リフレッシュ起動
' Pause → SAPSetVariable × N → Resume の順で実行する
' Resume がBWへの変数確定＋リフレッシュ起動を兼ねる
' =========================
Private Sub ApplyVariablesAndRefresh(ByVal dsName As String)

    ' ★ Pause: 複数変数をまとめてセットするための準備
    Debug.Print "PauseVariableSubmit..."
    If Not TryRunSAPExecuteCommand("PauseVariableSubmit", dsName) Then
        Err.Raise vbObjectError + 1100, , _
            "PauseVariableSubmit 失敗。" & vbCrLf & _
            "BWへの接続が確立されているか確認してください。" & vbCrLf & _
            "（SAP Logon / Analysis for Office アドインが有効か確認）"
    End If

    ' ★ 変数セット（複数ある場合はここに追加）
    If Len(VAR1_NAME) > 0 Then
        If Not SetVariable(dsName, VAR1_NAME, VAR1_VALUE) Then
            Err.Raise vbObjectError + 1101, , _
                "変数セット失敗: [" & VAR1_NAME & "] = [" & VAR1_VALUE & "]" & vbCrLf & _
                "VAR1_NAME がBWのテクニカル名か確認してください。" & vbCrLf & _
                "（Debug_ListVariables を実行して変数一覧を確認）"
        End If
    End If

    ' 追加変数がある場合はここに追加
    ' If Len(VAR2_NAME) > 0 Then
    '     If Not SetVariable(dsName, VAR2_NAME, VAR2_VALUE) Then
    '         Err.Raise vbObjectError + 1102, , "変数セット失敗: " & VAR2_NAME
    '     End If
    ' End If

    ' ★ Resume: 変数を確定してBWリフレッシュを起動（これがRefreshを兼ねる）
    Debug.Print "ResumeVariableSubmit..."
    If Not TryRunSAPExecuteCommand("ResumeVariableSubmit", dsName) Then
        Err.Raise vbObjectError + 1103, , "ResumeVariableSubmit 失敗"
    End If

    Debug.Print "Variables applied and refresh triggered."
End Sub

' =========================
' 変数を1つセット
' =========================
Private Function SetVariable(ByVal dsName As String, _
                             ByVal varName As String, _
                             ByVal varValue As String) As Boolean
    On Error GoTo EH
    Application.Run "SAPSetVariable", dsName, varName, varValue, "INPUT_STRING"
    Debug.Print "SAPSetVariable OK: [" & varName & "] = [" & varValue & "]"
    SetVariable = True
    Exit Function
EH:
    Debug.Print "SAPSetVariable NG: [" & varName & "] = [" & varValue & "]" & _
                "  Err=" & Err.Number & " " & Err.Description
    SetVariable = False
End Function

' =========================
' SAPExecuteCommand をエラーを握りつぶして実行
' =========================
Private Function TryRunSAPExecuteCommand(ByVal cmd As String, _
                                         ByVal dsName As String) As Boolean
    On Error GoTo EH
    Application.Run "SAPExecuteCommand", cmd, dsName
    Debug.Print "SAPExecuteCommand OK: " & cmd
    TryRunSAPExecuteCommand = True
    Exit Function
EH:
    Debug.Print "SAPExecuteCommand NG: " & cmd & _
                "  Err=" & Err.Number & " " & Err.Description
    TryRunSAPExecuteCommand = False
End Function

' =========================
' 監視セルが変わるまで待つ
' =========================
Private Function WaitUntilCellChanges(ByVal ws As Worksheet, _
                                      ByVal addr As String, _
                                      ByVal beforeVal As String, _
                                      ByVal timeoutSec As Long, _
                                      ByVal pollSec As Long) As Boolean
    Dim tEnd As Date
    Dim nowVal As String
    Dim elapsed As Long

    tEnd = DateAdd("s", timeoutSec, Now)
    elapsed = 0

    Do
        DoEvents
        nowVal = CStr(ws.Range(addr).Value)

        If nowVal <> beforeVal And Len(nowVal) > 0 Then
            Debug.Print "Cell changed after ~" & elapsed & "s"
            WaitUntilCellChanges = True
            Exit Function
        End If

        If Now >= tEnd Then Exit Do

        WaitSeconds pollSec
        elapsed = elapsed + pollSec

        ' 30秒ごとに生存ログ
        If elapsed Mod 30 = 0 Then
            Debug.Print "Still waiting... " & elapsed & "s elapsed / current=[" & nowVal & "]"
        End If
    Loop

    WaitUntilCellChanges = False
End Function

' =========================
' ブックを開く（既に開いていれば再利用）
' =========================
Private Function OpenWorkbookSafe(ByVal fullPath As String, _
                                  ByVal readOnly As Boolean) As Workbook
    Dim wb As Workbook

    ' 既に開いていれば再利用
    For Each wb In Application.Workbooks
        If StrComp(wb.FullName, fullPath, vbTextCompare) = 0 Then
            Set OpenWorkbookSafe = wb
            Debug.Print "Workbook already open: " & wb.Name
            Exit Function
        End If
    Next wb

    ' ファイルの存在確認
    If Dir(fullPath) = "" Then
        Debug.Print "File not found: " & fullPath
        Set OpenWorkbookSafe = Nothing
        Exit Function
    End If

    ' 開く
    On Error Resume Next
    Set OpenWorkbookSafe = Workbooks.Open(Filename:=fullPath, ReadOnly:=readOnly)
    On Error GoTo 0

    If Not OpenWorkbookSafe Is Nothing Then
        Debug.Print "Workbook opened: " & OpenWorkbookSafe.Name
    End If
End Function

' =========================
' シート名のゆるめ一致（全角/半角スペース差などの事故対策）
' =========================
Private Function FindSheetByLooseName(ByVal wb As Workbook, _
                                      ByVal wanted As String) As Worksheet
    Dim ws As Worksheet
    Dim a As String
    Dim b As String

    a = NormalizeName(wanted)

    For Each ws In wb.Worksheets
        b = NormalizeName(ws.Name)
        If b = a Then
            Set FindSheetByLooseName = ws
            Exit Function
        End If
    Next ws

    Set FindSheetByLooseName = Nothing
End Function

Private Function NormalizeName(ByVal s As String) As String
    Dim t As String
    t = CStr(s)
    t = Replace(t, "　", " ")   ' 全角スペース→半角
    t = Trim$(t)
    Do While InStr(t, "  ") > 0
        t = Replace(t, "  ", " ")
    Loop
    NormalizeName = t
End Function

' =========================
' 待機
' =========================
Private Sub WaitSeconds(ByVal sec As Long)
    Dim t As Date
    If sec <= 0 Then Exit Sub
    t = DateAdd("s", sec, Now)
    Do While Now < t
        DoEvents
    Loop
End Sub

' =========================
' デバッグ用: データソースの変数テクニカル名一覧を出力
' VAR1_NAME に何を入れればいいか確認するために使う
' 実行後イミディエイトウィンドウ(Ctrl+G)を確認
' =========================
Public Sub Debug_ListVariables()
    Dim i As Long
    Dim vName As Variant

    Debug.Print "=== 変数テクニカル名一覧 dsName=[" & DS_NAME & "] ==="

    For i = 1 To 100
        On Error Resume Next
        vName = Application.Run("SAPGetVariable", DS_NAME, i)
        On Error GoTo 0

        If IsEmpty(vName) Or Len(CStr(vName)) = 0 Then
            Debug.Print "(以降なし、合計 " & i - 1 & " 件)"
            Exit For
        End If

        Debug.Print i & ": [" & CStr(vName) & "]"
    Next i

    Debug.Print "=== 一覧終了 ==="
    MsgBox "変数一覧をイミディエイトウィンドウ(Ctrl+G)に出力しました。", _
           vbInformation, "Debug_ListVariables"
End Sub

' =========================
' デバッグ用: 接続状態と基本情報を確認する
' =========================
Public Sub Debug_CheckConnection()
    Dim result As Variant

    Debug.Print "=== 接続確認 ==="

    On Error Resume Next
    result = Application.Run("SAPGetProperty", "Version")
    On Error GoTo 0

    If IsEmpty(result) Or Err.Number <> 0 Then
        Debug.Print "SAP Analysis for Office アドインが応答しません"
        MsgBox "SAP Analysis for Office アドインが検出できません。" & vbCrLf & _
               "アドインが有効になっているか確認してください。", vbExclamation
        Exit Sub
    End If

    Debug.Print "AO Version: " & CStr(result)

    On Error Resume Next
    result = Application.Run("SAPGetProperty", "ConnectionStatus", DS_NAME)
    On Error GoTo 0
    Debug.Print "ConnectionStatus: " & CStr(result)

    Debug.Print "=== 確認終了 ==="
    MsgBox "イミディエイトウィンドウ(Ctrl+G)を確認してください。", vbInformation
End Sub
