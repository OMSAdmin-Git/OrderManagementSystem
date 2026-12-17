Imports System.Configuration
Imports System.Globalization
Imports System.IO
Imports System.Windows.Forms
Imports System.Xml.Linq
Imports OMS.Common
Imports OMS.Data
Imports Oracle.ManagedDataAccess
Imports Oracle.ManagedDataAccess.Client

Module StraOrderBacklogUpdate

    ' 受注残 内示受注残数削除 定時処理

    ' 毎日 21:00 にタスクスケジューラーより起動されます。
    ' STRAMMICの受注残情報Viewから情報を取得、受注テーブルへ反映更新する。
    ' 受注テーブルの受注残数が０以上かつSTRAMMIC受注残情報が取得できない受注データは、
    ' STRAMMICの出荷が完了(受注残数０)と判断し、受注テーブルの受注残数を[0](ゼロ)に更新する。
    ' ※STRAMMIC側で出荷完了した場合、受注残情報VIEWにデータが表示されなくなる仕様

    'アセンブリ名:STRA_ORDER_BACKLOG_UPDATE
    'ルート名前空間:STRA_ORDER_BACKLOG_UPDATE
    'フレームワーク: .NET Framework 4.8
    '種類:コンソールアプリケーション
    '環境
    '参照 アセンブリ
    'System
    'System.Core
    'System.Data
    'System.Data.DataSetExtensions
    'System.Deployment
    'System.Net.Http
    'System.Numeric
    'System.Windows.Forms
    'System.Xml
    'System.Xml.Linq
    '
    '参照 プロジェクト
    'OMS.Common
    'OMS.Data
    '
    ' スケジューラー設定

    Private Const LogFilename As String = "StraOrderBacklog.txt"

    Function Main() As Integer
        Dim rt As Integer = 0
        Dim errors As List(Of String) = New List(Of String)()
        ' 設定
        'Dim xmlDoc As XDocument = XDocument.Load("Config.xml")
        'Dim userId = ""
        'Dim logPath = ""
        Dim _logger As Logger = Nothing
        Try
            'For Each StraOrderBacklogUpdate In xmlDoc.Descendants("StraOrderBacklogUpdate")
            '    userId = StraOrderBacklogUpdate.Element("UserId")?.Value
            '    logPath = StraOrderBacklogUpdate.Element("LogPath")?.Value
            'Next

            Dim userId = ConfigurationManager.ConnectionStrings("OMSConnection").ConnectionString
            Dim logPath = ConfigurationManager.AppSettings("LogPath")

            If (userId = "" Or logPath = "") Then
                Throw New Exception("Configration  Error")
            End If

            ' INITIAL
            Dim wkUpdatedAt = DateTime.Now              ' WK_UPDATED_AT(更新日時)
            Dim wkUpdatedUserId = "BkOfOdr"             ' WK_UPDATED_USER_ID(更新ユーザーID)
            Dim wkUpdatedPgId = "Backlog of Orders"     ' WK_UPDATED_PG_ID(更新プログラムID)
            Dim DatePrefix = DateTime.Now.ToString("yyyyMMddHHmm")
            Dim UpdateOrderBackFileName = Path.Combine(logPath, $"{DatePrefix}_UpdateOrderBack.csv")
            Dim UpdateOrderBackZeroFileName = Path.Combine(logPath, $"{DatePrefix}_UpdateOrderBackZero.csv")

            ' Log
            _logger = New Logger(Path.Combine(logPath, LogFilename))
            EnsureDirectory(logPath)
            _logger.Write($"StraOrderBacklogUpdate.exe Start: {wkUpdatedAt.ToString()}")

            Dim repo = New StraOrderBackLog(userId)

            ' UPDATE(受注残更新 - CSV出力)
            repo.UpdateOrderBackToCsv(UpdateOrderBackFileName)
            ' UPDATE(受注残更新)
            errors.Add(repo.UpdateOrderBack(wkUpdatedAt, wkUpdatedUserId, wkUpdatedPgId))

            ' UPDATE(受注残ゼロ更新 - CSV出力)
            repo.UpdateOrderBackZeroToCsv(UpdateOrderBackZeroFileName)
            ' UPDATE(受注残ゼロ更新)
            errors.Add(repo.UpdateOrderBackZero(wkUpdatedAt, wkUpdatedUserId, wkUpdatedPgId))

            If (0 = errors.FindAll(Function(x) x <> "").Count) Then
                _logger.Write($"StraOrderBacklogUpdate.exe Complete: {DateTime.Now.ToString()}")
            Else
                Throw New Exception("Update Error")
            End If

            ' 履歴 削除 (1か月)
            DeleteExpiredFiles(logPath, 30)

        Catch ex As Exception
            errors.Add(ex.Message)
            Dim ms As String = String.Join(vbCrLf, errors.Where(Function(x) x <> ""))
            _logger?.Write($"StraOrderBacklogUpdate.exe Error: {ms}")
            MessageBox.Show(ms, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            rt = -1
        End Try
        Return rt

    End Function
    ''' <summary>
    ''' Log 削除
    ''' </summary>
    ''' <param name="targetFolder"></param>
    ''' <param name="retentionDays"></param>
    Public Sub DeleteExpiredFiles(targetFolder As String, retentionDays As Integer)
        ' フォルダが存在しない場合は処理を終了
        If Not Directory.Exists(targetFolder) Then
            Return
        End If

        ' 基準となる日時を計算（現在日時から指定日数を引いた日時）
        Dim thresholdDate As DateTime = DateTime.Now.AddDays(-retentionDays)

        ' 対象フォルダ内のCSVファイルを取得（※全ファイル対象にする場合は "*.csv" を "*.*" に変更）
        Dim files As String() = Directory.GetFiles(targetFolder, "*.csv")

        For Each filePath As String In files
            Dim fileName As String = Path.GetFileName(filePath)

            ' ファイル名が12文字以上あるか確認
            If fileName.Length >= 12 Then
                ' 先頭12文字（yyyyMMddHHmm）を切り出し
                Dim datePrefix As String = fileName.Substring(0, 12)
                Dim fileDate As DateTime

                ' 日付として正しく変換できるかチェック
                If DateTime.TryParseExact(datePrefix, "yyyyMMddHHmm", CultureInfo.InvariantCulture, DateTimeStyles.None, fileDate) Then
                    ' 基準日時より古い場合は削除
                    If fileDate < thresholdDate Then
                        Try
                            File.Delete(filePath)
                        Catch ex As Exception
                            ' ファイルが使用中などのエラーハンドリング（必要に応じてログ出力）
                        End Try
                    End If
                End If
            End If
        Next
    End Sub
End Module
