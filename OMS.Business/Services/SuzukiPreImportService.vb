Imports System.Configuration
Imports System.Data
Imports System.IO
Imports System.Text
Imports OMS.Common
Imports OMS.Data
Imports OMS.Data.SUZUKI
Imports Oracle.ManagedDataAccess.Client
Imports ClosedXML.Excel

Namespace Services

    ''' <summary>
    ''' スズキ (SPIRITS) データ取込前処理 サービスエンジン
    ''' </summary>
    Public Class SuzukiPreImportService

        Private ReadOnly _connectionString As String

        Public Sub New(connectionString As String)
            _connectionString = connectionString
        End Sub

        Public Sub New()
            Me.New(Utils.GetConnectionString())
        End Sub

        ''' <summary>
        ''' スズキ(SPIRITS)対応情報区分コード一覧 (2026/09/18 仕様書準拠)
        ''' ※0813は仕様から除外されたためホワイトリストに含めません。
        ''' </summary>
        Public Shared ReadOnly SupportedInfoCodes As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase) From {
            "0501", "0502", "0600", "0602", "0630", "0650", "0651", "0740", "0814", "6604", "6624", "6634", "663N", "663S", "664T"
        }

        ''' <summary>
        ''' 処理開始日より前月の生産月度記号を取得する
        ''' (1月:A, 2月:B, 3月:C, 4月:D, 5月:E, 6月:F, 7月:G, 8月:H, 9月:J, 10月:K, 11月:M, 12月:N)
        ''' ※EDI仕様に基づき 'I' および 'L' はスキップされます。1月の前月は12月('N')となります。
        ''' </summary>
        Public Shared Function GetPreviousMonthSymbol(refDate As DateTime) As String
            Dim prevMonth As Integer = If(refDate.Month = 1, 12, refDate.Month - 1)
            Select Case prevMonth
                Case 1 : Return "A"
                Case 2 : Return "B"
                Case 3 : Return "C"
                Case 4 : Return "D"
                Case 5 : Return "E"
                Case 6 : Return "F"
                Case 7 : Return "G"
                Case 8 : Return "H"
                Case 9 : Return "J"
                Case 10 : Return "K"
                Case 11 : Return "M"
                Case 12 : Return "N"
                Case Else : Return String.Empty
            End Select
        End Function

        ''' <summary>
        ''' 【2026/09/25 仕様追加】情報区分コード: 0600 かつ ながれ納入方式(DELIVERY_TYPE LIKE '%NN%')の前月度データを無効化(ACTIVE_FLAG='N')する
        ''' </summary>
        Public Function InvalidatePreviousMonthNagareOrders(conn As OracleConnection, tran As OracleTransaction, processDate As DateTime, userId As String, pgId As String, logger As Logger) As Integer
            Dim prevSymbol = GetPreviousMonthSymbol(processDate)
            If String.IsNullOrEmpty(prevSymbol) Then Return 0

            Const sql As String =
                "UPDATE orders " &
                "SET active_flag = 'N', " &
                "    updated_at = :p_updated_at, " &
                "    updated_user_id = :p_user_id, " &
                "    updated_pg_id = :p_pg_id " &
                "WHERE customer_code = '5455' " &
                "  AND info_type_code = '0600' " &
                "  AND delivery_type LIKE '%NN%' " &
                "  AND production_month_type = :p_prev_month_symbol " &
                "  AND active_flag = 'Y'"

            Try
                Using cmd As New OracleCommand(sql, conn)
                    cmd.Transaction = tran
                    cmd.BindByName = True
                    cmd.Parameters.Add(":p_updated_at", OracleDbType.Date).Value = DateTime.Now
                    cmd.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(userId, 9)
                    cmd.Parameters.Add(":p_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(pgId, 150)
                    cmd.Parameters.Add(":p_prev_month_symbol", OracleDbType.Varchar2, 1).Value = prevSymbol

                    Dim count = cmd.ExecuteNonQuery()
                    logger.Write($"[SUZUKI_IMPORT] ながれ納入無効化処理 (対象月度記号: '{prevSymbol}'): {count} 件を無効化しました。")
                    Return count
                End Using
            Catch ex As OracleException When ex.Number = 904
                ' ORA-00904: 列名が存在しない場合 (DB側の列追加前でも安全にバイパス)
                logger.Write($"[SUZUKI_IMPORT] ながれ納入無効化通知: ORDERSテーブルに DELIVERY_TYPE / PRODUCTION_MONTH_TYPE 列が未追加のためスキップします。")
                Return 0
            Catch ex As Exception
                logger.Write($"[SUZUKI_IMPORT] ながれ納入無効化エラー: {ex.Message}")
                Return 0
            End Try
        End Function

        ''' <summary>
        ''' 取込処理メインエントリ
        ''' </summary>
        Public Function ExecuteImport(folderPath As String, customerSettingId As Long, folderType As Integer, Optional userId As String = "SUZUKI-AT", Optional isBatch As Boolean = True, Optional reconcileFlag As String = "", Optional fcstReconcileFlag As String = "", Optional ByRef webErrors As List(Of String) = Nothing, Optional ByRef outStageRows As List(Of ImpFilesStageRow) = Nothing, Optional ByRef totalFilesCount As Integer = 0, Optional ByRef validFilesCount As Integer = 0, Optional ByRef errorFilesCount As Integer = 0) As Integer
            Dim logDir = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Logs")
            If Not Directory.Exists(logDir) Then Directory.CreateDirectory(logDir)
            Dim loggerPath = Path.Combine(logDir, $"SuzukiImport_{DateTime.Now:yyyyMMdd}.log")
            Dim logger As New Logger(loggerPath)

            ' ユーザーIDの厳密チェック (Strict User ID check)
            If String.IsNullOrWhiteSpace(userId) Then
                If isBatch Then
                    userId = "SUZUKI-AT"
                Else
                    logger.Write("[SUZUKI_IMPORT] 実行ユーザーIDが指定されていないため、処理を中断します。")
                    If webErrors IsNot Nothing Then
                        webErrors.Add("ユーザーIDが取得できませんでした。ログイン状態を確認してください。")
                    End If
                    Return 0
                End If
            End If

            logger.Write($"[SUZUKI_IMPORT] 取込準備 (Pre-Import) 処理を開始します (対象フォルダ: {folderPath}, 実行ユーザ: {userId}, バッチ実行: {isBatch})")

            If String.IsNullOrWhiteSpace(folderPath) OrElse Not Directory.Exists(folderPath) Then
                logger.Write($"[SUZUKI_IMPORT] 取込対象フォルダが存在しません: {folderPath}")
                Return 0
            End If

            ' 2. ユーザー専用のWORKフォルダ及びCOMPLETEDフォルダを確保
            Dim workRoot = ConfigurationManager.AppSettings("WorkFolderRoot")
            If String.IsNullOrWhiteSpace(workRoot) Then workRoot = "C:\ASTI\DATA\WORK"
            Dim completedRoot = ConfigurationManager.AppSettings("CompletedFolderRoot")
            If String.IsNullOrWhiteSpace(completedRoot) Then completedRoot = "C:\ASTI\DATA\COMPLETED"

            Dim customerCode = GetCustomerCode(customerSettingId)
            Dim userWorkDir = Path.Combine(workRoot, userId, customerCode, folderType.ToString())
            Utils.EnsureDirectory(userWorkDir)
            Dim userCompletedDir = Path.Combine(completedRoot, userId, customerCode, folderType.ToString())
            Utils.EnsureDirectory(userCompletedDir)

            ' 1. 取込対象フォルダ（source folder）内の CSV / Excel / TXT を検索（サブフォルダは除外）
            Dim sourceFiles = If(Directory.Exists(folderPath),
                Directory.EnumerateFiles(folderPath, "*.*", SearchOption.TopDirectoryOnly) _
                    .Where(Function(f)
                        Dim ext = Path.GetExtension(f).ToLowerInvariant()
                        Return ext = ".csv" OrElse ext = ".xlsx" OrElse ext = ".txt"
                    End Function).ToArray(),
                Array.Empty(Of String)())

            If sourceFiles.Length = 0 Then
                logger.Write("[SUZUKI_IMPORT] 取込対象フォルダに対象ファイル (.csv, .xlsx, .txt) が見つかりませんでした。")
                totalFilesCount = 0
                validFilesCount = 0
                errorFilesCount = 0
                Return 0
            End If

            ' 2. 今回発見されたファイルのみ WORK へ移動し、処理対象リストに格納
            Dim workFiles As New List(Of String)()
            For Each src In sourceFiles
                Dim fName = Path.GetFileName(src)
                Dim dest = Path.Combine(userWorkDir, fName)
                If Not src.Equals(dest, StringComparison.OrdinalIgnoreCase) Then
                    If File.Exists(dest) Then File.Delete(dest)
                    File.Move(src, dest)
                End If
                workFiles.Add(dest)
            Next

            totalFilesCount = workFiles.Count
            validFilesCount = 0
            errorFilesCount = 0

            Dim processCount As Integer = 0
            Dim runRepo As New ImpRunRepository(_connectionString)
            Dim stageRepo As New ImpFilesStageRepository(_connectionString)
            Dim impRunId As Long = 0
            Dim returnedFiles As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)

            ' DBトランザクション実行
            Using conn As New OracleConnection(_connectionString)
                conn.Open()
                
                ' Step 4: Import Run Tracking Initialization
                Using tran As OracleTransaction = conn.BeginTransaction()
                    Try
                        Dim runRow As New ImpRunRow(DateTime.Now, "RUNNING", userId, "OrderImport(Execute)")
                        runRepo.Insert(conn, tran, runRow)
                        If runRow.ImpRunId.HasValue Then
                            impRunId = runRow.ImpRunId.Value
                        End If

                        ' 【2026/09/25 仕様追加】ながれ納入方式 前月度データ無効化処理
                        InvalidatePreviousMonthNagareOrders(conn, tran, DateTime.Now, userId, "OrderImport(Stage)", logger)

                        tran.Commit()
                    Catch ex As Exception
                        tran.Rollback()
                        logger.Write($"[SUZUKI_IMPORT] 実行管理レコード (IMP_RUN) の登録に失敗しました: {ex.Message}")
                        Return 0
                    End Try
                End Using

                For Each workFilePath In workFiles
                    Try
                        Dim fileName = Path.GetFileName(workFilePath)
                        Dim fileExt = Path.GetExtension(workFilePath).ToLowerInvariant()

                        ' 種別判定: 4桁EDIコードを持つか確認
                        Dim diagMsg As String = ""
                        Dim infoCode As String = String.Empty
                        If fileExt <> ".xlsx" Then
                            infoCode = SuzukiCsvParser.PeekInfoTypeCode(workFilePath, diagMsg)
                        End If

                        ' 4桁EDIコードを持たないファイル (Excelファイル、またはヘッダ付きCSVなどの手動ファイル) は
                        ' エラーとせず、手動取込用ワークファイルとして IMP_FILES_STAGE に登録する
                        If fileExt = ".xlsx" OrElse String.IsNullOrEmpty(infoCode) OrElse infoCode.Length <> 4 OrElse Not SupportedInfoCodes.Contains(infoCode) Then
                            If infoCode = "0813" Then
                                ' 2026/09/18 仕様変更により除外されたコード
                                errorFilesCount += 1
                                Dim reasonMsg = "情報区分コード0813は2026/09/18仕様変更により取込対象外です。"
                                logger.Write($"[SUZUKI_IMPORT] 廃止された情報区分コード 0813 を検知しました ({fileName})。スキップします。")
                                If webErrors IsNot Nothing Then
                                    webErrors.Add($"【{fileName}】{reasonMsg}")
                                End If
                                ExportErrorsToExcel(folderPath, fileName, New List(Of String)() From {reasonMsg}, isBatch)
                                MoveBackErrorFile(workFilePath, folderPath, fileName, userId)
                                Continue For
                            End If

                            ' 手動追加ファイル (ASTI追加内示 等) としてステージング登録
                            Using tran As OracleTransaction = conn.BeginTransaction()
                                Try
                                    Dim rFlag = If(Not String.IsNullOrEmpty(reconcileFlag), reconcileFlag, If(isBatch, "Y", "N"))
                                    Dim fFlag = If(Not String.IsNullOrEmpty(fcstReconcileFlag), fcstReconcileFlag, If(isBatch, "Y", "N"))

                                    Dim stageRow As New ImpFilesStageRow() With {
                                        .CustomerSettingId = customerSettingId,
                                        .FolderType = CShort(folderType),
                                        .FolderPath = folderPath,
                                        .FileName = fileName,
                                        .StagedFolderPath = userWorkDir,
                                        .StagedFileName = fileName,
                                        .ReconcileFlag = rFlag,
                                        .FcstReconcileFlag = fFlag,
                                        .HandFlag = "N",
                                        .Status = "DISCOVERED",
                                        .CreatedAt = DateTime.Now,
                                        .CreatedUserId = userId,
                                        .CreatedPgId = "OrderImport(Stage)",
                                        .UpdatedAt = DateTime.Now,
                                        .UpdatedUserId = userId,
                                        .UpdatedPgId = "OrderImport(Stage)"
                                    }
                                    Dim stageInsErr = stageRepo.Insert(conn, tran, stageRow)
                                    If Not String.IsNullOrEmpty(stageInsErr) Then
                                        Throw New Exception($"取込ファイルワーク登録エラー: {stageInsErr}")
                                    End If
                                    tran.Commit()

                                    validFilesCount += 1
                                    processCount += 1
                                    If outStageRows IsNot Nothing Then
                                        outStageRows.Add(stageRow)
                                    End If
                                    logger.Write($"[SUZUKI_IMPORT] 手動取込ファイルを作業フォルダへ退避・ステージングしました: {fileName}")
                                Catch ex As Exception
                                    tran.Rollback()
                                    errorFilesCount += 1
                                    logger.Write($"[SUZUKI_IMPORT] 手動取込ファイルのステージング中にエラーが発生しました ({fileName}): {ex.Message}")
                                    Dim errList As New List(Of String)() From {$"取込準備エラー: {ex.Message}"}
                                    ExportErrorsToExcel(folderPath, fileName, errList, isBatch, webErrors)
                                    MoveBackErrorFile(workFilePath, folderPath, fileName, userId)
                                End Try
                            End Using
                            Continue For
                        End If

                        Dim impFileStageId As Long = 0

                        Using tran As OracleTransaction = conn.BeginTransaction()
                            Try
                                Dim rFlag = If(Not String.IsNullOrEmpty(reconcileFlag), reconcileFlag, If(isBatch, "Y", "N"))
                                Dim fFlag = If(Not String.IsNullOrEmpty(fcstReconcileFlag), fcstReconcileFlag, If(isBatch, "Y", "N"))

                                ' Step 5: Work File Staging Registration
                                Dim stageRow As New ImpFilesStageRow() With {
                                    .CustomerSettingId = customerSettingId,
                                    .FolderType = CShort(folderType),
                                    .FolderPath = folderPath,
                                    .FileName = fileName,
                                    .StagedFolderPath = userWorkDir,
                                    .StagedFileName = fileName,
                                    .ReconcileFlag = rFlag,
                                    .FcstReconcileFlag = fFlag,
                                    .HandFlag = "N",
                                    .Status = "DISCOVERED",
                                    .CreatedAt = DateTime.Now,
                                    .CreatedUserId = userId,
                                    .CreatedPgId = "OrderImport(Stage)",
                                    .UpdatedAt = DateTime.Now,
                                    .UpdatedUserId = userId,
                                    .UpdatedPgId = "OrderImport(Stage)"
                                }
                                Dim stageInsErr = stageRepo.Insert(conn, tran, stageRow)
                                If Not String.IsNullOrEmpty(stageInsErr) Then
                                    Throw New Exception($"取込ファイルワーク登録エラー: {stageInsErr}")
                                End If

                                ' Fetch the generated ID
                                Dim fetchedRow = stageRepo.GetImpFilesStageFilename(conn, tran, fileName, folderPath)
                                If fetchedRow IsNot Nothing AndAlso fetchedRow.ImpFileStageId > 0 Then
                                    impFileStageId = fetchedRow.ImpFileStageId
                                End If

                                ' パース & インサート
                                ProcessFileByInfoCode(conn, tran, workFilePath, infoCode, userId, impRunId, impFileStageId)

                                ' 品番更新 (PRDSLSODRM)
                                UpdateAstiPartNumbers(conn, tran, infoCode, impFileStageId)

                                ' 無効化チェック (ACTIVE_FLAG = 'N')
                                UpdateActiveFlags(conn, tran, infoCode, impFileStageId)

                                ' エラーチェック (ASTI品番未設定行)
                                Dim errorRows = FindPartMatchingErrors(conn, tran, infoCode, workFilePath, impFileStageId)
                                If errorRows.Count > 0 Then
                                    errorFilesCount += 1

                                    ' 有効件数の確認 (Check valid rows count)
                                    Dim validRowsCount As Integer = 0
                                    Dim tableName = GetTargetTableName(infoCode)
                                    If Not String.IsNullOrEmpty(tableName) Then
                                        Dim sqlCount = $"SELECT COUNT(1) FROM {tableName} WHERE imp_file_id = :p_imp_file_id AND active_flag = 'Y' AND item_no IS NOT NULL"
                                        Using countCmd As New OracleCommand(sqlCount, conn)
                                            countCmd.Transaction = tran
                                            countCmd.Parameters.Add(":p_imp_file_id", OracleDbType.Int64).Value = impFileStageId
                                            Dim cnt = countCmd.ExecuteScalar()
                                            If cnt IsNot Nothing AndAlso Not DBNull.Value.Equals(cnt) Then
                                                validRowsCount = Convert.ToInt32(cnt)
                                            End If
                                        End Using
                                    End If

                                    logger.Write($"[SUZUKI_IMPORT] 品番未引当エラーを検知しました ({fileName}): エラー {errorRows.Count} 件 (正常行: {validRowsCount} 件)")

                                    If validRowsCount = 0 Then
                                        ' --- Rule 4: 全件がASTI品番エラーの場合 ---
                                        ' エラーリストの最後に「対象データが1件もありません。」を追加
                                        errorRows.Add("対象データが1件もありません。")
                                        ExportErrorsToExcel(folderPath, fileName, errorRows, isBatch, webErrors)

                                        ' workに移動したファイルは元のフォルダへ戻す (※workフォルダには残らない)
                                        MoveBackErrorFile(workFilePath, folderPath, fileName, userId)

                                        ' スズキ特殊テーブルの該当データは削除 (ロールバック)
                                        tran.Rollback()
                                        Continue For
                                    Else
                                        ' --- Rule 3: 一部の行がASTI品番エラーの場合 ---
                                        ' 1. エラーリストへ追加 (CSV出力 & 画面エラーリスト)
                                        ExportErrorsToExcel(folderPath, fileName, errorRows, isBatch, webErrors)

                                        ' 2. 取込元フォルダにファイル名にuseridとtimestampをつけてコピー (※コピーなのでworkフォルダに残る)
                                        CopyErrorBackupFile(workFilePath, folderPath, fileName, userId)
                                        returnedFiles.Add(fileName)

                                        ' 3. スズキ特殊テーブルの該当データは削除する
                                        DeleteErrorRows(conn, tran, infoCode, impFileStageId)
                                    End If
                                Else
                                    ' --- Rule 2: 全件正常の場合 ---
                                    logger.Write($"[SUZUKI_IMPORT] ファイルのステージングが完了しました: {fileName}")
                                End If

                                ' 正常データおよびIMP_FILES_STAGEを確定
                                tran.Commit()
                                validFilesCount += 1
                                processCount += 1

                                If outStageRows IsNot Nothing Then
                                    outStageRows.Add(stageRow)
                                End If
                            Catch ex As Exception
                                tran.Rollback()
                                errorFilesCount += 1
                                logger.Write($"[SUZUKI_IMPORT] ファイル処理中にDBエラーが発生しました ({fileName}): {ex.Message}")
                                Dim errList As New List(Of String)()
                                errList.Add($"処理エラー: {ex.Message}")
                                ExportErrorsToExcel(folderPath, fileName, errList, isBatch, webErrors)
                                MoveBackErrorFile(workFilePath, folderPath, fileName, userId)
                            End Try
                        End Using
                    Catch ex As Exception
                        logger.Write($"[SUZUKI_IMPORT] ファイル処理エラー: {ex.Message}")
                    End Try
                Next

                ' Step 10: Transition to Order Registration (Batch Mode Only)
                If isBatch Then
                    Try
                        Dim importService As New SuzukiDataImportService(_connectionString)
                        importService.ExecuteOrderRegistration(customerSettingId, folderType, impRunId, userId, True, returnedFiles)
                    Catch ex As Exception
                        logger.Write($"[SUZUKI_IMPORT] 受注取込(Stage 2)エラー: {ex.Message}")
                        Try
                            runRepo.UpdateRange(impRunId, "ERROR", DateTime.Now, processCount, 0, 0, ex.Message)
                        Catch
                        End Try
                        Throw
                    End Try
                End If

                ' 実行管理更新
                Using tran As OracleTransaction = conn.BeginTransaction()
                    Try
                        runRepo.UpdateRange(impRunId, "COMPLETED", DateTime.Now, processCount, 0, 0, "")
                        tran.Commit()
                    Catch ex As Exception
                        tran.Rollback()
                    End Try
                End Using

            End Using

            Return processCount
        End Function

        Private Function ProcessFileByInfoCode(conn As OracleConnection, tran As OracleTransaction, filePath As String, infoCode As String, userId As String, impRunId As Long, impFileStageId As Long) As Integer
            Dim insertedCount As Integer = 0
            Select Case infoCode
                Case "0501", "0502"
                    Dim repo As New Spirits0501And0502Repository(_connectionString)
                    Dim rows = SuzukiCsvParser.ParseSpirits0501And0502(filePath)
                    If rows.Count = 0 Then Throw New Exception("対象データが1件もありません。")
                    For Each r In rows
                        r.ImpRunId = impRunId
                        r.ImpFileId = impFileStageId
                        r.CreatedUserId = userId
                        r.CreatedPgId = "OrderImport(Stage)"
                        r.CreatedAt = DateTime.Now
                        r.UpdatedUserId = userId
                        r.UpdatedPgId = "OrderImport(Stage)"
                        r.UpdatedAt = DateTime.Now
                    Next
                    Dim dbErr = repo.InsertRange(conn, tran, rows)
                    If Not String.IsNullOrEmpty(dbErr) Then Throw New Exception(dbErr)
                    insertedCount = rows.Count

                Case "0600", "0630"
                    Dim repo As New Spirits0600And0630Repository(_connectionString)
                    Dim rows = SuzukiCsvParser.Parse0600And0630(filePath, _connectionString)
                    If rows.Count = 0 Then Throw New Exception("対象データが1件もありません。")
                    For Each r In rows
                        r.ImpRunId = impRunId
                        r.ImpFileId = impFileStageId
                        r.CreatedUserId = userId
                        r.CreatedPgId = "OrderImport(Stage)"
                        r.CreatedAt = DateTime.Now
                        r.UpdatedUserId = userId
                        r.UpdatedPgId = "OrderImport(Stage)"
                        r.UpdatedAt = DateTime.Now
                    Next
                    Dim dbErr = repo.InsertRange(conn, tran, rows)
                    If Not String.IsNullOrEmpty(dbErr) Then Throw New Exception(dbErr)
                    insertedCount = rows.Count

                Case "0602"
                    Dim repo As New Spirits0602Repository(_connectionString)
                    Dim rows = SuzukiCsvParser.Parse0602(filePath)
                    If rows.Count = 0 Then Throw New Exception("対象データが1件もありません。")
                    For Each r In rows
                        r.ImpRunId = impRunId
                        r.ImpFileId = impFileStageId
                        r.CreatedUserId = userId
                        r.CreatedPgId = "OrderImport(Stage)"
                        r.CreatedAt = DateTime.Now
                        r.UpdatedUserId = userId
                        r.UpdatedPgId = "OrderImport(Stage)"
                        r.UpdatedAt = DateTime.Now
                    Next
                    Dim dbErr = repo.InsertRange(conn, tran, rows)
                    If Not String.IsNullOrEmpty(dbErr) Then Throw New Exception(dbErr)
                    insertedCount = rows.Count

                Case "0650"
                    Dim repo As New Spirits0650Repository(_connectionString)
                    Dim rows = SuzukiCsvParser.ParseSpirits0650(filePath)
                    If rows.Count = 0 Then Throw New Exception("対象データが1件もありません。")
                    For Each r In rows
                        r.ImpRunId = impRunId
                        r.ImpFileId = impFileStageId
                        r.CreatedUserId = userId
                        r.CreatedPgId = "OrderImport(Stage)"
                        r.CreatedAt = DateTime.Now
                        r.UpdatedUserId = userId
                        r.UpdatedPgId = "OrderImport(Stage)"
                        r.UpdatedAt = DateTime.Now
                    Next
                    Dim dbErr = repo.InsertRange(conn, tran, rows)
                    If Not String.IsNullOrEmpty(dbErr) Then Throw New Exception(dbErr)
                    insertedCount = rows.Count

                Case "0651"
                    Dim repo As New Spirits0651Repository(_connectionString)
                    Dim rows = SuzukiCsvParser.ParseSpirits0651(filePath)
                    If rows.Count = 0 Then Throw New Exception("対象データが1件もありません。")
                    For Each r In rows
                        r.ImpRunId = impRunId
                        r.ImpFileId = impFileStageId
                        r.CreatedUserId = userId
                        r.CreatedPgId = "OrderImport(Stage)"
                        r.CreatedAt = DateTime.Now
                        r.UpdatedUserId = userId
                        r.UpdatedPgId = "OrderImport(Stage)"
                        r.UpdatedAt = DateTime.Now
                    Next
                    Dim dbErr = repo.InsertRange(conn, tran, rows)
                    If Not String.IsNullOrEmpty(dbErr) Then Throw New Exception(dbErr)
                    insertedCount = rows.Count

                Case "0740"
                    Dim repo As New Spirits0740Repository(_connectionString)
                    Dim rows = SuzukiCsvParser.ParseSpirits0740(filePath)
                    If rows.Count = 0 Then Throw New Exception("対象データが1件もありません。")
                    For Each r In rows
                        r.ImpRunId = impRunId
                        r.ImpFileId = impFileStageId
                        r.CreatedUserId = userId
                        r.CreatedPgId = "OrderImport(Stage)"
                        r.CreatedAt = DateTime.Now
                        r.UpdatedUserId = userId
                        r.UpdatedPgId = "OrderImport(Stage)"
                        r.UpdatedAt = DateTime.Now
                    Next
                    Dim dbErr = repo.InsertRange(conn, tran, rows)
                    If Not String.IsNullOrEmpty(dbErr) Then Throw New Exception(dbErr)
                    insertedCount = rows.Count

                ' Case "0813" ' 2026/09/18 仕様変更により取込対象外
                '     Dim repo As New Spirits0813Repository(_connectionString)
                '     Dim rows = SuzukiCsvParser.ParseSpirits0813(filePath)
                '     If rows.Count = 0 Then Throw New Exception("対象データが1件もありません。")
                '     For Each r In rows
                '         r.ImpRunId = impRunId
                '         r.ImpFileId = impFileStageId
                '         r.CreatedUserId = userId
                '         r.CreatedPgId = "OrderImport(Stage)"
                '         r.CreatedAt = DateTime.Now
                '         r.UpdatedUserId = userId
                '         r.UpdatedPgId = "OrderImport(Stage)"
                '         r.UpdatedAt = DateTime.Now
                '     Next
                '     Dim dbErr = repo.InsertRange(conn, tran, rows)
                '     If Not String.IsNullOrEmpty(dbErr) Then Throw New Exception(dbErr)
                '     insertedCount = rows.Count

                Case "0814"
                    Dim repo As New Spirits0814Repository(_connectionString)
                    Dim rows = SuzukiCsvParser.ParseSpirits0814(filePath)
                    If rows.Count = 0 Then Throw New Exception("対象データが1件もありません。")
                    For Each r In rows
                        r.ImpRunId = impRunId
                        r.ImpFileId = impFileStageId
                        r.CreatedUserId = userId
                        r.CreatedPgId = "OrderImport(Stage)"
                        r.CreatedAt = DateTime.Now
                        r.UpdatedUserId = userId
                        r.UpdatedPgId = "OrderImport(Stage)"
                        r.UpdatedAt = DateTime.Now
                    Next
                    Dim dbErr = repo.InsertRange(conn, tran, rows)
                    If Not String.IsNullOrEmpty(dbErr) Then Throw New Exception(dbErr)
                    insertedCount = rows.Count

                Case "6604", "6634"
                    Dim repo As New Spirits6604And6634Repository(_connectionString)
                    Dim rows = SuzukiCsvParser.ParseSpirits6604And6634(filePath, _connectionString)
                    If rows.Count = 0 Then Throw New Exception("対象データが1件もありません。")
                    For Each r In rows
                        r.ImpRunId = impRunId
                        r.ImpFileId = impFileStageId
                        r.CreatedUserId = userId
                        r.CreatedPgId = "OrderImport(Stage)"
                        r.CreatedAt = DateTime.Now
                        r.UpdatedUserId = userId
                        r.UpdatedPgId = "OrderImport(Stage)"
                        r.UpdatedAt = DateTime.Now
                    Next
                    Dim dbErr = repo.InsertRange(conn, tran, rows)
                    If Not String.IsNullOrEmpty(dbErr) Then Throw New Exception(dbErr)
                    insertedCount = rows.Count

                Case "6624"
                    Dim repo As New Spirits6624Repository(_connectionString)
                    Dim rows = SuzukiCsvParser.ParseSpirits6624(filePath)
                    If rows.Count = 0 Then Throw New Exception("対象データが1件もありません。")
                    For Each r In rows
                        r.ImpRunId = impRunId
                        r.ImpFileId = impFileStageId
                        r.CreatedUserId = userId
                        r.CreatedPgId = "OrderImport(Stage)"
                        r.CreatedAt = DateTime.Now
                        r.UpdatedUserId = userId
                        r.UpdatedPgId = "OrderImport(Stage)"
                        r.UpdatedAt = DateTime.Now
                    Next
                    Dim dbErr = repo.InsertRange(conn, tran, rows)
                    If Not String.IsNullOrEmpty(dbErr) Then Throw New Exception(dbErr)
                    insertedCount = rows.Count

                Case "663N", "663S", "664T"
                    Dim repo As New Spirits663NAnd663SAnd66Repository(_connectionString)
                    Dim rows = SuzukiCsvParser.ParseSpirits663NAnd663SAnd664T(filePath)
                    If rows.Count = 0 Then Throw New Exception("対象データが1件もありません。")
                    For Each r In rows
                        r.ImpRunId = impRunId
                        r.ImpFileId = impFileStageId
                        r.CreatedUserId = userId
                        r.CreatedPgId = "OrderImport(Stage)"
                        r.CreatedAt = DateTime.Now
                        r.UpdatedUserId = userId
                        r.UpdatedPgId = "OrderImport(Stage)"
                        r.UpdatedAt = DateTime.Now
                    Next
                    Dim dbErr = repo.InsertRange(conn, tran, rows)
                    If Not String.IsNullOrEmpty(dbErr) Then Throw New Exception(dbErr)
                    insertedCount = rows.Count
            End Select
            Return insertedCount
        End Function

        Private Function GetTargetTableName(infoCode As String) As String
            Select Case infoCode
                Case "0600", "0630" : Return "SUZUKI_SPIRITS_0600AND0630"
                Case "0602" : Return "SUZUKI_SPIRITS_0602"
                Case "0501", "0502" : Return "SUZUKI_SPIRITS_0501AND0502"
                Case "0650" : Return "SUZUKI_SPIRITS_0650"
                Case "0651" : Return "SUZUKI_SPIRITS_0651"
                Case "0740" : Return "SUZUKI_SPIRITS_0740"
                ' Case "0813" : Return "SUZUKI_SPIRITS_0813" ' 2026/09/18 仕様変更により除外
                Case "0814" : Return "SUZUKI_SPIRITS_0814"
                Case "6604", "6634" : Return "SUZUKI_SPIRITS_6604AND6634"
                Case "6624" : Return "SUZUKI_SPIRITS_6624"
                Case "663N", "663S", "664T" : Return "SUZUKI_SPIRITS_663NAND663SAND664T"
                Case Else : Return String.Empty
            End Select
        End Function

        Public Shared Function GetCustomerItemNoColumnIndex(infoCode As String) As Integer
            Select Case infoCode
                Case "0501", "0502"
                    Return 10
                Case "0600", "0630"
                    Return 10
                Case "0602"
                    Return 8
                Case "0650"
                    Return 8
                Case "0651"
                    Return 8
                Case "0740"
                    Return 6
                Case "0813"
                    Return 9
                Case "0814"
                    Return 9
                Case "6604", "6634"
                    Return 9
                Case "6624"
                    Return 7
                Case "663N", "663S", "664T"
                    Return 11
                Case Else
                    Return 10
            End Select
        End Function

        Private Sub UpdateAstiPartNumbers(conn As OracleConnection, tran As OracleTransaction, infoCode As String, impFileStageId As Long)
            Dim tableName = GetTargetTableName(infoCode)
            If String.IsNullOrEmpty(tableName) Then Return

            Dim isZSuffix As Boolean = {"6604", "6624", "6634", "663N", "663S", "664T"}.Contains(infoCode)

            Dim sql As New StringBuilder()
            sql.AppendLine($"UPDATE {tableName} t")
            sql.AppendLine("SET t.item_no = (")
            sql.AppendLine("  SELECT TRIM(p.FPRDCD) FROM PRDSLSODRM p")
            sql.AppendLine("  WHERE TRIM(p.FCUSTCD) = '5455'")
            sql.AppendLine("    AND TRIM(p.FCUSTITEMNO) = TRIM(t.customer_item_no)")

            If isZSuffix Then
                sql.AppendLine("    AND UPPER(TRIM(p.FPRDCD)) LIKE '%Z'")
            Else
                sql.AppendLine("    AND UPPER(TRIM(p.FPRDCD)) NOT LIKE '%Z'")
            End If

            sql.AppendLine("    FETCH FIRST 1 ROWS ONLY")
            sql.AppendLine(")")
            sql.AppendLine("WHERE t.active_flag = 'Y' AND t.item_no IS NULL")
            If impFileStageId > 0 Then
                sql.AppendLine("  AND t.imp_file_id = :p_imp_file_id")
            End If

            Using cmd As New OracleCommand(sql.ToString(), conn)
                cmd.Transaction = tran
                If impFileStageId > 0 Then
                    cmd.Parameters.Add(":p_imp_file_id", OracleDbType.Int64).Value = impFileStageId
                End If
                cmd.ExecuteNonQuery()
            End Using
        End Sub

        Private Sub UpdateActiveFlags(conn As OracleConnection, tran As OracleTransaction, infoCode As String, impFileStageId As Long)
            Dim tableName = GetTargetTableName(infoCode)
            If String.IsNullOrEmpty(tableName) Then Return

            Dim sql As New StringBuilder()
            sql.AppendLine($"UPDATE {tableName} old_t")
            sql.AppendLine("SET old_t.active_flag = 'N'")
            sql.AppendLine("WHERE old_t.active_flag = 'Y'")
            If impFileStageId > 0 Then
                ' 現在取込中のファイルの行は無効化対象外とする (Do not invalidate rows within current file)
                sql.AppendLine("  AND old_t.imp_file_id <> :p_imp_file_id")
            End If
            sql.AppendLine($"  AND EXISTS (")
            sql.AppendLine($"    SELECT 1 FROM {tableName} new_t")
            sql.AppendLine($"    WHERE new_t.customer_item_no = old_t.customer_item_no")

            If impFileStageId > 0 Then
                ' 新規追加されたファイルの行とマッチング (Match against newly added file rows)
                sql.AppendLine("      AND new_t.imp_file_id = :p_imp_file_id")
            End If

            If infoCode = "0740" Then
                sql.AppendLine("      AND new_t.acceptance_date = old_t.acceptance_date")
                sql.AppendLine("      AND new_t.acceptance_time = old_t.acceptance_time")
            ElseIf {"6604", "6624", "6634", "663N", "663S", "664T"}.Contains(infoCode) Then
                sql.AppendLine("      AND new_t.publication_date = old_t.publication_date")
            Else
                sql.AppendLine("      AND new_t.publication_date = old_t.publication_date")
                sql.AppendLine("      AND new_t.publication_time = old_t.publication_time")
            End If

            If impFileStageId > 0 Then
                sql.AppendLine($"      AND new_t.created_at >= old_t.created_at")
            Else
                sql.AppendLine($"      AND new_t.created_at > old_t.created_at")
            End If
            sql.AppendLine($"  )")

            Using cmd As New OracleCommand(sql.ToString(), conn)
                cmd.Transaction = tran
                If impFileStageId > 0 Then
                    cmd.Parameters.Add(":p_imp_file_id", OracleDbType.Int64).Value = impFileStageId
                End If
                cmd.ExecuteNonQuery()
            End Using
        End Sub

        Private Function FindPartMatchingErrors(conn As OracleConnection, tran As OracleTransaction, infoCode As String, csvFilePath As String, impFileStageId As Long) As List(Of String)
            Dim result As New List(Of String)()
            Dim tableName = GetTargetTableName(infoCode)
            If String.IsNullOrEmpty(tableName) Then Return result

            Dim unmatchedItems As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
            Dim sql = $"SELECT DISTINCT customer_item_no FROM {tableName} WHERE active_flag = 'Y' AND item_no IS NULL"
            If impFileStageId > 0 Then
                sql &= " AND imp_file_id = :p_imp_file_id"
            End If

            Using cmd As New OracleCommand(sql, conn)
                cmd.Transaction = tran
                If impFileStageId > 0 Then
                    cmd.Parameters.Add(":p_imp_file_id", OracleDbType.Int64).Value = impFileStageId
                End If
                Using reader = cmd.ExecuteReader()
                    While reader.Read()
                        If Not reader.IsDBNull(0) Then
                            unmatchedItems.Add(reader.GetString(0).Trim())
                        End If
                    End While
                End Using
            End Using

            If unmatchedItems.Count > 0 AndAlso File.Exists(csvFilePath) Then
                Dim colIdx = GetCustomerItemNoColumnIndex(infoCode)
                Dim lines = SuzukiCsvParser.ReadLinesAutoEncoding(csvFilePath)

                For lineIdx As Integer = 0 To lines.Length - 1
                    Dim line = lines(lineIdx)
                    If String.IsNullOrWhiteSpace(line) Then Continue For

                    Dim cols = SuzukiCsvParser.SplitCsvLine(line)
                    Dim custItemNo = SuzukiCsvParser.CleanCol(cols, colIdx)
                    ' 2026/12/04 コメントアウト: エラーリストに行番号を出力する
                    'If Not String.IsNullOrEmpty(custItemNo) AndAlso unmatchedItems.Contains(custItemNo) Then
                    '    Dim csvRowNumber = lineIdx + 1
                    '    result.Add($"Row({csvRowNumber}): 品目No及び製品コードが取得できません。")
                    'End If
                Next
            End If

            Return result
        End Function

        Private Sub ExportErrorsToExcel(sourceFolder As String, originalFileName As String, errors As List(Of String), isBatch As Boolean, Optional ByRef webErrors As List(Of String) = Nothing)
            Try
                ' Add to webErrors list if passed from Web UI caller
                If webErrors IsNot Nothing AndAlso errors IsNot Nothing Then
                    For Each errItem In errors
                        webErrors.Add($"{originalFileName}: {errItem}")
                    Next
                End If

                If String.IsNullOrEmpty(sourceFolder) OrElse Not Directory.Exists(sourceFolder) Then Return

                Dim errorDir = Path.Combine(sourceFolder, "エラーリスト")
                Utils.EnsureDirectory(errorDir)

                Dim timeStamp = DateTime.Now.ToString("yyyyMMddHHmmss")
                Dim fileNameWithoutExt = Path.GetFileNameWithoutExtension(originalFileName)
                Dim excelPath = Path.Combine(errorDir, $"エラーリスト_{fileNameWithoutExt}_{timeStamp}.xlsx")

                ' ClosedXML を使用した Excel (.xlsx) 出力 (SPIRITSデータ取込 仕様書 p.6)
                Using wb As New ClosedXML.Excel.XLWorkbook()
                    Dim ws = wb.Worksheets.Add("エラーリスト")
                    ws.Style.Font.SetFontName("Yu Gothic")
                    ws.Style.Font.SetFontSize(10)

                    ' ヘッダー行
                    ws.Cell(1, 1).Value = "行"
                    ws.Cell(1, 2).Value = "エラー内容"
                    ws.Row(1).Style.Font.Bold = True

                    ' データ行
                    If errors IsNot Nothing Then
                        For i As Integer = 0 To errors.Count - 1
                            Dim rowNum = i + 2
                            ws.Cell(rowNum, 1).Value = i + 1
                            ws.Cell(rowNum, 2).Value = errors(i)
                        Next
                    End If

                    ws.Columns().AdjustToContents()
                    wb.SaveAs(excelPath)
                End Using
            Catch ex As Exception
                Dim logDir = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Logs")
                If Not Directory.Exists(logDir) Then Directory.CreateDirectory(logDir)
                Dim loggerPath = Path.Combine(logDir, $"SuzukiImport_{DateTime.Now:yyyyMMdd}.log")
                Dim logger As New Logger(loggerPath)
                logger.Write($"[SUZUKI_IMPORT] Excelエラーリスト出力エラー: {ex.Message}")
            End Try
        End Sub

        Private Sub MoveBackErrorFile(workFilePath As String, sourceFolder As String, originalFileName As String, userId As String)
            Try
                Dim nameNoExt = Path.GetFileNameWithoutExtension(originalFileName)
                Dim ext = Path.GetExtension(originalFileName)
                Dim timeStamp = DateTime.Now.ToString("yyyyMMdd_HHmmss")
                Dim newFileName = $"{nameNoExt}_{userId}_{timeStamp}{ext}"
                Dim targetPath = Path.Combine(sourceFolder, newFileName)
                File.Copy(workFilePath, targetPath, True)
                If File.Exists(targetPath) Then
                    File.Delete(workFilePath)
                End If
            Catch ex As Exception
            End Try
        End Sub

        Private Sub CopyErrorBackupFile(workFilePath As String, sourceFolder As String, originalFileName As String, userId As String)
            Try
                Dim nameNoExt = Path.GetFileNameWithoutExtension(originalFileName)
                Dim ext = Path.GetExtension(originalFileName)
                Dim timeStamp = DateTime.Now.ToString("yyyyMMdd_HHmmss")
                Dim newFileName = $"{nameNoExt}_{userId}_{timeStamp}{ext}"
                Dim targetPath = Path.Combine(sourceFolder, newFileName)
                File.Copy(workFilePath, targetPath, True)
            Catch ex As Exception
            End Try
        End Sub

        Private Sub DeleteErrorRows(conn As OracleConnection, tran As OracleTransaction, infoCode As String, impFileStageId As Long)
            Dim tableName = GetTargetTableName(infoCode)
            If String.IsNullOrEmpty(tableName) Then Return

            Dim sql = $"DELETE FROM {tableName} WHERE active_flag = 'Y' AND item_no IS NULL"
            If impFileStageId > 0 Then
                sql &= " AND imp_file_id = :p_imp_file_id"
            End If

            Using cmd As New OracleCommand(sql, conn)
                cmd.Transaction = tran
                If impFileStageId > 0 Then
                    cmd.Parameters.Add(":p_imp_file_id", OracleDbType.Int64).Value = impFileStageId
                End If
                cmd.ExecuteNonQuery()
            End Using
        End Sub

        ''' <summary>
        ''' 取引先設定IDから取引先コードを取得する (Get Customer Code by Customer Setting ID)
        ''' </summary>
        Private Function GetCustomerCode(customerSettingId As Long) As String
            Try
                Using conn As New OracleConnection(_connectionString)
                    conn.Open()
                    Dim sql = "SELECT customer_code FROM customer_setting_mst WHERE customer_setting_id = :p_id AND active_flag = 'Y'"
                    Using cmd As New OracleCommand(sql, conn)
                        cmd.Parameters.Add(":p_id", OracleDbType.Int64).Value = customerSettingId
                        Dim res = cmd.ExecuteScalar()
                        If res IsNot Nothing AndAlso Not DBNull.Value.Equals(res) Then
                            Return res.ToString().Trim()
                        End If
                    End Using
                End Using
            Catch ex As Exception
            End Try
            Return "5455" ' スズキのデフォルト取引先コード (Default Suzuki customer code fallback)
        End Function

    End Class

End Namespace
