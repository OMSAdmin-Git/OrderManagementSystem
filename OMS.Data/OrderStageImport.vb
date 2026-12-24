Imports System.Configuration
Imports System.Data
Imports System.Globalization
Imports System.IO
Imports System.Runtime.InteropServices
Imports System.Runtime.InteropServices.ComTypes
Imports System.Text
Imports System.Web
Imports ClosedXML.Excel
Imports CsvHelper
Imports CsvHelper.Configuration
Imports DocumentFormat.OpenXml.Drawing.Diagrams
Imports DocumentFormat.OpenXml.Drawing.Spreadsheet
Imports DocumentFormat.OpenXml.Math
Imports DocumentFormat.OpenXml.Office2016.Drawing.ChartDrawing
Imports DocumentFormat.OpenXml.Presentation
Imports DocumentFormat.OpenXml.Spreadsheet
Imports DocumentFormat.OpenXml.Wordprocessing
Imports Microsoft.SqlServer
Imports Microsoft.VisualBasic.ApplicationServices
Imports OMS.Common
Imports Oracle.ManagedDataAccess.Client

Namespace OMS.Data
    Public Class OrderStageImport

        'Private _folderRepo As FolderRepository

        Public Property IsValid As Boolean = False
        Public Property InsertedCount As Integer = 0
        Public Property ReConciledCount As Integer = 0
        Public Property DeleteCount As Integer = 0
        ' 検証成功時に呼び出し元で利用するパース済みの値
        Public Property CustomerSettingId As Long
        Public Property ImpFileStageId As Long
        Public Property FolderType As Integer
        Public Property CustomerCode As Integer
        Public Property ReconcileFlag As String = ""
        Public Property ReconcileType As String = ""
        Public Property FcstReconcileFlag As String = ""
        Public Property WorkFolderPath As String = ""
        Public Property StagedFileName As String = ""
        Public Property UserId As String = ""
        Public Property PgId As String = ""
        'マッピングマスタ用
        Public Class MappingResult
            Public Property HeaderRowIndex As Integer = 0
            Public Property DataStartRowIndex As Integer = 0
            Public Property DefaultSheetName As String = ""
            Public Property FormatType As String = ""
            Public Property FileType As String = ""
            Public Property Delimiter As Char = ","c
            Public Property Enclosure As String = ""
            Public Property HeaderFlag As String = ""
            Public Property CharSet As String = ""

            ' 列インデックス(LIST用)
            Public Property nKyakusakiHattyuNo As Integer = -1
            Public Property nJutyuuBi As Integer = -1
            Public Property nKibouNouki As Integer = -1
            Public Property nKyakusakiHinmokuNo As Integer = -1
            Public Property nJuyouSuu As Integer = -1
            Public Property nTukaCode As Integer = -1
            Public Property nSeihinCode As Integer = -1
            Public Property nNonyusakiCode As Integer = -1
            Public Property nComment As Integer = -1
            Public Property nJutyuKubun As Integer = -1
            Public Property nBunkatuKubun As Integer = -1
            Public Property nTorihikisakiJohoKubun As Integer = -1
            Public Property nJishaYosokuFlag As Integer = -1
            Public Property nJishaYosokuDelFlag As Integer = -1
            'Phase2対応 
            Public Property nSuzukiInfoTypeCode As Integer = -1
            Public Property nYamahaItemStatus As Integer = -1

            ' セルアドレス(MATRIX用)
            Public Property mKyakusakiHattyuNo As String = ""
            Public Property mJutyuuBi As String = ""
            Public Property mKibouNouki As String = ""
            Public Property mKyakusakiHinmokuNo As String = ""
            Public Property mJuyouSuu As String = ""
            Public Property mTukaCode As String = ""
            Public Property mSeihinCode As String = ""
            Public Property mNonyusakiCode As String = ""
            Public Property mComment As String = ""
            Public Property mJutyuKubun As String = ""
            Public Property mBunkatuKubun As String = ""
            Public Property mTorihikisakiJohoKubun As String = ""
            Public Property mJishaYosokuFlag As String = ""
            Public Property mJishaYosokuDelFlag As String = ""

            'Public Property errors As New List(Of String)()
        End Class

        '/// ヤマハ取込データ保存配列
        Private Structure ImportDataType
            Dim hakkobi As String               '発行日
            Dim hakkojikan As String            '発行時間
            Dim siyosha As String               '使用者
            Dim status As String                '品目ステータス
            Dim customeritemNo As String        '旧体系部品番号(客先品目No)
            Dim customeritemNoConv As String    'ハイフォン加工後客先品目No
            Dim itemNo As String                'ASTI品番
            Dim nonyuplat As String             '納入プラットフォーム
            Dim yokisyuuyousuu As String        '容器収容数
            Dim yokibangou As String            '容器番号
            Dim henkoukubun As String           '変更区分
            Dim datakubun As String             'データ区分
            Dim ordersikibetuNo As String       'オーダー識別番号
            Dim nonyusijibi As String           '納入指示日
            Dim nonyujikan As String            '納入時間
            Dim nonyusijisu As String           '納入指示数
            Dim cardkubun As String             'カード区分
            Dim naijikubun As String            '内示区分
            Dim icdenpyoNo As String            'IC伝票No
            Dim nohinshoNo As String            '納品書番号
            Dim hinmokugyoNo As String          '品目情報行番号
            Dim ordergyoNo As String            'オーダー情報行番号
            Dim customercode As String          '得意先コード
        End Structure
        Private Shared m_ImpData() As ImportDataType


        Public Shared Function ResolveMapping(ByVal mappingRepo As MappingRepository,
                                        ByVal customerSettingId As Long,
                                        ByVal folderType As Integer,
                                        ByVal errors As List(Of String)) As MappingResult

            Dim mappingInfos As List(Of MappingInfo) = mappingRepo.GetMappingInfo(customerSettingId, folderType)

            Dim result As New MappingResult()

            If mappingInfos Is Nothing OrElse mappingInfos.Count = 0 Then
                'errors.Add($"{customerSettingId}:MAPPINNG_PROFILE_MSTに未登録")
                Return Nothing
            End If



            Dim SourceColumnIndex As Integer = 0
            Dim SourceCellAddress As String = ""
            Dim FstFlg As Boolean = True

            For Each info In mappingInfos
                result.HeaderRowIndex = info.HeaderRowIndex
                result.DataStartRowIndex = info.DataStartRowIndex
                result.DefaultSheetName = info.default_sheet_name  'デフォルトシート名
                result.FormatType = info.format_type    'LIST/MATRIX
                result.FileType = info.file_type       'CSV/TSV/FIXED/EXCEL
                result.CharSet = info.charset          'UTF8/SJIS
                result.HeaderFlag = info.header_flag   'N/Y

                '区切り文字
                Select Case info.delimiter
                    Case "COMMA"
                        result.Delimiter = ","c
                    Case "TAB"
                        result.Delimiter = vbTab
                    Case "SEMICOLON"
                        result.Delimiter = ";"c
                    Case "PIPE"
                        result.Delimiter = "|"c
                    Case "SPACE"
                        result.Delimiter = " "c
                    Case "COLON"
                        result.Delimiter = ":"c
                    Case Else
                        result.Delimiter = ","c
                End Select

                '囲い文字
                Select Case info.enclosure
                    Case "D_QUOTE"
                        result.Enclosure = """"c
                    Case "S_QUOTE"
                        result.Enclosure = "'"c
                    Case Else
                        result.Enclosure = ""
                End Select

                'Dim sourceColumnIndex As Integer = info.source_column_index
                'If result.FileType <> "EXCEL" Then
                '    sourceColumnIndex -= 1
                'End If

                If result.FileType = "EXCEL" Then
                    'EXCELは開始列が1からのためそのまま
                    SourceColumnIndex = info.source_column_index    '列番号
                Else
                    'CSV、TSVは開始列が0からのため-1
                    SourceColumnIndex = info.source_column_index - 1   '列番号

                    If FstFlg = True Then

                        result.nKyakusakiHattyuNo = -1
                        result.nJutyuuBi = -1
                        result.nKibouNouki = -1
                        result.nKyakusakiHinmokuNo = -1
                        result.nJuyouSuu = -1
                        result.nTukaCode = -1
                        result.nSeihinCode = -1
                        result.nNonyusakiCode = -1
                        result.nComment = -1
                        result.nJutyuKubun = -1
                        result.nBunkatuKubun = -1
                        result.nTorihikisakiJohoKubun = -1
                        result.nJishaYosokuFlag = -1
                        result.nJishaYosokuDelFlag = -1
                        'Phase2対応
                        result.nSuzukiInfoTypeCode = -1
                        result.nYamahaItemStatus = -1

                        FstFlg = False

                    End If
                End If

                'MATRIX用
                'SourceCellAddress = info.source_cell_address    'EXCELセルアドレス

                '取得する項目の位置
                Select Case info.target_field
                    Case "CUSTOMER_ORDER_NO"
                        result.nKyakusakiHattyuNo = SourceColumnIndex
                        result.mKyakusakiHattyuNo = info.source_cell_address
                    Case "ORDER_DATE"
                        result.nJutyuuBi = SourceColumnIndex
                        result.mJutyuuBi = info.source_cell_address
                    Case "DUE_DATE"
                        result.nKibouNouki = SourceColumnIndex
                        result.mKibouNouki = info.source_cell_address
                    Case "CUSTOMER_ITEM_NO"
                        result.nKyakusakiHinmokuNo = SourceColumnIndex
                        result.mKyakusakiHinmokuNo = info.source_cell_address
                    Case "DEMAND_QTY"
                        result.nJuyouSuu = SourceColumnIndex
                        result.mJuyouSuu = info.source_cell_address
                    Case "CURRENCY_CODE"
                        result.nTukaCode = SourceColumnIndex
                        result.mTukaCode = info.source_cell_address
                    Case "PRODUCT_CODE"
                        result.nSeihinCode = SourceColumnIndex
                        result.mSeihinCode = info.source_cell_address
                    Case "REMARKS"
                        result.nComment = SourceColumnIndex
                        result.mComment = info.source_cell_address
                    Case "DELIVERY_CODE"
                        result.nNonyusakiCode = SourceColumnIndex
                        result.mNonyusakiCode = info.source_cell_address
                    Case "ORDER_TYPE"
                        result.nJutyuKubun = SourceColumnIndex
                        result.mJutyuKubun = info.source_cell_address
                    Case "PRORATED_TYPE"
                        result.nBunkatuKubun = SourceColumnIndex
                        result.mBunkatuKubun = info.source_cell_address
                    Case "CUSTOMER_INFO_TYPE"
                        result.nTorihikisakiJohoKubun = SourceColumnIndex
                        result.mTorihikisakiJohoKubun = info.source_cell_address
                    Case "SELF_FCST_FLAG"
                        result.nJishaYosokuFlag = SourceColumnIndex
                        result.mJishaYosokuFlag = info.source_cell_address
                    Case "SELF_FCST_DELETE_FLAG"
                        result.nJishaYosokuDelFlag = SourceColumnIndex
                        result.mJishaYosokuDelFlag = info.source_cell_address
                        'Phase2対応
                    Case "INFO_TYPE_CODE"
                        result.nSuzukiInfoTypeCode = SourceColumnIndex
                        'result.mJishaYosokuDelFlag = info.source_cell_address
                    Case "ITEM_STATUS"
                        result.nYamahaItemStatus = SourceColumnIndex
                        'result.mJishaYosokuDelFlag = info.source_cell_address

                End Select
            Next

            Return result

        End Function

        Public Shared Function ParseImportFileY(ByVal tran As OracleTransaction,
                                               ByVal CustomerSettingId As Long,
                                               ByVal customerCode As String,
                                               ByVal impfilestageId As Long,
                                               ByVal spprocessType As Integer,
                                               ByVal strWorkFile As String,
                                               ByVal TorikomiFile As String,
                                               ByRef ErrFlg As Boolean,
                                               ByRef ErrFileFlg As Boolean,
                                               ByRef errcnt As Integer,
                                               ByVal FolderType As Integer,
                                               ByVal newId As Integer,
                                               ByVal UserId As String,
                                               ByVal pgId As String,
                                               ByVal errors As List(Of String),
                                               ByVal rowsForTemp2 As List(Of OrdersStageRow)) As Boolean

            Dim _oderStageRepo As New OrderStageRepository(Utils.GetConnectionString())
            Dim repsec = New SectmRepository(Utils.GetConnectionString())

            Dim strTempDate As String  '日付検証用
            Dim strQtyValue As String  '数値検証用

            '日付検証用
            Dim formats As String() = {
                                                "yyyy/MM/dd", "yyyy-MM-dd", "yyyyMMdd",
                                                "yy/MM/dd", "yy-MM-dd", "yyMMdd",
                                                "yyyy/M/d", "yyyy-M-d",
                                                "yyyy/MM/dd HH:mm:ss", "yyyy-MM-dd HH:mm:ss",
                                                "yyyy/MM/dd H:mm:ss", "yyyy-MM-dd H:mm:ss"
                                            }

            Dim customerorderNo As String
            Dim orderDate As Date
            Dim dueDate As Date
            Dim customeritemNo As String
            Dim demandqty As Decimal?
            Dim demandunit As String
            Dim currencycode As String
            Dim productcode As String
            Dim remarks As String
            Dim deliverycode As String
            Dim predailyorderqty As Decimal?
            Dim predailydeliveryDate As Date
            Dim ordertype As Integer
            Dim proratedtype As Integer
            Dim customerinfotype As String
            Dim selffcstflag As String
            Dim selffcstdeleteflag As String
            Dim shipto As String
            Dim billingto As String
            Dim itemNo As String
            Dim demandstatus As String
            Dim shipprocesstype As String
            Dim deliveryinstrflag As String
            Dim totalshipqty As Decimal?
            Dim shipstocklocation As String
            Dim infotype As String
            Dim reconciletype As Integer
            Dim profitcenter As String
            Dim profitcenterCSM As String
            '2026/08/24 追加
            Dim ordertime As Integer?
            Dim salesunitprice As Decimal?
            Dim deliverytime As Integer?
            Dim usagelocation As String
            Dim productioncategory As String
            Dim containerno As String
            Dim containercapacity As String
            Dim customerlotno As String
            Dim initialflag As String
            Dim orderreason As String
            '--
#If CalenderType Then
            Dim calType As String = "00001"
            Dim expiryDate As Date?
            Dim effectiveDate As Date?
#End If

            Dim errMsg As String

            Dim isTruncated As Boolean = False

            ' 戻り値となる受注データリストの初期化
            Dim rows As New List(Of OrdersStageRow)()

            'ファイル内の行インデックス
            Dim fileidx As Integer = 0

            '許可する拡張子のリスト（小文字で定義）
            Dim allowedExtensions As New List(Of String) From {".txt"}

            'ファイルパスから拡張子を取得
            Dim fileExtension As String = Path.GetExtension(strWorkFile).ToLower()

            '拡張子チェック
            If Not allowedExtensions.Contains(fileExtension) Then
                errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　許可されていないファイル形式です。")
                Return False
            End If

            '取引先設定IDのPC   （必須）
            'CUSTOMER_SETTING_MSTより取得
            profitcenterCSM = ""
            errMsg = ""
            If _oderStageRepo.GetProfitCenterFromCSM(CustomerSettingId, profitcenterCSM, errMsg) = False Then
                'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).hinmokugyoNo}：{errMsg}")
                'ErrFlg = True
            End If

            '2026/11/09 酒井 処理時間把握のためログ機能追加
            ' 実行ファイル（.exe）があるフォルダ内の "Logs" フォルダを指定
            Dim logDir = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Logs")

            ' フォルダが存在しなければ作成
            If Not System.IO.Directory.Exists(logDir) Then
                System.IO.Directory.CreateDirectory(logDir)
            End If

            ' 実行中のアセンブリ名を取得 (例: "MyWindowsApp")
            Dim asmName As String = My.Application.Info.AssemblyName

            ' ログファイルのパスを作成 (例: MyWindowsApp_20261107.log)
            Dim loggerPath As String = Path.Combine(logDir, $"OrderImport_{DateTime.Now:yyyyMMdd}.log")
            ' Loggerのインスタンス化
            Dim logger As New Logger(loggerPath)

            '処理時間計測用ストップウォッチ
            Dim swMain As New System.Diagnostics.Stopwatch()
            'Dim swSub As New System.Diagnostics.Stopwatch()
            Dim timeSec As String = ""

            swMain.Start()
            logger.Write("==============================================")
            logger.Write("[INFO] ParseImportFileY")
            logger.Write("[INFO] CustomerSettingId: " & CustomerSettingId)
            logger.Write("[INFO] CustomerCode: " & customerCode)
            logger.Write("[INFO] ProfitCenter: " & profitcenterCSM)
            logger.Write("[INFO] FolderType: " & FolderType)
            logger.Write("[INFO] SpProcessType: " & spprocessType)
            logger.Write("[INFO] strWorkFile: " & strWorkFile)
            logger.Write("[INFO] TorikomiFile: " & TorikomiFile)
            logger.Write("[INFO] UserId: " & UserId)
            logger.Write("[INFO] 工程01: ParseImportFileYを開始します...")
            '--


            Dim productCache = _oderStageRepo.CreateProductMasterCache(customerCode)
            Dim ProfitCenterCache = _oderStageRepo.CreateProfitCenterCache()

            Using StmRdr As New IO.StreamReader(strWorkFile, MapEncoding("UTF8"))

                'ヤマハ取込データ保存配列　初期化
                ReDim m_ImpData(0)

                Dim isFirstRow As Boolean = True ' 初回の要素追加判定用

                ' ヘッダ情報をループ内で保持するための退避用変数
                Dim currentHakkobi As String = ""
                Dim currentHakkojikan As String = ""
                Dim currentCostomercode As String = ""

                ' 品目情報をループ内で保持するための退避用変数
                Dim currentYokibangou As String = ""
                Dim currentYokisyuuyousuu As String = ""
                Dim currentCustomeritemNo As String = ""
                Dim currentStatus As String = ""
                Dim currentNonyuplat As String = ""
                Dim currentSiyosha As String = ""
                Dim currentHinmokugyoNo As String = ""

                fileidx = 0

                '文字開始位置、文字数を指定する場合
                While Not StmRdr.EndOfStream

                    Dim StrLine As String = StmRdr.ReadLine()
                    fileidx += 1

                    If Left(StrLine, 4) = "HEAD" Then
                        'ヘッダ情報

                        'ヘッダ情報を取込データから取得
                        currentHakkobi = StrLine.Substring(5 - 1, 8).Trim()           '発行日
                        currentHakkojikan = StrLine.Substring(13 - 1, 4).Trim()       '発行時刻
                        currentCostomercode = customerCode                            '得意先コード

                    ElseIf Left(StrLine, 4) = "TRAL" Then
                        'EOF情報

                    ElseIf Left(StrLine, 4) = "LE01" Then
                        '品目情報

                        '品目情報を取込データから取得
                        currentSiyosha = StrLine.Substring(20 - 1, 4).Trim()          '使用者
                        currentStatus = StrLine.Substring(24 - 1, 1).Trim()           '品目ステータス
                        currentCustomeritemNo = StrLine.Substring(55 - 1, 14).Trim()  '旧体系部品番号(客先品目No)
                        currentNonyuplat = StrLine.Substring(78 - 1, 4).Trim()        '納入プラットフォーム
                        currentYokisyuuyousuu = StrLine.Substring(87 - 1, 5).Trim()   '荷姿収容数
                        currentYokibangou = StrLine.Substring(92 - 1, 5).Trim()       '荷姿コード
                        currentHinmokugyoNo = fileidx

                        '品目情報の2行目は今のところ使用しない予定
                        If Not StmRdr.EndOfStream Then
                            StmRdr.ReadLine()
                            fileidx += 1 ' 行数カウントの整合性を保つためにインクリメント
                        End If

                    Else
                        'オーダ情報（1行の中にデータ1とデータ2が最大2つ格納されている）


                        '客先品目No　品目No検索 (客先品目Noにハイフォンをつけて検索)
                        'STRAMMIC.PRDSLSODRMより取得
                        Dim wkcustomeritemNo As String = currentCustomeritemNo
                        itemNo = ""
                        errMsg = ""

                        'If _oderStageRepo.GetProductCode2(customerCode, wkcustomeritemNo, currentStatus, itemNo, errMsg) = False Then
                        '    errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {currentHinmokugyoNo}：{errMsg}")
                        '    errcnt += 1
                        '    '品目Noが取得できなかった場合、エラーメッセージあり、エラーカウントする、また品目NoのPCも取得できないのでこの先のPC一致チェックで取込対象外となる
                        '    'ErrFlg = True
                        '    'fileidx += 1
                        'End If
                        If _oderStageRepo.GetProductCode3(productCache, customerCode, wkcustomeritemNo, currentStatus, itemNo, errMsg) = False Then
                            errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {currentHinmokugyoNo}：{errMsg}: {wkcustomeritemNo}")
                            errcnt += 1
                            '品目Noが取得できなかった場合、エラーメッセージあり、エラーカウントする、また品目NoのPCも取得できないのでこの先のPC一致チェックで取込対象外となる
                            'ErrFlg = True
                            'fileidx += 1
                        End If

                        '品目NoのPC   （必須）
                        'STRAMMIC.USRDEFFLDFより取得
                        profitcenter = ""
                        errMsg = ""

                        'If _oderStageRepo.GetProfitCenter(itemNo, profitcenter, errMsg) = False Then
                        '    'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).hinmokugyoNo}：{errMsg}")
                        '    'ErrFlg = True
                        'End If
                        If _oderStageRepo.GetProfitCenter3(ProfitCenterCache, itemNo, profitcenter, errMsg) = False Then
                            'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).hinmokugyoNo}：{errMsg}")
                            'ErrFlg = True
                        End If

                        '取引先設定IDのPCと同じPCのみ取込対象とする
                        If String.IsNullOrEmpty(profitcenterCSM) OrElse String.IsNullOrEmpty(profitcenter) OrElse profitcenterCSM <> profitcenter Then
                            'PCが違う場合は取込しない、エラーメッセージなし、エラーカウントしない、ファイル移動もなし
                            'Debug用
                            'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {currentHinmokugyoNo}：品目NoのPCが取込対象ではありません。")
                            'fileidx += 1
                            'errcnt += 1
                            Continue While
                        End If

                        ' --------------------------------------------------
                        ' 1つ目のオーダ情報データの処理
                        ' --------------------------------------------------
                        ' 変更区分1（データ1のキー項目など）が空でないか確認
                        Dim HenkouKubun1 As String = StrLine.Substring(1 - 1, 1).Trim()

                        If HenkouKubun1 <> "" Then
                            ' 初回のみ ReDim m_ImpData(0) をそのまま使い、2回目以降は配列を拡張する
                            If isFirstRow Then
                                    'ReDim m_ImpData(0)
                                    isFirstRow = False
                                Else
                                    ReDim Preserve m_ImpData(UBound(m_ImpData) + 1)
                                End If

                                'ヘッダ情報をセット
                                m_ImpData(UBound(m_ImpData)).hakkobi = currentHakkobi                                   '発行日
                                m_ImpData(UBound(m_ImpData)).hakkojikan = currentHakkojikan                             '発行時間
                                m_ImpData(UBound(m_ImpData)).customercode = currentCostomercode                         '得意先コード

                                '品目情報をセット
                                m_ImpData(UBound(m_ImpData)).siyosha = currentSiyosha                                   '使用者
                                m_ImpData(UBound(m_ImpData)).status = currentStatus                                     '品目ステータス
                                m_ImpData(UBound(m_ImpData)).customeritemNo = currentCustomeritemNo                     '旧体系部品番号(客先品目No)
                                m_ImpData(UBound(m_ImpData)).customeritemNoConv = wkcustomeritemNo.Trim()                      'ハイフォン加工後の客先品目No
                                m_ImpData(UBound(m_ImpData)).itemNo = itemNo                                            'ASTI品番
                                m_ImpData(UBound(m_ImpData)).nonyuplat = currentNonyuplat                               '納入プラットフォーム
                                m_ImpData(UBound(m_ImpData)).yokisyuuyousuu = currentYokisyuuyousuu                     '荷姿収容数
                                m_ImpData(UBound(m_ImpData)).yokibangou = currentYokibangou                             '荷姿コード

                                'オーダ情報を取込データから取得
                                m_ImpData(UBound(m_ImpData)).ordersikibetuNo = StrLine.Substring(3 - 1, 5).Trim()      'オーダー識別番号1
                                m_ImpData(UBound(m_ImpData)).nonyusijibi = StrLine.Substring(10 - 1, 8).Trim()         '納入指示日1
                                m_ImpData(UBound(m_ImpData)).nonyujikan = StrLine.Substring(18 - 1, 4).Trim()          '納入時間1
                                m_ImpData(UBound(m_ImpData)).nonyusijisu = StrLine.Substring(22 - 1, 6).Trim()         '納入指示数1
                                m_ImpData(UBound(m_ImpData)).cardkubun = StrLine.Substring(29 - 1, 1).Trim()           'カード区分1
                                m_ImpData(UBound(m_ImpData)).naijikubun = StrLine.Substring(30 - 1, 1).Trim()          '内示区分1
                                m_ImpData(UBound(m_ImpData)).icdenpyoNo = StrLine.Substring(33 - 1, 5).Trim()          'IC伝票No1
                                m_ImpData(UBound(m_ImpData)).nohinshoNo = StrLine.Substring(60 - 1, 15).Trim()         '納品書番号1

                                m_ImpData(UBound(m_ImpData)).hinmokugyoNo = currentHinmokugyoNo                        '品目情報行番号
                                m_ImpData(UBound(m_ImpData)).ordergyoNo = fileidx                                      'オーダー情報行番号

                        End If

                        ' --------------------------------------------------
                        ' 2つ目のオーダデータの処理（データが存在する場合のみ格納）
                        ' --------------------------------------------------
                        ' 変更区分2が空文字でない、かつSubstringできる長さがあるか確認
                        Dim HenkouKubun2 As String = ""
                        If StrLine.Length >= 88 Then ' Substring(87 - 1, 1)がエラーにならない長さチェック
                            HenkouKubun2 = StrLine.Substring(87 - 1, 1).Trim()
                        End If

                        If HenkouKubun2 <> "" Then

                            ' データ2用に必ず配列を新しく1枠拡張する
                            If isFirstRow Then
                                'ReDim m_ImpData(0)
                                isFirstRow = False
                            Else
                                ReDim Preserve m_ImpData(UBound(m_ImpData) + 1)
                            End If
                            'ヘッダ情報をセット
                            m_ImpData(UBound(m_ImpData)).hakkobi = currentHakkobi                                   '発行日
                                m_ImpData(UBound(m_ImpData)).hakkojikan = currentHakkojikan                             '発行時間
                                m_ImpData(UBound(m_ImpData)).customercode = currentCostomercode                         '得意先コード

                                '品目情報をセット
                                m_ImpData(UBound(m_ImpData)).siyosha = currentSiyosha                                   '使用者
                                m_ImpData(UBound(m_ImpData)).status = currentStatus                                     '品目ステータス
                                m_ImpData(UBound(m_ImpData)).customeritemNo = currentCustomeritemNo                     '旧体系部品番号(客先品目No)
                                m_ImpData(UBound(m_ImpData)).customeritemNoConv = wkcustomeritemNo                      'ハイフォン加工後の客先品目No
                                m_ImpData(UBound(m_ImpData)).itemNo = itemNo                                            'ASTI品番
                                m_ImpData(UBound(m_ImpData)).nonyuplat = currentNonyuplat                               '納入プラットフォーム
                                m_ImpData(UBound(m_ImpData)).yokisyuuyousuu = currentYokisyuuyousuu                     '荷姿収容数
                                m_ImpData(UBound(m_ImpData)).yokibangou = currentYokibangou                             '荷姿コード

                                'オーダ情報を取込データから取得
                                m_ImpData(UBound(m_ImpData)).ordersikibetuNo = StrLine.Substring(89 - 1, 5).Trim()     'オーダー識別番号2
                                m_ImpData(UBound(m_ImpData)).nonyusijibi = StrLine.Substring(96 - 1, 8).Trim()         '納入指示日2
                                m_ImpData(UBound(m_ImpData)).nonyujikan = StrLine.Substring(104 - 1, 4).Trim()         '納入時間2
                                m_ImpData(UBound(m_ImpData)).nonyusijisu = StrLine.Substring(108 - 1, 6).Trim()        '納入指示数2
                                m_ImpData(UBound(m_ImpData)).cardkubun = StrLine.Substring(115 - 1, 1).Trim()          'カード区分2
                                m_ImpData(UBound(m_ImpData)).naijikubun = StrLine.Substring(116 - 1, 1).Trim()         '内示区分2
                                m_ImpData(UBound(m_ImpData)).icdenpyoNo = StrLine.Substring(119 - 1, 5).Trim()         'IC伝票No2
                                m_ImpData(UBound(m_ImpData)).nohinshoNo = StrLine.Substring(146 - 1, 15).Trim()        '納品書番号2

                                m_ImpData(UBound(m_ImpData)).hinmokugyoNo = currentHinmokugyoNo                        '品目情報行番号
                                m_ImpData(UBound(m_ImpData)).ordergyoNo = fileidx                                      'オーダー情報行番号

                        End If

                    End If

                End While

            End Using

            'デバック用に取込したデータをワークテーブル(YAMAHA_IMP_ORDERS)に保存
            'SaveImportDataToWorkTable(tran, m_ImpData, impfilestageId, newId, UserId, pgId)
            SaveImportDataToWorkTable2(tran, m_ImpData, impfilestageId, newId, UserId, pgId)

            '-----------------
            '取込データを加工
            '-----------------

            fileidx = 1

            If m_ImpData(0).customercode IsNot Nothing Then


                '2026/10/19 重複データ(同一受注区分、同一客先発注No、同一客先品目No)除外処理を追加
                Dim keyCounts As New Dictionary(Of String, Integer)()

                For IntDataCnt As Integer = 0 To UBound(m_ImpData)

                    Dim PreOrdertype As String = ""
                    'フォルダタイプで処理分岐
                    If FolderType = 4 Then
                        '受注区分   (混在フォルダの場合は必須)
                        PreOrdertype = m_ImpData(IntDataCnt).naijikubun
                    Else
                        '受注区分   (任意)
                        PreOrdertype = FolderType
                    End If

                    If PreOrdertype <> "2" AndAlso PreOrdertype <> "3" Then
                        '内示データは対象外
                        Continue For ' カウントせず、次の行の読み込みへ飛ばす
                    End If

                    '客先発注No   (ordertype = 1:内示は任意、2:確定と3：納入指示は必須)
                    Dim preCustomerOrderNo As String = ""
                    preCustomerOrderNo = m_ImpData(IntDataCnt).ordersikibetuNo

                    If String.IsNullOrEmpty(preCustomerOrderNo?.Trim()) Then
                        Continue For ' カウントせず、次の行の読み込みへ飛ばす
                    End If

                    '客先品目No
                    Dim preCustomerItemNo As String = ""
                    preCustomerItemNo = m_ImpData(IntDataCnt).customeritemNoConv

                    '複合キーの作成(受注区分_客先発注No_客先品目No)
                    Dim uniqueKey As String = $"{PreOrdertype}_{preCustomerOrderNo}_{preCustomerItemNo}"

                    '辞書にカウントを記録
                    If keyCounts.ContainsKey(uniqueKey) Then
                        keyCounts(uniqueKey) += 1
                    Else
                        keyCounts.Add(uniqueKey, 1)
                    End If

                Next
                '--


                For IntDataCnt As Integer = 0 To UBound(m_ImpData)

                    '初期化
                    strTempDate = ""  '日付検証用
                    strQtyValue = ""  '数値検証用
                    customerorderNo = ""
                    orderDate = Nothing
                    dueDate = Nothing
                    customeritemNo = ""
                    demandqty = 0
                    demandunit = ""
                    currencycode = ""
                    productcode = ""
                    remarks = ""
                    deliverycode = ""
                    predailyorderqty = 0
                    predailydeliveryDate = Nothing
                    ordertype = 0
                    proratedtype = 1
                    customerinfotype = ""
                    selffcstflag = ""
                    selffcstdeleteflag = ""
                    shipto = ""
                    billingto = ""
                    itemNo = ""
                    demandstatus = ""
                    shipprocesstype = ""
                    deliveryinstrflag = ""
                    totalshipqty = 0
                    shipstocklocation = ""
                    infotype = ""
                    reconciletype = 1
                    'profitcenterCSM = ""
                    'profitcenter = ""
                    '2026/08/24 追加
                    ordertime = Nothing
                    salesunitprice = Nothing
                    deliverytime = 0
                    usagelocation = Nothing
                    productioncategory = ""
                    containerno = ""
                    containercapacity = ""
                    customerlotno = ""
                    initialflag = ""
                    orderreason = Nothing
                    '--

                    errMsg = ""

                    ErrFlg = False



                    '2026/10/19 重複データ(同一受注区分、同一客先発注No、同一客先品目No)除外処理を追加
                    Dim PreOrdertype As String = ""
                    'フォルダタイプで処理分岐
                    If FolderType = 4 Then
                        '受注区分   (混在フォルダの場合は必須)
                        PreOrdertype = m_ImpData(IntDataCnt).naijikubun
                    Else
                        '受注区分   (任意)
                        PreOrdertype = FolderType
                    End If

                    '客先発注No
                    customerorderNo = m_ImpData(IntDataCnt).ordersikibetuNo

                    '客先品目No
                    customeritemNo = m_ImpData(IntDataCnt).customeritemNoConv

                    Dim uniqueKey As String = $"{PreOrdertype}_{customerorderNo}_{customeritemNo}"

                    If (PreOrdertype = "2" OrElse PreOrdertype = "3") AndAlso
                                        Not String.IsNullOrEmpty(customerorderNo) AndAlso
                                        Not String.IsNullOrEmpty(customeritemNo) Then
                        '処理区分=2:確定 または 3:納入指示で客先発注Noと客先品目Noがある場合のみ、重複チェックを行う 
                        If keyCounts.ContainsKey(uniqueKey) AndAlso keyCounts(uniqueKey) > 1 Then
                            errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).ordergyoNo}：客先発注No、客先品目Noが重複しています。")
                            '受注区分、客先発注No、客先品目Noが重複している場合は取込しない、エラーメッセージあり、ファイル移動もなし
                            fileidx += 1
                            errcnt += 1
                            Continue For
                        End If

                    End If
                    '--


                    itemNo = m_ImpData(IntDataCnt).itemNo

                    'フォルダタイプで処理分岐
                    If FolderType = 4 Then

                        '受注区分   (混在フォルダの場合は必須)
                        'strQtyValue = If(nJutyuKubun > 0, xlRow.Cell(nJutyuKubun).GetValue(Of String)().Trim(), "")
                        strQtyValue = m_ImpData(IntDataCnt).naijikubun
                        If String.IsNullOrEmpty(strQtyValue) Then
                            '必須チェック
                            errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).ordergyoNo}：受注区分が空です。")
                            ErrFlg = True
                        ElseIf Not Decimal.TryParse(strQtyValue, ordertype) Then
                            '数値チェック
                            errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).ordergyoNo}：受注区分が不正な値です。")
                            ErrFlg = True

                        End If

                        '受注区分 及び 分割区分 
                        If ordertype = 4 Then
                            '内示
                            '4(内示日別)だった場合、天方システム側の1(内示)、1(日割)にする)
                            ordertype = 1       '1(内示)
                            proratedtype = 1    '1(日割)

                        ElseIf ordertype = 1 Then
                            '確定
                            '1(確定)だった場合、天方システム側の2(確定)、2(日割以外)にする)
                            ordertype = 2       '2(確定)
                            proratedtype = 2    '2(日割以外)

                        End If

                    Else

                        '受注区分   (任意)
                        ordertype = FolderType

                        '分割区分   (任意)
                        'IMP_RULE_MSTより取得
                        proratedtype = 1
                        errMsg = ""
                        If _oderStageRepo.GetProratedType(CustomerSettingId, FolderType, proratedtype, errMsg) = False Then
                            'errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：客先発注Noが空です。")
                            'ErrFlg = True
                        End If

                    End If

                    '客先発注No   (ordertype = 1:内示は任意、2:確定と3：納入指示は必須)
                    customerorderNo = m_ImpData(IntDataCnt).ordersikibetuNo
                    If ordertype = 2 OrElse ordertype = 3 Then
                        'ordertype = 1:内示は任意、2:確定と3：納入指示は必須
                        If String.IsNullOrEmpty(customerorderNo) Then
                            errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).ordergyoNo}：客先発注Noが空です。")
                            ErrFlg = True
                        End If
                    End If

                    '受注日
                    'orderDate = DateTime.Now
                    orderDate = DateTime.Today  'Todayにすることで当日の日付のみ、時刻は省かれる

                    '希望納期
                    strTempDate = m_ImpData(IntDataCnt).nonyusijibi
                    Dim parsedDate As Date
                    If DateTime.TryParseExact(strTempDate, "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, parsedDate) Then
                        ' 変換成功
                        'dueDate = parsedDate
                        dueDate = parsedDate
                    Else
                        ' 変換に失敗した場合（空文字や不正な値など）のデフォルト値
                        dueDate = CDate("1900/01/01")
                    End If

                    '日割前納期 ※希望納期をセット （希望納期が必須）
                    predailydeliveryDate = dueDate

                    '需要数   (必須)
                    strQtyValue = m_ImpData(IntDataCnt).nonyusijisu
                    If String.IsNullOrEmpty(strQtyValue) Then
                        '必須チェック
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).ordergyoNo}：需要数が空です。")
                        ErrFlg = True
                    ElseIf Not Decimal.TryParse(strQtyValue, demandqty) Then
                        '数値チェック
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).ordergyoNo}：需要数が不正な値です")
                        ErrFlg = True
                    End If

                    '日割前受注数 ※需要数をセット　（需要数が必須）
                    predailyorderqty = demandqty

                    '自社予測フラグ
                    selffcstflag = "N"

                    '自社予測削除フラグ
                    selffcstdeleteflag = "N"

                    '需要ステイタス    （固定値）
                    demandstatus = If(ordertype = 1, "F", "O")

                    '累計出荷数      （固定値）
                    If ordertype = 1 Then
                        totalshipqty = Nothing
                    Else
                        totalshipqty = 0
                    End If

                    '出荷プロセスタイプ  （固定値）
                    Select Case ordertype
                        Case 1
                            shipprocesstype = "O"
                        Case 2
                            shipprocesstype = "E"
                        Case 3
                            shipprocesstype = "K"
                    End Select

                    '納入指示フラグ    （固定値）
                    deliveryinstrflag = If(ordertype = 3, "Y", "N")

                    '製品コード
                    productcode = itemNo

                    '需要単位   （任意）と　出荷在庫場所 （任意）
                    'STRAMMIC.ITEMMより取得
                    demandunit = ""
                    shipstocklocation = ""
                    errMsg = ""
                    If _oderStageRepo.GetDemandUnitAndShipStockLocation(productcode, demandunit, shipstocklocation, errMsg) = False Then
                        'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                        'ErrFlg = True
                    End If

                    'コメント   （任意）
                    remarks = ""

                    '納入先コード
                    If m_ImpData(IntDataCnt).nonyuplat IsNot Nothing AndAlso m_ImpData(IntDataCnt).nonyuplat <> "" Then
                        deliverycode = m_ImpData(IntDataCnt).nonyuplat      '納品プラットフォームをセット
                    Else
                        'deliverycode = m_ImpData(IntDataCnt).siyosha        '使用者をセット
                        deliverycode = ""        '使用者は使用しない仕様 2026/08/25
                    End If
                    If m_ImpData(IntDataCnt).cardkubun = "2" Then
                        deliverycode = m_ImpData(IntDataCnt).icdenpyoNo      'IC伝票Noをセット
                    End If

                    '取引先情報区分
                    customerinfotype = ""

                    '情報区分
                    infotype = ""  '空白

                    '消込条件区分 ※順次/同月まで/同月内のみ
                    'IMP_RULE_MSTより取得
                    reconciletype = 1
                    errMsg = ""
                    If _oderStageRepo.GetReconcileType(CustomerSettingId, FolderType, reconciletype, errMsg) = False Then
                        'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                        'ErrFlg = True
                    End If

                    '出荷先　   （必須）
                    'STRAMMIC.SECTMより取得
                    shipto = ""
                    errMsg = ""
                    If _oderStageRepo.GetShipTo(customerCode, deliverycode, shipto, errMsg) = False Then
                        errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).hinmokugyoNo}：{errMsg} : {If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                        ErrFlg = True
                    End If

                    '通貨コード  （任意）
                    'STRAMMIC.SECTMより取得
                    currencycode = ""
                    errMsg = ""
                    If _oderStageRepo.GetCurrencyCode(customerCode, currencycode, errMsg) = False Then
                        'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                        'ErrFlg = True
                    End If

                    '請求先    (任意）
                    'STRAMMIC.SECTMより取得
                    billingto = ""
                    errMsg = ""
                    If _oderStageRepo.GetBillingTo(customerCode, billingto, errMsg) = False Then
                        'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                        'ErrFlg = True
                    End If

                    '2026/08/24 追加
                    '納入時間
                    If m_ImpData(IntDataCnt).nonyujikan IsNot Nothing AndAlso m_ImpData(IntDataCnt).nonyujikan <> "" Then
                        deliverytime = m_ImpData(IntDataCnt).nonyujikan
                    Else
                        deliverytime = Nothing
                    End If

                    '生産区分　初品区分
                    If m_ImpData(IntDataCnt).status = "2" Then
                        productioncategory = "1"        '生産区分
                        initialflag = "1"               '初品区分
                    ElseIf m_ImpData(IntDataCnt).status = "3" Then
                        productioncategory = "2"        '生産区分
                        initialflag = "0"               '初品区分
                    Else
                        productioncategory = Nothing    '生産区分
                        initialflag = "1"               '初品区分
                    End If

                    '容器番号
                    containerno = m_ImpData(IntDataCnt).yokibangou

                    '容器収容数
                    containercapacity = m_ImpData(IntDataCnt).yokisyuuyousuu

                    '得意先ロットNo
                    customerlotno = m_ImpData(IntDataCnt).nohinshoNo
                    '--
                    '--------------
#If CalenderType Then
                    ' 有効日/失効日 取得
                    If (_oderStageRepo.GetExpiryEffectiveDate(productcode, expiryDate, effectiveDate, errMsg) = False) Then
                        'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {recordIdx}：{errMsg}:{customerItemNo}")
                    End If

                    ' CalenderType 取得
                    calType = repsec.GetCalenderType(tran.Connection, tran, customerCode, shipstocklocation)
                    If (String.IsNullOrEmpty(calType)) Then
                        calType = "00001"
                    End If
#End If
                    '--------------

                    '-----------------
                    '桁チェック
                    '-----------------
                    '受注区分
                    ordertype = SafeVarcharLength(ordertype, 1, isTruncated)
                    If isTruncated = True Then
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).ordergyoNo}：受注区分が桁数超過のためトリミングされました。")
                    End If
                    '分割区分
                    proratedtype = SafeVarcharLength(proratedtype, 1, isTruncated)
                    If isTruncated = True Then
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).ordergyoNo}：分割区分が桁数超過のためトリミングされました。")
                    End If
                    '客先発注No
                    customerorderNo = SafeVarcharLength(customerorderNo, 40, isTruncated)
                    If isTruncated = True Then
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).ordergyoNo}：客先発注Noが桁数超過のためトリミングされました。")
                    End If
                    '需要数
                    demandqty = Convert.ToDecimal(SafeVarcharLength(demandqty.ToString(), 10, isTruncated))
                    If isTruncated = True Then
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).ordergyoNo}：需要数が桁数超過のためトリミングされました。")
                    End If
                    '自社予測フラグ
                    selffcstflag = SafeVarcharLength(selffcstflag, 1, isTruncated)
                    If isTruncated = True Then
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).hinmokugyoNo}：自社予測フラグが桁数超過のためトリミングされました。")
                    End If
                    '自社予測削除フラグ
                    selffcstdeleteflag = SafeVarcharLength(selffcstdeleteflag, 1, isTruncated)
                    If isTruncated = True Then
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).hinmokugyoNo}：自社予測削除フラグが桁数超過のためトリミングされました。")
                    End If
                    '通貨コード
                    currencycode = SafeVarcharLength(currencycode, 3, isTruncated)
                    If isTruncated = True Then
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).hinmokugyoNo}：通貨コードが桁数超過のためトリミングされました。")
                    End If
                    '客先品目No
                    customeritemNo = SafeVarcharLength(customeritemNo, 45, isTruncated)
                    If isTruncated = True Then
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).hinmokugyoNo}：客先品目Noが桁数超過のためトリミングされました。")
                    End If
                    '製品コード
                    productcode = SafeVarcharLength(productcode, 45, isTruncated)
                    If isTruncated = True Then
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).hinmokugyoNo}：製品コードが桁数超過のためトリミングされました。")
                    End If
                    '品目No
                    itemNo = SafeVarcharLength(itemNo, 45, isTruncated)
                    If isTruncated = True Then
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).hinmokugyoNo}：品目Noが桁数超過のためトリミングされました。")
                    End If
                    '需要単位
                    demandunit = SafeVarcharLength(demandunit, 4, isTruncated)
                    If isTruncated = True Then
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).hinmokugyoNo}：需要単位が桁数超過のためトリミングされました。")
                    End If
                    'コメント
                    remarks = SafeVarcharLength(remarks, 45, isTruncated)
                    If isTruncated = True Then
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).hinmokugyoNo}：コメントが桁数超過のためトリミングされました。")
                    End If
                    '納入先コード
                    deliverycode = SafeVarcharLength(deliverycode, 25, isTruncated)
                    If isTruncated = True Then
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).hinmokugyoNo}：納入先コードが桁数超過のためトリミングされました。")
                    End If
                    '出荷在庫場所
                    shipstocklocation = SafeVarcharLength(shipstocklocation, 25, isTruncated)
                    If isTruncated = True Then
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).hinmokugyoNo}：出荷在庫場所が桁数超過のためトリミングされました。")
                    End If
                    '取引先情報区分
                    customerinfotype = SafeVarcharLength(customerinfotype, 50, isTruncated)
                    If isTruncated = True Then
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).hinmokugyoNo}：取引先情報区分が桁数超過のためトリミングされました。")
                    End If
                    '情報区分
                    infotype = SafeVarcharLength(infotype, 1, isTruncated)
                    If isTruncated = True Then
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).hinmokugyoNo}：情報区分が桁数超過のためトリミングされました。")
                    End If
                    '消込条件区分
                    reconciletype = SafeVarcharLength(reconciletype, 1, isTruncated)
                    If isTruncated = True Then
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).hinmokugyoNo}：消込条件区分が桁数超過のためトリミングされました。")
                    End If
                    '出荷先
                    shipto = SafeVarcharLength(shipto, 25, isTruncated)
                    If isTruncated = True Then
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).hinmokugyoNo}：出荷先が桁数超過のためトリミングされました。")
                    End If
                    '請求先
                    billingto = SafeVarcharLength(billingto, 25, isTruncated)
                    If isTruncated = True Then
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {m_ImpData(IntDataCnt).hinmokugyoNo}：請求先が桁数超過のためトリミングされました。")
                    End If

                    '-----------------

                    If ErrFlg = True Then

                        'ErrCustomerCode = customerCode
                        'ErrTorikomiFile = TorikomiFile

                        fileidx += 1
                        errcnt += 1
                        ErrFileFlg = True
                        Continue For
                    End If

                    '受注ワーク登録用リストへ格納
#If CalenderType Then
                    rowsForTemp2.Add(New OrdersStageRow With {
                                .CustomerSettingId = CustomerSettingId,
                                .CustomerCode = customerCode,
                                .BillingTo = billingto,
                                .CustomerOrderNo = customerorderNo,
                                .DemandStatus = demandstatus,
                                .ShipTo = shipto,
                                .OrderDate = orderDate,
                                .DueDate = FormatDate(dueDate),
                                .CustomerItemNo = customeritemNo,
                                .ItemNo = itemNo,
                                .DemandQty = demandqty,
                                .DemandUnit = demandunit,
                                .CurrencyCode = currencycode,
                                .ShipStockLocation = shipstocklocation,
                                .CompanyId = "1000",
                                .ProductCode = productcode,
                                .BillingStandard = "S",
                                .ShipProcessType = shipprocesstype,
                                .DeliveryInstrFlag = deliveryinstrflag,
                                .Remarks = remarks,
                                .DeliveryCode = deliverycode,
                                .TotalShipQty = totalshipqty,
                                .TransportMethod = "2",
                                .PreDailyOrderQty = predailyorderqty,
                                .PreDailyDeliveryDate = predailydeliveryDate,
                                .ImpFileStageId = impfilestageId,
                                .OrderType = ordertype,
                                .ProratedType = proratedtype,
                                .CustomerInfoType = customerinfotype,
                                .InfoType = infotype,
                                .SelfFcstFlag = selffcstflag,
                                .SelfFcstDeleteFlag = selffcstdeleteflag,
                                .ReconcileType = reconciletype,
                                .ImpRunId = newId,
                                .Status = "IMPORTED",
                                .ActiveFlag = "Y",
                                .CustomerOrderLineNo = "0",
                                .ContainerCapacity = containercapacity,
                                .InitialFlag = initialflag,
                                .OrderTime = ordertime,
                                .SalesUnitPrice = salesunitprice,
                                .DeliveryTime = deliverytime,
                                .UsageLocation = usagelocation,
                                .ProductionCategory = productioncategory,
                                .ContainerNo = containerno,
                                .OrderReason = orderreason,
                                .CustomerLotNo = customerlotno,
                                .CreatedAt = Now,
                                .CreatedUserId = UserId,
                                .CreatedPgId = pgId,
                                .UpdatedAt = Now,
                                .UpdatedUserId = UserId,
                                .UpdatedPgId = pgId,
                                .CalenderType = calType,
                                .ExpiryDate = expiryDate,
                                .EffectiveDate = effectiveDate
                            })
#Else
                    rowsForTemp2.Add(New OrdersStageRow With {
                                .CustomerSettingId = CustomerSettingId,
                                .CustomerCode = customerCode,
                                .BillingTo = billingto,
                                .CustomerOrderNo = customerorderNo,
                                .DemandStatus = demandstatus,
                                .ShipTo = shipto,
                                .OrderDate = orderDate,
                                .DueDate = FormatDate(dueDate),
                                .CustomerItemNo = customeritemNo,
                                .ItemNo = itemNo,
                                .DemandQty = demandqty,
                                .DemandUnit = demandunit,
                                .CurrencyCode = currencycode,
                                .ShipStockLocation = shipstocklocation,
                                .CompanyId = "1000",
                                .ProductCode = productcode,
                                .BillingStandard = "S",
                                .ShipProcessType = shipprocesstype,
                                .DeliveryInstrFlag = deliveryinstrflag,
                                .Remarks = remarks,
                                .DeliveryCode = deliverycode,
                                .TotalShipQty = totalshipqty,
                                .TransportMethod = "2",
                                .PreDailyOrderQty = predailyorderqty,
                                .PreDailyDeliveryDate = predailydeliveryDate,
                                .ImpFileStageId = impfilestageId,
                                .OrderType = ordertype,
                                .ProratedType = proratedtype,
                                .CustomerInfoType = customerinfotype,
                                .InfoType = infotype,
                                .SelfFcstFlag = selffcstflag,
                                .SelfFcstDeleteFlag = selffcstdeleteflag,
                                .ReconcileType = reconciletype,
                                .ImpRunId = newId,
                                .Status = "IMPORTED",
                                .ActiveFlag = "Y",
                                .CustomerOrderLineNo = "0",
                                .ContainerCapacity = containercapacity,
                                .InitialFlag = initialflag,
                                .OrderTime = ordertime,
                                .SalesUnitPrice = salesunitprice,
                                .DeliveryTime = deliverytime,
                                .UsageLocation = usagelocation,
                                .ProductionCategory = productioncategory,
                                .ContainerNo = containerno,
                                .OrderReason = orderreason,
                                .CustomerLotNo = customerlotno,
                                .CreatedAt = Now,
                                .CreatedUserId = UserId,
                                .CreatedPgId = pgId,
                                .UpdatedAt = Now,
                                .UpdatedUserId = UserId,
                                .UpdatedPgId = pgId
                            })
#End If
                    fileidx += 1

                Next

            End If

            swMain.Stop()
            timeSec = swMain.Elapsed.TotalSeconds.ToString("0.000") & " 秒"
            logger.Write("[INFO] 工程02: ParseImportFileY終了... 所要時間: " & timeSec)
            logger.Write("==============================================")


            Return True

        End Function


        Public Shared Function ParseImportFile(ByVal tran As OracleTransaction,
                                               ByVal CustomerSettingId As Long,
                                               ByVal customerCode As String,
                                               ByVal impfilestageId As Long,
                                               ByVal spprocessType As Integer,
                                               ByVal strWorkFile As String,
                                               ByVal TorikomiFile As String,
                                               ByRef ErrFlg As Boolean,
                                               ByRef ErrFileFlg As Boolean,
                                               ByRef errcnt As Integer,
                                               ByVal FolderType As Integer,
                                               ByVal newId As Integer,
                                               ByVal UserId As String,
                                               ByVal pgId As String,
                                               ByVal errors As List(Of String),
                                               ByVal rowsForTemp2 As List(Of OrdersStageRow),
                                               ByVal mapResult As OrderStageImport.MappingResult) As Boolean

            Dim _oderStageRepo As New OrderStageRepository(Utils.GetConnectionString())
            Dim repsec = New SectmRepository(Utils.GetConnectionString())

            Dim strTempDate As String  '日付検証用
            Dim strQtyValue As String  '数値検証用

            '日付検証用
            Dim formats As String() = {
                                                "yyyy/MM/dd", "yyyy-MM-dd", "yyyyMMdd",
                                                "yy/MM/dd", "yy-MM-dd", "yyMMdd",
                                                "yyyy/M/d", "yyyy-M-d",
                                                "yyyy/MM/dd HH:mm:ss", "yyyy-MM-dd HH:mm:ss",
                                                "yyyy/MM/dd H:mm:ss", "yyyy-MM-dd H:mm:ss"
                                            }

            Dim customerorderNo As String
            Dim orderDate As Date
            Dim dueDate As Date
            Dim customeritemNo As String
            Dim demandqty As Decimal?
            Dim demandunit As String
            Dim currencycode As String
            Dim productcode As String
            Dim remarks As String
            Dim deliverycode As String
            Dim predailyorderqty As Decimal?
            Dim predailydeliveryDate As Date
            Dim ordertype As Integer
            Dim proratedtype As Integer
            Dim customerinfotype As String
            Dim selffcstflag As String
            Dim selffcstdeleteflag As String
            Dim shipto As String
            Dim billingto As String
            Dim itemNo As String
            Dim demandstatus As String
            Dim shipprocesstype As String
            Dim deliveryinstrflag As String
            Dim totalshipqty As Decimal?
            Dim shipstocklocation As String
            Dim infotype As String
            Dim reconciletype As Integer
            Dim profitcenter As String
            Dim profitcenterCSM As String
            Dim errMsg As String

            Dim itemstatus As String = ""
            Dim infotypecode As String = ""


            Dim isTruncated As Boolean = False
#If CalenderType Then
            Dim calType As String = "00001"
            Dim expiryDate As Date?
            Dim effectiveDate As Date?
#End If

            ' 戻り値となる受注データリストの初期化
            Dim rows As New List(Of OrdersStageRow)()

            'ファイル内の行インデックス
            Dim fileidx As Integer = 0

            '取引先設定IDのPC   （必須）
            'CUSTOMER_SETTING_MSTより取得
            profitcenterCSM = ""
            errMsg = ""
            If _oderStageRepo.GetProfitCenterFromCSM(CustomerSettingId, profitcenterCSM, errMsg) = False Then
                'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                'ErrFlg = True
            End If

            Dim productCache = _oderStageRepo.CreateProductMasterCache(customerCode)
            Dim ProfitCenterCache = _oderStageRepo.CreateProfitCenterCache()

            'ファイル読み込み
            Select Case mapResult.FileType
                Case "CSV", "TSV"
                    'CSV(カンマ区切り) TSV(タブ区切り) 

                    '許可する拡張子のリスト（小文字で定義）
                    Dim allowedExtensions As New List(Of String) From {".csv", ".txt"}

                    'ファイルパスから拡張子を取得
                    Dim fileExtension As String = Path.GetExtension(strWorkFile).ToLower()

                    '拡張子チェック
                    If Not allowedExtensions.Contains(fileExtension) Then
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　許可されていないファイル形式です。")
                        'Continue For
                        Return False
                    End If

                    Dim config As New CsvConfiguration(CultureInfo.InvariantCulture)
                    config.Delimiter = mapResult.Delimiter            '区切り文字
                    config.HasHeaderRecord = If(mapResult.HeaderFlag = "Y", True, False)      ' 1行目がヘッダー（列名）の場合
                    config.TrimOptions = TrimOptions.Trim ' 前後の余計な空白を自動で消す

                    If mapResult.Enclosure <> "" Then
                        config.Quote = mapResult.Enclosure               '囲い文字
                    Else
                        config.Mode = CsvMode.NoEscape
                    End If


                    '2026/10/19 重複データ(同一受注区分、同一客先発注No、同一客先品目No)除外処理を追加
                    Dim keyCounts As New Dictionary(Of String, Integer)()

                    Using preStmRdr As New IO.StreamReader(strWorkFile, MapEncoding(mapResult.CharSet))
                        Using precsv As New CsvHelper.CsvReader(preStmRdr, config)
                            Dim preIdx As Integer = 1

                            ' ヘッダーの存在チェック
                            If mapResult.HeaderFlag = "Y" Then
                                precsv.Read()
                                precsv.ReadHeader()
                                preIdx += 1
                            End If

                            ' データ開始行の手前までスキップ
                            While preIdx < mapResult.DataStartRowIndex - 1
                                precsv.Read()
                                preIdx += 1
                            End While

                            ' 全行を走査してカウント
                            While precsv.Read()

                                Dim PreOrdertype As String = ""
                                'フォルダタイプで処理分岐
                                If FolderType = 4 Then
                                    '受注区分   (混在フォルダの場合は必須)
                                    PreOrdertype = If(precsv.ColumnCount > mapResult.nJutyuKubun AndAlso mapResult.nJutyuKubun > -1, precsv.GetField(mapResult.nJutyuKubun).Trim(), "")
                                Else
                                    '受注区分   (任意)
                                    PreOrdertype = FolderType
                                End If

                                If PreOrdertype <> "2" AndAlso PreOrdertype <> "3" Then
                                    '内示データは対象外
                                    Continue While ' カウントせず、次の行の読み込みへ飛ばす
                                End If

                                '客先発注No
                                Dim preCustomerOrderNo As String = ""
                                preCustomerOrderNo = If(precsv.ColumnCount > mapResult.nKyakusakiHattyuNo AndAlso mapResult.nKyakusakiHattyuNo > -1, precsv.GetField(mapResult.nKyakusakiHattyuNo).Trim(), "")

                                If String.IsNullOrEmpty(preCustomerOrderNo?.Trim()) Then
                                    '客先発注Noが取得できない場合
                                    Continue While ' カウントせず、次の行の読み込みへ飛ばす
                                End If

                                '客先品目No
                                Dim preCustomerItemNo As String = ""
                                preCustomerItemNo = If(precsv.ColumnCount > mapResult.nKyakusakiHinmokuNo AndAlso mapResult.nKyakusakiHinmokuNo > -1, precsv.GetField(mapResult.nKyakusakiHinmokuNo).Trim(), "")

                                '製品コード
                                Dim preProductcode As String = ""
                                preProductcode = If(precsv.ColumnCount > mapResult.nSeihinCode AndAlso mapResult.nSeihinCode > -1, precsv.GetField(mapResult.nSeihinCode).Trim(), "")

                                '品目No
                                'STRAMMIC.PRDSLSODRMより取得
                                itemNo = ""
                                errMsg = ""

                                'Phase2対応
                                If spprocessType = 0 Then
                                    '特殊処理=0は、通常取引先
                                    _oderStageRepo.GetProductCode(customerCode, preCustomerItemNo, preProductcode, itemNo, errMsg)

                                ElseIf spprocessType = 1 Then
                                    '特殊処理=1は、スズキ
                                    If mapResult.nSuzukiInfoTypeCode > -1 Then
                                        infotypecode = If(precsv.ColumnCount > mapResult.nSuzukiInfoTypeCode AndAlso mapResult.nSuzukiInfoTypeCode > -1, precsv.GetField(mapResult.nSuzukiInfoTypeCode).Trim(), "")
                                    End If

                                    _oderStageRepo.GetProductCode1(customerCode, preCustomerItemNo, infotypecode, itemNo, errMsg)

                                ElseIf spprocessType = 2 Then
                                    '特殊加工=2は、ヤマハ(IM以外)
                                    '品目ステータスを取得
                                    If mapResult.nYamahaItemStatus > -1 Then
                                        itemstatus = If(precsv.ColumnCount > mapResult.nYamahaItemStatus AndAlso mapResult.nYamahaItemStatus > -1, precsv.GetField(mapResult.nYamahaItemStatus).Trim(), "")
                                    End If

                                    _oderStageRepo.GetProductCode3(productCache, customerCode, preCustomerItemNo, itemstatus, itemNo, errMsg)

                                End If

                                If String.IsNullOrEmpty(preCustomerItemNo?.Trim()) Then
                                    '客先品目Noが取得できない場合
                                    Continue While ' カウントせず、次の行の読み込みへ飛ばす
                                End If

                                '品目NoのPC
                                Dim preProfitCenter As String = ""
                                _oderStageRepo.GetProfitCenter3(ProfitCenterCache, itemNo, preProfitCenter, errMsg)


                                If String.IsNullOrEmpty(profitcenterCSM) OrElse String.IsNullOrEmpty(preProfitCenter) OrElse profitcenterCSM <> preProfitCenter Then
                                    '取引先設定IDのPCと品目NoのPCが不一致
                                    Continue While ' カウントせず、次の行の読み込みへ飛ばす
                                End If

                                ' 製品コード
                                Dim customerProductCode As String = ""
                                customerProductCode = If(precsv.ColumnCount > mapResult.nSeihinCode AndAlso mapResult.nSeihinCode > -1, precsv.GetField(mapResult.nSeihinCode).Trim(), "")


                                '複合キーの作成(受注区分_客先発注No_客先品目No)
                                Dim uniqueKey As String = $"{PreOrdertype}_{preCustomerOrderNo}_{preCustomerItemNo}"

                                '辞書にカウントを記録
                                If keyCounts.ContainsKey(uniqueKey) Then
                                    keyCounts(uniqueKey) += 1
                                Else
                                    keyCounts.Add(uniqueKey, 1)
                                End If
                            End While
                        End Using
                    End Using
                    '--

                    Using StmRdr As New IO.StreamReader(strWorkFile, MapEncoding(mapResult.CharSet))

                        Using csv As New CsvReader(StmRdr, config)

                            fileidx = 1

                            'ヘッダーの存在チェック
                            If mapResult.HeaderFlag = "Y" Then
                                '/// 1行目のヘッダー行を飛ばす
                                csv.Read()
                                csv.ReadHeader()    'ヘッダーとして登録
                                fileidx += 1
                            End If

                            'データ開始行の手前までポインタを空打ちして進める
                            While fileidx < mapResult.DataStartRowIndex - 1
                                csv.Read()
                                fileidx += 1
                            End While

                            While csv.Read()

                                '初期化
                                strTempDate = ""  '日付検証用
                                strQtyValue = ""  '数値検証用
                                customerorderNo = ""
                                orderDate = Nothing
                                dueDate = Nothing
                                customeritemNo = ""
                                demandqty = 0
                                demandunit = ""
                                currencycode = ""
                                productcode = ""
                                remarks = ""
                                deliverycode = ""
                                predailyorderqty = 0
                                predailydeliveryDate = Nothing
                                ordertype = 0
                                proratedtype = 1
                                customerinfotype = ""
                                selffcstflag = ""
                                selffcstdeleteflag = ""
                                shipto = ""
                                billingto = ""
                                itemNo = ""
                                demandstatus = ""
                                shipprocesstype = ""
                                deliveryinstrflag = ""
                                totalshipqty = 0
                                shipstocklocation = ""
                                infotype = ""
                                reconciletype = 1
                                'profitcenterCSM = ""
                                profitcenter = ""
                                itemstatus = ""
                                infotypecode = ""

                                errMsg = ""

                                ErrFlg = False

                                '2026/10/19 重複データ(同一受注区分、同一客先発注No、同一客先品目No)除外処理を追加
                                Dim PreOrdertype As String = ""
                                'フォルダタイプで処理分岐
                                If FolderType = 4 Then
                                    '受注区分   (混在フォルダの場合は必須)
                                    PreOrdertype = If(csv.ColumnCount > mapResult.nJutyuKubun AndAlso mapResult.nJutyuKubun > -1, csv.GetField(mapResult.nJutyuKubun).Trim(), "")
                                Else
                                    '受注区分   (任意)
                                    PreOrdertype = FolderType
                                End If

                                '客先発注No
                                customerorderNo = If(csv.ColumnCount > mapResult.nKyakusakiHattyuNo AndAlso mapResult.nKyakusakiHattyuNo > -1, csv.GetField(mapResult.nKyakusakiHattyuNo).Trim(), "")

                                '客先品目No   (任意)
                                If mapResult.nKyakusakiHinmokuNo > -1 Then
                                    customeritemNo = If(csv.ColumnCount > mapResult.nKyakusakiHinmokuNo AndAlso mapResult.nKyakusakiHinmokuNo > -1, csv.GetField(mapResult.nKyakusakiHinmokuNo).Trim(), "")
                                End If

                                '製品コード  （任意）
                                If mapResult.nSeihinCode > -1 Then
                                    productcode = If(csv.ColumnCount > mapResult.nSeihinCode AndAlso mapResult.nSeihinCode > -1, csv.GetField(mapResult.nSeihinCode).Trim(), "")
                                End If

                                '品目No   （必須）
                                'STRAMMIC.PRDSLSODRMより取得
                                itemNo = ""
                                errMsg = ""

                                'Phase2対応
                                If spprocessType = 0 Then
                                    '特殊処理=0は、通常取引先
                                    If _oderStageRepo.GetProductCode(customerCode, customeritemNo, productcode, itemNo, errMsg) = False Then
                                        errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        'fileidx += 1
                                        errcnt += 1
                                        '品目Noが取得できなかった場合、エラーメッセージあり、エラーカウントする、また品目NoのPCも取得できないのでこの先のPC一致チェックで取込対象外となる
                                        'ErrFlg = True
                                    End If

                                ElseIf spprocessType = 1 Then
                                    '特殊処理=1は、スズキ
                                    If mapResult.nSuzukiInfoTypeCode > -1 Then
                                        infotypecode = If(csv.ColumnCount > mapResult.nSuzukiInfoTypeCode AndAlso mapResult.nSuzukiInfoTypeCode > -1, csv.GetField(mapResult.nSuzukiInfoTypeCode).Trim(), "")
                                    End If
                                    If _oderStageRepo.GetProductCode1(customerCode, customeritemNo, infotypecode, itemNo, errMsg) = False Then
                                        errors.Add($"取引先コード{customerCode}　取込ファイル[{TorikomiFile} ]　row {fileidx}：{errMsg}:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        'fileidx += 1
                                        errcnt += 1
                                        '品目Noが取得できなかった場合、エラーメッセージあり、エラーカウントする、また品目NoのPCも取得できないのでこの先のPC一致チェックで取込対象外となる
                                        'errflg = true
                                    End If

                                ElseIf spprocessType = 2 Then
                                    '特殊加工=2は、ヤマハ(IM以外)
                                    '品目ステータスを取得
                                    If mapResult.nYamahaItemStatus > -1 Then
                                        itemstatus = If(csv.ColumnCount > mapResult.nYamahaItemStatus AndAlso mapResult.nYamahaItemStatus > -1, csv.GetField(mapResult.nYamahaItemStatus).Trim(), "")
                                    End If

                                    'If _oderStageRepo.GetProductCode2(customerCode, customeritemNo, itemstatus, itemNo, errMsg) = False Then
                                    '    errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                                    '    fileidx += 1
                                    '    errcnt += 1
                                    '    '品目Noが取得できなかった場合、エラーメッセージあり、エラーカウントする、また品目NoのPCも取得できないのでこの先のPC一致チェックで取込対象外となる
                                    '    'ErrFlg = True
                                    'End If
                                    If _oderStageRepo.GetProductCode3(productCache, customerCode, customeritemNo, itemstatus, itemNo, errMsg) = False Then
                                        errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        'fileidx += 1
                                        errcnt += 1
                                        '品目Noが取得できなかった場合、エラーメッセージあり、エラーカウントする、また品目NoのPCも取得できないのでこの先のPC一致チェックで取込対象外となる
                                        'ErrFlg = True
                                    End If

                                End If


                                '品目NoのPC   （必須）
                                'STRAMMIC.USRDEFFLDFより取得
                                profitcenter = ""
                                errMsg = ""
                                'If _oderStageRepo.GetProfitCenter(itemNo, profitcenter, errMsg) = False Then
                                '    'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                                '    'ErrFlg = True
                                'End If
                                If _oderStageRepo.GetProfitCenter3(ProfitCenterCache, itemNo, profitcenter, errMsg) = False Then
                                    'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                                    'ErrFlg = True
                                End If

                                '複合キーの作成(受注区分_客先発注No_客先品目No)
                                Dim uniqueKey As String = $"{PreOrdertype}_{customerorderNo}_{customeritemNo}"
                                '--

                                '取引先設定IDのPCと同じPCのみ取込対象とする
                                If String.IsNullOrEmpty(profitcenterCSM) OrElse String.IsNullOrEmpty(profitcenter) OrElse profitcenterCSM <> profitcenter Then
                                    'PCが違う場合は取込しない、エラーメッセージなし、エラーカウントしない、ファイル移動もなし
                                    'Debug用
                                    fileidx += 1
                                    Continue While

                                End If

                                '2026/10/19 重複データ(同一受注区分、同一客先発注No、同一客先品目No)除外処理を追加
                                If (PreOrdertype = "2" OrElse PreOrdertype = "3") AndAlso
                                        Not String.IsNullOrEmpty(customerorderNo) AndAlso
                                        Not String.IsNullOrEmpty(customeritemNo) Then
                                    '処理区分=2:確定 または 3:納入指示で客先発注Noと客先品目Noがある場合のみ、重複チェックを行う
                                    If keyCounts.ContainsKey(uniqueKey) AndAlso keyCounts(uniqueKey) > 1 Then
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：客先発注No、客先品目Noが重複しています。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        '受注区分、客先発注No、客先品目Noが重複している場合は取込しない、エラーメッセージあり、ファイル移動もなし
                                        fileidx += 1
                                        errcnt += 1
                                        Continue While
                                    End If

                                End If
                                '--

                                'フォルダタイプで処理分岐
                                If FolderType = 4 Then

                                    '受注区分   (混在フォルダの場合は必須)
                                    strQtyValue = If(csv.ColumnCount > mapResult.nJutyuKubun AndAlso mapResult.nJutyuKubun > -1, csv.GetField(mapResult.nJutyuKubun).Trim(), "")
                                    If String.IsNullOrEmpty(strQtyValue) Then
                                        '必須チェック
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：受注区分が空です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        ErrFlg = True
                                    ElseIf Not Decimal.TryParse(strQtyValue, ordertype) Then
                                        '数値チェック
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：受注区分が不正な値です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        ErrFlg = True
                                    End If

                                    '分割区分   (混在フォルダの場合は必須)
                                    strQtyValue = If(csv.ColumnCount > mapResult.nBunkatuKubun AndAlso mapResult.nBunkatuKubun > -1, csv.GetField(mapResult.nBunkatuKubun).Trim(), "")
                                    If String.IsNullOrEmpty(strQtyValue) Then
                                        '必須チェック
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：分割区分が空です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        ErrFlg = True
                                    ElseIf Not Decimal.TryParse(strQtyValue, proratedtype) Then
                                        '数値チェック
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：分割区分が不正な値です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        ErrFlg = True
                                    End If

                                Else

                                    '受注区分   (任意)
                                    ordertype = FolderType

                                    '分割区分   (任意)
                                    'IMP_RULE_MSTより取得
                                    proratedtype = 1
                                    errMsg = ""
                                    If _oderStageRepo.GetProratedType(CustomerSettingId, FolderType, proratedtype, errMsg) = False Then
                                        'errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：客先発注Noが空です。")
                                        'ErrFlg = True
                                    End If

                                End If

                                '客先発注No   (ordertype = 1:内示は任意、2:確定と3：納入指示は必須)
                                customerorderNo = If(csv.ColumnCount > mapResult.nKyakusakiHattyuNo AndAlso mapResult.nKyakusakiHattyuNo > -1, csv.GetField(mapResult.nKyakusakiHattyuNo).Trim(), "")
                                If ordertype = 2 OrElse ordertype = 3 Then
                                    'ordertype = 1:内示は任意、2:確定と3：納入指示は必須
                                    If String.IsNullOrEmpty(customerorderNo) Then
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：客先発注Noが空です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        ErrFlg = True
                                    End If
                                End If

                                '受注日   (任意)
                                strTempDate = If(csv.ColumnCount > mapResult.nJutyuuBi AndAlso mapResult.nJutyuuBi > -1, csv.GetField(mapResult.nJutyuuBi).Trim(), "")
                                If String.IsNullOrEmpty(strTempDate) Then
                                    orderDate = CDate("1900/01/01")
                                Else
                                    ' 日付変換を試みる（yyyy/MM/dd形式）
                                    If Not DateTime.TryParseExact(strTempDate, formats,
                                            System.Globalization.CultureInfo.InvariantCulture,
                                            System.Globalization.DateTimeStyles.None,
                                            orderDate) Then
                                        ' 変換に失敗した場合（空文字や不正な値など）のデフォルト値
                                        orderDate = CDate("1900/01/01")
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：受注日が不正な値です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        ErrFlg = True
                                    End If
                                End If

                                '希望納期   (必須)
                                strTempDate = If(csv.ColumnCount > mapResult.nKibouNouki AndAlso mapResult.nKibouNouki > -1, csv.GetField(mapResult.nKibouNouki).Trim(), "")
                                If String.IsNullOrEmpty(strTempDate) Then
                                    '必須チェック
                                    dueDate = CDate("1900/01/01")
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：希望納期が空です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    ErrFlg = True
                                Else
                                    If Not DateTime.TryParseExact(strTempDate, formats,
                                            System.Globalization.CultureInfo.InvariantCulture,
                                            System.Globalization.DateTimeStyles.None,
                                            dueDate) Then
                                        ' 変換に失敗した場合（空文字や不正な値など）のデフォルト値
                                        dueDate = CDate("1900/01/01")
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：希望納期が不正な値です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        ErrFlg = True
                                    End If
                                End If

                                '日割前納期 ※希望納期をセット （希望納期が必須）
                                predailydeliveryDate = dueDate

                                '需要数   (必須)
                                strQtyValue = If(csv.ColumnCount > mapResult.nJuyouSuu AndAlso mapResult.nJuyouSuu > -1, csv.GetField(mapResult.nJuyouSuu).Trim(), "")
                                If String.IsNullOrEmpty(strQtyValue) Then
                                    '必須チェック
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：需要数が空です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    ErrFlg = True
                                ElseIf Not Decimal.TryParse(strQtyValue, demandqty) Then
                                    '数値チェック
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：需要数が不正な値です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    ErrFlg = True
                                End If

                                '日割前受注数 ※需要数をセット　（需要数が必須）
                                predailyorderqty = demandqty

                                '自社予測フラグ   (任意)
                                selffcstflag = If(csv.ColumnCount > mapResult.nJishaYosokuFlag AndAlso mapResult.nJishaYosokuFlag > -1, csv.GetField(mapResult.nJishaYosokuFlag).Trim(), "")

                                '自社予測削除フラグ   (自社予測フラグ = Yの時は必須)
                                selffcstdeleteflag = If(csv.ColumnCount > mapResult.nJishaYosokuDelFlag AndAlso mapResult.nJishaYosokuDelFlag > -1, csv.GetField(mapResult.nJishaYosokuDelFlag).Trim(), "")
                                If selffcstflag = "Y" AndAlso String.IsNullOrEmpty(selffcstdeleteflag) Then
                                    'errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：自社予測フラグが'Y'ですが、自社予測削除フラグが取得できないか空です。")
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：自社予測削除フラグが空です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    ErrFlg = True
                                End If

                                '需要ステイタス    （固定値）
                                demandstatus = If(ordertype = 1, "F", "O")

                                '累計出荷数    （固定値）
                                If ordertype = 1 Then
                                    totalshipqty = Nothing
                                Else
                                    totalshipqty = 0
                                End If

                                '出荷プロセスタイプ    （固定値）
                                Select Case ordertype
                                    Case 1
                                        shipprocesstype = "O"
                                    Case 2
                                        shipprocesstype = "E"
                                    Case 3
                                        shipprocesstype = "K"
                                End Select

                                '納入指示フラグ    （固定値）
                                deliveryinstrflag = If(ordertype = 3, "Y", "N")

                                '通貨コード  （任意）
                                If mapResult.nTukaCode > -1 Then
                                    '取得ファイルに存在
                                    currencycode = If(csv.ColumnCount > mapResult.nTukaCode AndAlso mapResult.nTukaCode > -1, csv.GetField(mapResult.nTukaCode).Trim(), "")
                                Else
                                    '取得できない場合はSTRAMMIC.SECTMより取得
                                    currencycode = ""
                                    errMsg = ""
                                    If _oderStageRepo.GetCurrencyCode(customerCode, currencycode, errMsg) = False Then
                                        'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                                        'ErrFlg = True
                                    End If
                                End If

                                '客先品目No   (任意)
                                If mapResult.nKyakusakiHinmokuNo > -1 Then
                                    customeritemNo = If(csv.ColumnCount > mapResult.nKyakusakiHinmokuNo AndAlso mapResult.nKyakusakiHinmokuNo > -1, csv.GetField(mapResult.nKyakusakiHinmokuNo).Trim(), "")
                                End If

                                '製品コード  （任意）
                                If mapResult.nSeihinCode > -1 Then
                                    productcode = If(csv.ColumnCount > mapResult.nSeihinCode AndAlso mapResult.nSeihinCode > -1, csv.GetField(mapResult.nSeihinCode).Trim(), "")
                                End If

                                '品目No   （必須）
                                'STRAMMIC.PRDSLSODRMより取得
                                itemNo = ""
                                errMsg = ""

                                'Phase2対応
                                'If spprocessType <> 2 Then
                                If spprocessType = 0 Then
                                    If _oderStageRepo.GetProductCode(customerCode, customeritemNo, productcode, itemNo, errMsg) = False Then
                                        errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        ErrFlg = True
                                    End If

                                ElseIf spprocessType = 1 Then
                                    '特殊加工=1は、スズキ
                                    'スズキ情報区分コードを取得
                                    If mapResult.nSuzukiInfoTypeCode > -1 Then
                                        infotypecode = If(csv.ColumnCount > mapResult.nSuzukiInfoTypeCode AndAlso mapResult.nSuzukiInfoTypeCode > -1, csv.GetField(mapResult.nSuzukiInfoTypeCode).Trim(), "")
                                    End If
                                    If _oderStageRepo.GetProductCode1(customerCode, customeritemNo, infotypecode, itemNo, errMsg) = False Then
                                        errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        ErrFlg = True
                                    End If

                                ElseIf spprocessType = 2 Then
                                    '特殊加工=2は、ヤマハ(IM以外)
                                    '品目ステータスを取得
                                    If mapResult.nYamahaItemStatus > -1 Then
                                        itemstatus = If(csv.ColumnCount > mapResult.nYamahaItemStatus AndAlso mapResult.nYamahaItemStatus > -1, csv.GetField(mapResult.nYamahaItemStatus).Trim(), "")
                                    End If

                                    'If _oderStageRepo.GetProductCode2(customerCode, customeritemNo, itemstatus, itemNo, errMsg) = False Then
                                    '    errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                                    '    ErrFlg = True
                                    'End If
                                    If _oderStageRepo.GetProductCode3(productCache, customerCode, customeritemNo, itemstatus, itemNo, errMsg) = False Then
                                        errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        ErrFlg = True
                                    End If

                                End If


                                '需要単位   （任意）
                                'STRAMMIC.ITEMMより取得
                                demandunit = ""
                                errMsg = ""
                                If _oderStageRepo.GetDemandUnit(productcode, demandunit, errMsg) = False Then
                                    'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                                    'ErrFlg = True
                                End If

                                'コメント   （任意）
                                remarks = If(csv.ColumnCount > mapResult.nComment AndAlso mapResult.nComment > -1, csv.GetField(mapResult.nComment).Trim(), "")

                                '納入先コード   （任意）
                                deliverycode = If(csv.ColumnCount > mapResult.nNonyusakiCode AndAlso mapResult.nNonyusakiCode > -1, csv.GetField(mapResult.nNonyusakiCode).Trim(), "")

                                '出荷在庫場所   （任意）
                                'STRAMMIC.ITEMMより取得
                                shipstocklocation = ""
                                errMsg = ""
                                'If _oderStageRepo.GetShipStockLocation(customerCode, deliverycode, shipstocklocation, errMsg) = False Then
                                If _oderStageRepo.GetShipStockLocation(productcode, shipstocklocation, errMsg) = False Then
                                    'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                                    'ErrFlg = True
                                End If

                                '取引先情報区分   （任意）
                                customerinfotype = If(csv.ColumnCount > mapResult.nTorihikisakiJohoKubun AndAlso mapResult.nTorihikisakiJohoKubun > -1, csv.GetField(mapResult.nTorihikisakiJohoKubun).Trim(), "")

                                '情報区分   （任意）
                                'INFO_TYPE_MSTより取得
                                infotype = ""
                                errMsg = ""
                                If _oderStageRepo.GetInfoType(CustomerSettingId, customerinfotype, infotype, errMsg) = False Then
                                    'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                                    'ErrFlg = True
                                End If

                                '消込条件区分 ※順次/同月まで/同月内のみ   （任意）
                                'IMP_RULE_MSTより取得
                                reconciletype = 1
                                errMsg = ""
                                If _oderStageRepo.GetReconcileType(CustomerSettingId, FolderType, reconciletype, errMsg) = False Then
                                    'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                                    'ErrFlg = True
                                End If

                                '出荷先　   （必須）　
                                'STRAMMIC.SECTMより取得
                                shipto = ""
                                errMsg = ""
                                If _oderStageRepo.GetShipTo(customerCode, deliverycode, shipto, errMsg) = False Then
                                    errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    ErrFlg = True
                                End If

                                '請求先    (任意）
                                'STRAMMIC.SECTMより取得
                                billingto = ""
                                errMsg = ""
                                If _oderStageRepo.GetBillingTo(customerCode, billingto, errMsg) = False Then
                                    'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                                    'ErrFlg = True
                                End If


                                '--------------
#If CalenderType Then
                                ' 有効日/失効日 取得
                                If (_oderStageRepo.GetExpiryEffectiveDate(productcode, expiryDate, effectiveDate, errMsg) = False) Then
                                    'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {recordIdx}：{errMsg}:{customerItemNo}")
                                End If

                                ' CalenderType 取得
                                calType = repsec.GetCalenderType(tran.Connection, tran, customerCode, shipstocklocation)
                                If (String.IsNullOrEmpty(calType)) Then
                                    calType = "00001"
                                End If
#End If
                                '--------------

                                '-----------------
                                '桁チェック
                                '-----------------
                                '受注区分
                                ordertype = SafeVarcharLength(ordertype, 1, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：受注区分が桁数超過のためトリミングされました。")
                                End If
                                '分割区分
                                proratedtype = SafeVarcharLength(proratedtype, 1, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：分割区分が桁数超過のためトリミングされました。")
                                End If
                                '客先発注No
                                customerorderNo = SafeVarcharLength(customerorderNo, 40, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：客先発注Noが桁数超過のためトリミングされました。")
                                End If
                                '需要数
                                demandqty = Convert.ToDecimal(SafeVarcharLength(demandqty.ToString(), 10, isTruncated))
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：需要数が桁数超過のためトリミングされました。")
                                End If
                                '自社予測フラグ
                                selffcstflag = SafeVarcharLength(selffcstflag, 1, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：自社予測フラグが桁数超過のためトリミングされました。")
                                End If
                                '自社予測削除フラグ
                                selffcstdeleteflag = SafeVarcharLength(selffcstdeleteflag, 1, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：自社予測削除フラグが桁数超過のためトリミングされました。")
                                End If
                                '通貨コード
                                currencycode = SafeVarcharLength(currencycode, 3, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：通貨コードが桁数超過のためトリミングされました。")
                                End If
                                '客先品目No
                                customeritemNo = SafeVarcharLength(customeritemNo, 45, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：客先品目Noが桁数超過のためトリミングされました。")
                                End If
                                '製品コード
                                productcode = SafeVarcharLength(productcode, 45, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：製品コードが桁数超過のためトリミングされました。")
                                End If
                                '品目No
                                itemNo = SafeVarcharLength(itemNo, 45, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：品目Noが桁数超過のためトリミングされました。")
                                End If
                                '需要単位
                                demandunit = SafeVarcharLength(demandunit, 4, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：需要単位が桁数超過のためトリミングされました。")
                                End If
                                'コメント
                                remarks = SafeVarcharLength(remarks, 45, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：コメントが桁数超過のためトリミングされました。")
                                End If
                                '納入先コード
                                deliverycode = SafeVarcharLength(deliverycode, 25, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：納入先コードが桁数超過のためトリミングされました。")
                                End If
                                '出荷在庫場所
                                shipstocklocation = SafeVarcharLength(shipstocklocation, 25, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：出荷在庫場所が桁数超過のためトリミングされました。")
                                End If
                                '取引先情報区分
                                customerinfotype = SafeVarcharLength(customerinfotype, 50, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：取引先情報区分が桁数超過のためトリミングされました。")
                                End If
                                '情報区分
                                infotype = SafeVarcharLength(infotype, 1, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：情報区分が桁数超過のためトリミングされました。")
                                End If
                                '消込条件区分
                                reconciletype = SafeVarcharLength(reconciletype, 1, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：消込条件区分が桁数超過のためトリミングされました。")
                                End If
                                '出荷先
                                shipto = SafeVarcharLength(shipto, 25, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：出荷先が桁数超過のためトリミングされました。")
                                End If
                                '請求先
                                billingto = SafeVarcharLength(billingto, 25, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：請求先が桁数超過のためトリミングされました。")
                                End If
                                '-----------------

                                'ここまででエラーフラグがあれば登録しない
                                If ErrFlg = True Then

                                    'ErrCustomerCode = customerCode
                                    'ErrTorikomiFile = TorikomiFile

                                    fileidx += 1
                                    errcnt += 1
                                    ErrFileFlg = True
                                    Continue While
                                End If

                                '受注ワーク登録用リストへ格納
#If CalenderType Then
                                rowsForTemp2.Add(New OrdersStageRow With {
                                        .CustomerSettingId = CustomerSettingId,
                                        .CustomerCode = customerCode,
                                        .BillingTo = billingto,
                                        .CustomerOrderNo = customerorderNo,
                                        .DemandStatus = demandstatus,
                                        .ShipTo = shipto,
                                        .OrderDate = orderDate,
                                        .DueDate = FormatDate(dueDate),
                                        .CustomerItemNo = customeritemNo,
                                        .ItemNo = itemNo,
                                        .DemandQty = demandqty,
                                        .DemandUnit = demandunit,
                                        .CurrencyCode = currencycode,
                                        .ShipStockLocation = shipstocklocation,
                                        .CompanyId = "1000",
                                        .ProductCode = productcode,
                                        .BillingStandard = "S",
                                        .ShipProcessType = shipprocesstype,
                                        .DeliveryInstrFlag = deliveryinstrflag,
                                        .Remarks = remarks,
                                        .DeliveryCode = deliverycode,
                                        .TotalShipQty = totalshipqty,
                                        .TransportMethod = "2",
                                        .PreDailyOrderQty = predailyorderqty,
                                        .PreDailyDeliveryDate = predailydeliveryDate,
                                        .ImpFileStageId = impfilestageId,
                                        .OrderType = ordertype,
                                        .ProratedType = proratedtype,
                                        .CustomerInfoType = customerinfotype,
                                        .InfoType = infotype,
                                        .SelfFcstFlag = selffcstflag,
                                        .SelfFcstDeleteFlag = selffcstdeleteflag,
                                        .ReconcileType = reconciletype,
                                        .ImpRunId = newId,
                                        .Status = "IMPORTED",
                                        .ActiveFlag = "Y",
                                        .CustomerOrderLineNo = "0",
                                        .CreatedAt = Now,
                                        .CreatedUserId = UserId,
                                        .CreatedPgId = pgId,
                                        .UpdatedAt = Now,
                                        .UpdatedUserId = UserId,
                                        .UpdatedPgId = pgId,
                                        .CalenderType = calType,
                                        .ExpiryDate = expiryDate,
                                        .EffectiveDate = effectiveDate
                                    })
#Else
                                rowsForTemp2.Add(New OrdersStageRow With {
                                        .CustomerSettingId = CustomerSettingId,
                                        .CustomerCode = customerCode,
                                        .BillingTo = billingto,
                                        .CustomerOrderNo = customerorderNo,
                                        .DemandStatus = demandstatus,
                                        .ShipTo = shipto,
                                        .OrderDate = orderDate,
                                        .DueDate = FormatDate(dueDate),
                                        .CustomerItemNo = customeritemNo,
                                        .ItemNo = itemNo,
                                        .DemandQty = demandqty,
                                        .DemandUnit = demandunit,
                                        .CurrencyCode = currencycode,
                                        .ShipStockLocation = shipstocklocation,
                                        .CompanyId = "1000",
                                        .ProductCode = productcode,
                                        .BillingStandard = "S",
                                        .ShipProcessType = shipprocesstype,
                                        .DeliveryInstrFlag = deliveryinstrflag,
                                        .Remarks = remarks,
                                        .DeliveryCode = deliverycode,
                                        .TotalShipQty = totalshipqty,
                                        .TransportMethod = "2",
                                        .PreDailyOrderQty = predailyorderqty,
                                        .PreDailyDeliveryDate = predailydeliveryDate,
                                        .ImpFileStageId = impfilestageId,
                                        .OrderType = ordertype,
                                        .ProratedType = proratedtype,
                                        .CustomerInfoType = customerinfotype,
                                        .InfoType = infotype,
                                        .SelfFcstFlag = selffcstflag,
                                        .SelfFcstDeleteFlag = selffcstdeleteflag,
                                        .ReconcileType = reconciletype,
                                        .ImpRunId = newId,
                                        .Status = "IMPORTED",
                                        .ActiveFlag = "Y",
                                        .CustomerOrderLineNo = "0",
                                        .CreatedAt = Now,
                                        .CreatedUserId = UserId,
                                        .CreatedPgId = pgId,
                                        .UpdatedAt = Now,
                                        .UpdatedUserId = UserId,
                                        .UpdatedPgId = pgId
                                    })
#End If
                                fileidx += 1

                            End While

                        End Using

                    End Using


                Case "FIXED"
                    '3:FIXED(固定長)
                    'フェーズ2で実装

                    '許可する拡張子のリスト（小文字で定義）
                    Dim allowedExtensions As New List(Of String) From {".txt"}

                    'ファイルパスから拡張子を取得
                    Dim fileExtension As String = Path.GetExtension(strWorkFile).ToLower()

                    '拡張子チェック
                    If Not allowedExtensions.Contains(fileExtension) Then
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　許可されていないファイル形式です。")
                        Return False
                    End If


                Case "EXCEL"
                    '4:EXCEL LIST

                    '許可する拡張子のリスト（小文字で定義）
                    Dim allowedExtensions As New List(Of String) From {".xlsx"}

                    'ファイルパスから拡張子を取得
                    Dim fileExtension As String = Path.GetExtension(strWorkFile).ToLower()

                    '拡張子チェック
                    If Not allowedExtensions.Contains(fileExtension) Then
                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　許可されていないファイル形式です。")
                        'Continue For
                        Return False
                    End If

                    If mapResult.FormatType = "LIST" Then

                        'ワークブックを作成
                        Using objWorkBook As New XLWorkbook(strWorkFile)
                            objWorkBook.Style.Font.SetFontName("Yu Gothic")

                            'ワークシートを作成
                            Dim objSheet As IXLWorksheet

                            'ワークシート指定があれば指定
                            If mapResult.DefaultSheetName <> "" Then
                                objSheet = objWorkBook.Worksheet(mapResult.DefaultSheetName)
                            Else
                                objSheet = objWorkBook.Worksheet(1)
                            End If

                            'データの最終行を取得
                            Dim lastRow = objSheet.LastRowUsed().RowNumber()


                            '2026/10/19 重複データ(同一受注区分、同一客先発注No、同一客先品目No)除外処理を追加
                            Dim keyCounts As New Dictionary(Of String, Integer)()

                            For rowNum As Integer = mapResult.DataStartRowIndex To lastRow

                                Dim xlRow = objSheet.Row(rowNum)

                                Dim PreOrdertype As String = ""
                                'フォルダタイプで処理分岐
                                If FolderType = 4 Then
                                    '受注区分   (混在フォルダの場合は必須)
                                    PreOrdertype = If(mapResult.nJutyuKubun > 0, xlRow.Cell(mapResult.nJutyuKubun).GetValue(Of String)().Trim(), "")
                                Else
                                    '受注区分   (任意)
                                    PreOrdertype = FolderType
                                End If

                                If PreOrdertype <> "2" AndAlso PreOrdertype <> "3" Then
                                    '内示データは対象外
                                    Continue For ' カウントせず、次の行の読み込みへ飛ばす
                                End If

                                '客先発注No   (ordertype = 1:内示は任意、2:確定と3：納入指示は必須)
                                Dim preCustomerOrderNo As String = ""
                                preCustomerOrderNo = If((mapResult.nKyakusakiHattyuNo) > 0, xlRow.Cell(mapResult.nKyakusakiHattyuNo).GetValue(Of String)().Trim(), "")

                                If String.IsNullOrEmpty(preCustomerOrderNo?.Trim()) Then
                                    '客先発注Noが取得できない場合
                                    Continue For ' カウントせず、次の行の読み込みへ飛ばす
                                End If

                                '客先品目No
                                Dim preCustomerItemNo As String = ""
                                preCustomerItemNo = If((mapResult.nKyakusakiHinmokuNo) > 0, xlRow.Cell(mapResult.nKyakusakiHinmokuNo).GetValue(Of String)().Trim(), "")

                                '製品コード
                                Dim preProductcode As String = ""
                                preProductcode = If(mapResult.nSeihinCode > 0, xlRow.Cell(mapResult.nSeihinCode).GetValue(Of String)().Trim(), "")

                                '品目No
                                'STRAMMIC.PRDSLSODRMより取得
                                itemNo = ""
                                errMsg = ""

                                'Phase2対応
                                If spprocessType = 0 Then
                                    '特殊処理=0は、通常取引先
                                    _oderStageRepo.GetProductCode(customerCode, preCustomerItemNo, preProductcode, itemNo, errMsg)

                                ElseIf spprocessType = 1 Then
                                    '特殊加工=1は、スズキ
                                    'スズキ情報区分コードを取得
                                    If mapResult.nSuzukiInfoTypeCode > 0 Then
                                        infotypecode = If(mapResult.nSuzukiInfoTypeCode > 0, xlRow.Cell(mapResult.nSuzukiInfoTypeCode).GetValue(Of String)().Trim(), "")
                                    End If

                                    _oderStageRepo.GetProductCode1(customerCode, preCustomerItemNo, infotypecode, itemNo, errMsg)

                                ElseIf spprocessType = 2 Then
                                    '特殊加工=2は、ヤマハ(IM以外)
                                    '品目ステータスを取得
                                    If mapResult.nYamahaItemStatus > 0 Then
                                        itemstatus = If(mapResult.nYamahaItemStatus > 0, xlRow.Cell(mapResult.nYamahaItemStatus).GetValue(Of String)().Trim(), "")
                                    End If

                                    _oderStageRepo.GetProductCode3(productCache, customerCode, preCustomerItemNo, itemstatus, itemNo, errMsg)

                                End If

                                If String.IsNullOrEmpty(preCustomerItemNo?.Trim()) Then
                                    '客先品目Noが取得できない場合
                                    Continue For ' カウントせず、次の行の読み込みへ飛ばす
                                End If

                                '品目NoのPC
                                Dim preProfitCenter As String = ""
                                _oderStageRepo.GetProfitCenter3(ProfitCenterCache, itemNo, preProfitCenter, errMsg)

                                If String.IsNullOrEmpty(profitcenterCSM) OrElse String.IsNullOrEmpty(preProfitCenter) OrElse profitcenterCSM <> preProfitCenter Then
                                    '取引先設定IDのPCと品目NoのPCが不一致
                                    Continue For ' カウントせず、次の行の読み込みへ飛ばす
                                End If

                                '複合キーの作成(受注区分_客先発注No_客先品目No)
                                Dim uniqueKey As String = $"{PreOrdertype}_{preCustomerOrderNo}_{preCustomerItemNo}"

                                '辞書にカウントを記録
                                If keyCounts.ContainsKey(uniqueKey) Then
                                    keyCounts(uniqueKey) += 1
                                Else
                                    keyCounts.Add(uniqueKey, 1)
                                End If

                            Next
                            '--


                            fileidx = mapResult.DataStartRowIndex

                            'データ開始行からスタート
                            For rowNum As Integer = mapResult.DataStartRowIndex To lastRow

                                Dim xlRow = objSheet.Row(rowNum)

                                '初期化
                                strTempDate = ""  '日付検証用
                                strQtyValue = ""  '数値検証用
                                customerorderNo = ""
                                orderDate = Nothing
                                dueDate = Nothing
                                customeritemNo = ""
                                demandqty = 0
                                demandunit = ""
                                currencycode = ""
                                productcode = ""
                                remarks = ""
                                deliverycode = ""
                                predailyorderqty = 0
                                predailydeliveryDate = Nothing
                                ordertype = 0
                                proratedtype = 1
                                customerinfotype = ""
                                selffcstflag = ""
                                selffcstdeleteflag = ""
                                shipto = ""
                                billingto = ""
                                itemNo = ""
                                demandstatus = ""
                                shipprocesstype = ""
                                deliveryinstrflag = ""
                                totalshipqty = 0
                                shipstocklocation = ""
                                infotype = ""
                                reconciletype = 1
                                'profitcenterCSM = ""
                                profitcenter = ""
                                itemstatus = ""
                                infotypecode = ""

                                errMsg = ""

                                ErrFlg = False

                                '2026/10/19 重複データ(同一受注区分、同一客先発注No、同一客先品目No)除外処理を追加
                                Dim PreOrdertype As String = ""
                                'フォルダタイプで処理分岐
                                If FolderType = 4 Then
                                    '受注区分   (混在フォルダの場合は必須)
                                    PreOrdertype = If(mapResult.nJutyuKubun > 0, xlRow.Cell(mapResult.nJutyuKubun).GetValue(Of String)().Trim(), "")
                                Else
                                    '受注区分   (任意)
                                    PreOrdertype = FolderType
                                End If

                                '客先発注No
                                customerorderNo = If((mapResult.nKyakusakiHattyuNo) > 0, xlRow.Cell(mapResult.nKyakusakiHattyuNo).GetValue(Of String)().Trim(), "")

                                '客先品目No   (任意)
                                If mapResult.nKyakusakiHinmokuNo > 0 Then
                                    customeritemNo = If(mapResult.nKyakusakiHinmokuNo > 0, xlRow.Cell(mapResult.nKyakusakiHinmokuNo).GetValue(Of String)().Trim(), "")
                                End If

                                '製品コード  （任意）
                                If mapResult.nSeihinCode > 0 Then
                                    productcode = If(mapResult.nSeihinCode > 0, xlRow.Cell(mapResult.nSeihinCode).GetValue(Of String)().Trim(), "")
                                End If

                                '品目No   （必須）
                                'STRAMMIC.PRDSLSODRMより取得
                                itemNo = ""
                                errMsg = ""

                                'Phase2対応
                                If spprocessType = 0 Then
                                    If _oderStageRepo.GetProductCode(customerCode, customeritemNo, productcode, itemNo, errMsg) = False Then
                                        errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        'fileidx += 1
                                        errcnt += 1
                                        '品目Noが取得できなかった場合、エラーメッセージあり、エラーカウントする、また品目NoのPCも取得できないのでこの先のPC一致チェックで取込対象外となる
                                        'ErrFlg = True
                                    End If

                                ElseIf spprocessType = 1 Then
                                    '特殊加工=1は、スズキ
                                    'スズキ情報区分コードを取得
                                    If mapResult.nSuzukiInfoTypeCode > 0 Then
                                        infotypecode = If(mapResult.nSuzukiInfoTypeCode > 0, xlRow.Cell(mapResult.nSuzukiInfoTypeCode).GetValue(Of String)().Trim(), "")
                                    End If

                                    If _oderStageRepo.GetProductCode1(customerCode, customeritemNo, infotypecode, itemNo, errMsg) = False Then
                                        errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        'fileidx += 1
                                        errcnt += 1
                                        '品目Noが取得できなかった場合、エラーメッセージあり、エラーカウントする、また品目NoのPCも取得できないのでこの先のPC一致チェックで取込対象外となる
                                        'ErrFlg = True
                                    End If

                                ElseIf spprocessType = 2 Then
                                    '特殊加工=2は、ヤマハ(IM以外)
                                    '品目ステータスを取得
                                    If mapResult.nYamahaItemStatus > 0 Then
                                        itemstatus = If(mapResult.nYamahaItemStatus > 0, xlRow.Cell(mapResult.nYamahaItemStatus).GetValue(Of String)().Trim(), "")
                                    End If

                                    'If _oderStageRepo.GetProductCode2(customerCode, customeritemNo, itemstatus, itemNo, errMsg) = False Then
                                    '    errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                                    '    fileidx += 1
                                    '    errcnt += 1
                                    '    '品目Noが取得できなかった場合、エラーメッセージあり、エラーカウントする、また品目NoのPCも取得できないのでこの先のPC一致チェックで取込対象外となる
                                    '    'ErrFlg = True
                                    'End If
                                    If _oderStageRepo.GetProductCode3(productCache, customerCode, customeritemNo, itemstatus, itemNo, errMsg) = False Then
                                        errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        'fileidx += 1
                                        errcnt += 1
                                        '品目Noが取得できなかった場合、エラーメッセージあり、エラーカウントする、また品目NoのPCも取得できないのでこの先のPC一致チェックで取込対象外となる
                                        'ErrFlg = True
                                    End If
                                End If

                                '品目NoのPC   （必須）
                                'STRAMMIC.USRDEFFLDFより取得
                                profitcenter = ""
                                errMsg = ""
                                'If _oderStageRepo.GetProfitCenter(itemNo, profitcenter, errMsg) = False Then
                                '    'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                                '    'ErrFlg = True
                                'End If
                                If _oderStageRepo.GetProfitCenter3(ProfitCenterCache, itemNo, profitcenter, errMsg) = False Then
                                    'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                                    'ErrFlg = True
                                End If

                                '複合キーの作成(受注区分_客先発注No_客先品目No)
                                Dim uniqueKey As String = $"{PreOrdertype}_{customerorderNo}_{customeritemNo}"
                                '--

                                '取引先設定IDのPCと同じPCのみ取込対象とする
                                If String.IsNullOrEmpty(profitcenterCSM) OrElse String.IsNullOrEmpty(profitcenter) OrElse profitcenterCSM <> profitcenter Then
                                    'PCが違う場合は取込しない、エラーメッセージなし、エラーカウントしない、ファイル移動もなし
                                    'Debug用
                                    fileidx += 1
                                    Continue For

                                End If

                                '2026/10/19 重複データ(同一受注区分、同一客先発注No、同一客先品目No)除外処理を追加
                                If (PreOrdertype = "2" OrElse PreOrdertype = "3") AndAlso
                                        Not String.IsNullOrEmpty(customerorderNo) AndAlso
                                        Not String.IsNullOrEmpty(customeritemNo) Then
                                    '処理区分=2:確定 または 3:納入指示で客先発注Noと客先品目Noがある場合のみ、重複チェックを行う
                                    If keyCounts.ContainsKey(uniqueKey) AndAlso keyCounts(uniqueKey) > 1 Then
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：客先発注No、客先品目Noが重複しています。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        '受注区分、客先発注No、客先品目Noが重複している場合は取込しない、エラーメッセージあり、ファイル移動もなし
                                        fileidx += 1
                                        errcnt += 1
                                        Continue For
                                    End If

                                End If
                                '--

                                'フォルダタイプで処理分岐
                                If FolderType = 4 Then

                                    '受注区分   (混在フォルダの場合は必須)
                                    strQtyValue = If(mapResult.nJutyuKubun > 0, xlRow.Cell(mapResult.nJutyuKubun).GetValue(Of String)().Trim(), "")
                                    If String.IsNullOrEmpty(strQtyValue) Then
                                        '必須チェック
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：受注区分が空です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        ErrFlg = True
                                    ElseIf Not Decimal.TryParse(strQtyValue, ordertype) Then
                                        '数値チェック
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：受注区分が不正な値です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        ErrFlg = True

                                    End If

                                    '分割区分   (混在フォルダの場合は必須)
                                    strQtyValue = If(mapResult.nBunkatuKubun > 0, xlRow.Cell(mapResult.nBunkatuKubun).GetValue(Of String)().Trim(), "")
                                    If String.IsNullOrEmpty(strQtyValue) Then
                                        '必須チェック
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：分割区分が空です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        ErrFlg = True
                                    ElseIf Not Decimal.TryParse(strQtyValue, proratedtype) Then
                                        '数値チェック
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：分割区分が不正な値です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        ErrFlg = True

                                    End If

                                Else

                                    '受注区分   (任意)
                                    ordertype = FolderType

                                    '分割区分   (任意)
                                    'IMP_RULE_MSTより取得
                                    proratedtype = 1
                                    errMsg = ""
                                    If _oderStageRepo.GetProratedType(CustomerSettingId, FolderType, proratedtype, errMsg) = False Then
                                        'errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：客先発注Noが空です。")
                                        'ErrFlg = True
                                    End If

                                End If

                                '客先発注No   (ordertype = 1:内示は任意、2:確定と3：納入指示は必須)
                                customerorderNo = If((mapResult.nKyakusakiHattyuNo) > 0, xlRow.Cell(mapResult.nKyakusakiHattyuNo).GetValue(Of String)().Trim(), "")
                                If ordertype = 2 OrElse ordertype = 3 Then
                                    'ordertype = 1:内示は任意、2:確定と3：納入指示は必須
                                    If String.IsNullOrEmpty(customerorderNo) Then
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：客先発注Noが空です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        ErrFlg = True
                                    End If
                                End If

                                '受注日   (任意)
                                strTempDate = If(mapResult.nJutyuuBi > 0, xlRow.Cell(mapResult.nJutyuuBi).GetValue(Of String)().Trim(), "")
                                If String.IsNullOrEmpty(strTempDate) Then
                                    orderDate = CDate("1900/01/01")
                                Else
                                    ' 日付変換を試みる（yyyy/MM/dd形式）
                                    If Not DateTime.TryParseExact(strTempDate, formats,
                                                System.Globalization.CultureInfo.InvariantCulture,
                                                System.Globalization.DateTimeStyles.None,
                                                orderDate) Then
                                        ' 変換に失敗した場合（空文字や不正な値など）のデフォルト値
                                        orderDate = CDate("1900/01/01")
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：受注日が不正な値です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        ErrFlg = True
                                    End If
                                End If

                                '希望納期   (必須)
                                strTempDate = If(mapResult.nKibouNouki > 0, xlRow.Cell(mapResult.nKibouNouki).GetValue(Of String)().Trim(), "")
                                If String.IsNullOrEmpty(strTempDate) Then
                                    '必須チェック
                                    dueDate = CDate("1900/01/01")
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：希望納期が空です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    ErrFlg = True
                                Else
                                    If Not DateTime.TryParseExact(strTempDate, formats,
                                            System.Globalization.CultureInfo.InvariantCulture,
                                            System.Globalization.DateTimeStyles.None,
                                            dueDate) Then
                                        ' 変換に失敗した場合（空文字や不正な値など）のデフォルト値
                                        dueDate = CDate("1900/01/01")
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：希望納期が不正な値です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        ErrFlg = True
                                    End If
                                End If

                                '日割前納期 ※希望納期をセット （希望納期が必須）
                                predailydeliveryDate = dueDate

                                '需要数   (必須)
                                strQtyValue = If(mapResult.nJuyouSuu > 0, xlRow.Cell(mapResult.nJuyouSuu).GetValue(Of String)().Trim(), "")
                                If String.IsNullOrEmpty(strQtyValue) Then
                                    '必須チェック
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：需要数が空です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    ErrFlg = True
                                ElseIf Not Decimal.TryParse(strQtyValue, demandqty) Then
                                    '数値チェック
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：需要数が不正な値です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    ErrFlg = True
                                End If

                                '日割前受注数 ※需要数をセット　（需要数が必須）
                                predailyorderqty = demandqty

                                '自社予測フラグ   (任意)
                                selffcstflag = If(mapResult.nJishaYosokuFlag > 0, xlRow.Cell(mapResult.nJishaYosokuFlag).GetValue(Of String)().Trim(), "")

                                '自社予測削除フラグ  ※'自社予測フラグ = Yの時は必須
                                selffcstdeleteflag = If(mapResult.nJishaYosokuDelFlag > 0, xlRow.Cell(mapResult.nJishaYosokuDelFlag).GetValue(Of String)().Trim(), "")
                                If selffcstflag = "Y" AndAlso String.IsNullOrEmpty(selffcstdeleteflag) Then
                                    'errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：自社予測フラグが'Y'ですが、自社予測削除フラグが取得できないか空です。")
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：自社予測削除フラグが空です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    ErrFlg = True
                                End If

                                '需要ステイタス    （固定値）
                                demandstatus = If(ordertype = 1, "F", "O")

                                '累計出荷数      （固定値）
                                If ordertype = 1 Then
                                    totalshipqty = Nothing
                                Else
                                    totalshipqty = 0
                                End If

                                '出荷プロセスタイプ  （固定値）
                                Select Case ordertype
                                    Case 1
                                        shipprocesstype = "O"
                                    Case 2
                                        shipprocesstype = "E"
                                    Case 3
                                        shipprocesstype = "K"
                                End Select

                                '納入指示フラグ    （固定値）
                                deliveryinstrflag = If(ordertype = 3, "Y", "N")

                                '通貨コード  （任意）
                                If mapResult.nTukaCode > 0 Then
                                    '取得ファイルに存在
                                    currencycode = If(mapResult.nTukaCode > 0, xlRow.Cell(mapResult.nTukaCode).GetValue(Of String)().Trim(), "")
                                Else
                                    '取得できない場合はSTRAMMIC.SECTMより取得
                                    currencycode = ""
                                    errMsg = ""
                                    If _oderStageRepo.GetCurrencyCode(customerCode, currencycode, errMsg) = False Then
                                        'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                                        'ErrFlg = True
                                    End If
                                End If

                                '客先品目No   (任意)
                                If mapResult.nKyakusakiHinmokuNo > 0 Then
                                    customeritemNo = If(mapResult.nKyakusakiHinmokuNo > 0, xlRow.Cell(mapResult.nKyakusakiHinmokuNo).GetValue(Of String)().Trim(), "")
                                End If

                                '製品コード  （任意）
                                If mapResult.nSeihinCode > 0 Then
                                    productcode = If(mapResult.nSeihinCode > 0, xlRow.Cell(mapResult.nSeihinCode).GetValue(Of String)().Trim(), "")
                                End If


                                '品目No   （必須）
                                'STRAMMIC.PRDSLSODRMより取得
                                itemNo = ""
                                errMsg = ""

                                'Phase2対応
                                'If spprocessType <> 2 Then
                                If spprocessType = 0 Then
                                    If _oderStageRepo.GetProductCode(customerCode, customeritemNo, productcode, itemNo, errMsg) = False Then
                                        errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        ErrFlg = True
                                    End If

                                ElseIf spprocessType = 1 Then
                                    '特殊加工=1は、スズキ
                                    'スズキ情報区分コードを取得
                                    If mapResult.nSuzukiInfoTypeCode > 0 Then
                                        infotypecode = If(mapResult.nSuzukiInfoTypeCode > 0, xlRow.Cell(mapResult.nSuzukiInfoTypeCode).GetValue(Of String)().Trim(), "")
                                    End If
                                    If _oderStageRepo.GetProductCode1(customerCode, customeritemNo, infotypecode, itemNo, errMsg) = False Then
                                        errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        ErrFlg = True
                                    End If

                                ElseIf spprocessType = 2 Then
                                    '特殊加工=2は、ヤマハ(IM以外)
                                    '品目ステータスを取得
                                    If mapResult.nYamahaItemStatus > 0 Then
                                        itemstatus = If(mapResult.nYamahaItemStatus > 0, xlRow.Cell(mapResult.nYamahaItemStatus).GetValue(Of String)().Trim(), "")
                                    End If
                                    'If _oderStageRepo.GetProductCode2(customerCode, customeritemNo, itemstatus, itemNo, errMsg) = False Then
                                    '    errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                                    '    ErrFlg = True
                                    'End If
                                    If _oderStageRepo.GetProductCode3(productCache, customerCode, customeritemNo, itemstatus, itemNo, errMsg) = False Then
                                        errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        ErrFlg = True
                                    End If
                                End If

                                '需要単位   （任意）
                                'STRAMMIC.ITEMMより取得
                                demandunit = ""
                                errMsg = ""
                                If _oderStageRepo.GetDemandUnit(productcode, demandunit, errMsg) = False Then
                                    'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                                    'ErrFlg = True
                                End If

                                'コメント   （任意）
                                remarks = If(mapResult.nComment > 0, xlRow.Cell(mapResult.nComment).GetValue(Of String)().Trim(), "")

                                '納入先コード （任意）
                                deliverycode = If(mapResult.nNonyusakiCode > 0, xlRow.Cell(mapResult.nNonyusakiCode).GetValue(Of String)().Trim(), "")

                                '出荷在庫場所 （任意）
                                'STRAMMIC.ITEMMより取得
                                shipstocklocation = ""
                                errMsg = ""
                                'If _oderStageRepo.GetShipStockLocation(customerCode, deliverycode, shipstocklocation, errMsg) = False Then
                                If _oderStageRepo.GetShipStockLocation(productcode, shipstocklocation, errMsg) = False Then
                                    'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                                    'ErrFlg = True
                                End If

                                '取引先情報区分    （任意）
                                customerinfotype = If(mapResult.nTorihikisakiJohoKubun > 0, xlRow.Cell(mapResult.nTorihikisakiJohoKubun).GetValue(Of String)().Trim(), "")

                                '情報区分       （任意）
                                'INFO_TYPE_MSTより取得
                                infotype = ""
                                errMsg = ""
                                If _oderStageRepo.GetInfoType(CustomerSettingId, customerinfotype, infotype, errMsg) = False Then
                                    'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                                    'ErrFlg = True
                                End If

                                '消込条件区分 ※順次/同月まで/同月内のみ     （任意）
                                'IMP_RULE_MSTより取得
                                reconciletype = 1
                                errMsg = ""
                                If _oderStageRepo.GetReconcileType(CustomerSettingId, FolderType, reconciletype, errMsg) = False Then
                                    'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                                    'ErrFlg = True
                                End If

                                '出荷先　   （必須）
                                'STRAMMIC.SECTMより取得
                                shipto = ""
                                errMsg = ""
                                If _oderStageRepo.GetShipTo(customerCode, deliverycode, shipto, errMsg) = False Then
                                    errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    ErrFlg = True
                                End If

                                '請求先    (任意）
                                'STRAMMIC.SECTMより取得
                                billingto = ""
                                errMsg = ""
                                If _oderStageRepo.GetBillingTo(customerCode, billingto, errMsg) = False Then
                                    'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：{errMsg}")
                                    'ErrFlg = True
                                End If

                                '--------------
#If CalenderType Then
                                ' 有効日/失効日 取得
                                If (_oderStageRepo.GetExpiryEffectiveDate(productcode, expiryDate, effectiveDate, errMsg) = False) Then
                                    'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {recordIdx}：{errMsg}:{customerItemNo}")
                                End If

                                ' CalenderType 取得
                                calType = repsec.GetCalenderType(tran.Connection, tran, customerCode, shipstocklocation)
                                If (String.IsNullOrEmpty(calType)) Then
                                    calType = "00001"
                                End If
#End If
                                '--------------

                                '-----------------
                                '桁チェック
                                '-----------------
                                '受注区分
                                ordertype = SafeVarcharLength(ordertype, 1, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：受注区分が桁数超過のためトリミングされました。")
                                End If
                                '分割区分
                                proratedtype = SafeVarcharLength(proratedtype, 1, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：分割区分が桁数超過のためトリミングされました。")
                                End If
                                '客先発注No
                                customerorderNo = SafeVarcharLength(customerorderNo, 40, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：客先発注Noが桁数超過のためトリミングされました。")
                                End If
                                '需要数
                                demandqty = Convert.ToDecimal(SafeVarcharLength(demandqty.ToString(), 10, isTruncated))
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：需要数が桁数超過のためトリミングされました。")
                                End If
                                '自社予測フラグ
                                selffcstflag = SafeVarcharLength(selffcstflag, 1, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：自社予測フラグが桁数超過のためトリミングされました。")
                                End If
                                '自社予測削除フラグ
                                selffcstdeleteflag = SafeVarcharLength(selffcstdeleteflag, 1, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：自社予測削除フラグが桁数超過のためトリミングされました。")
                                End If
                                '通貨コード
                                currencycode = SafeVarcharLength(currencycode, 3, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：通貨コードが桁数超過のためトリミングされました。")
                                End If
                                '客先品目No
                                customeritemNo = SafeVarcharLength(customeritemNo, 45, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：客先品目Noが桁数超過のためトリミングされました。")
                                End If
                                '製品コード
                                productcode = SafeVarcharLength(productcode, 45, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：製品コードが桁数超過のためトリミングされました。")
                                End If
                                '品目No
                                itemNo = SafeVarcharLength(itemNo, 45, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：品目Noが桁数超過のためトリミングされました。")
                                End If
                                '需要単位
                                demandunit = SafeVarcharLength(demandunit, 4, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：需要単位が桁数超過のためトリミングされました。")
                                End If
                                'コメント
                                remarks = SafeVarcharLength(remarks, 45, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：コメントが桁数超過のためトリミングされました。")
                                End If
                                '納入先コード
                                deliverycode = SafeVarcharLength(deliverycode, 25, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：納入先コードが桁数超過のためトリミングされました。")
                                End If
                                '出荷在庫場所
                                shipstocklocation = SafeVarcharLength(shipstocklocation, 25, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：出荷在庫場所が桁数超過のためトリミングされました。")
                                End If
                                '取引先情報区分
                                customerinfotype = SafeVarcharLength(customerinfotype, 50, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：取引先情報区分が桁数超過のためトリミングされました。")
                                End If
                                '情報区分
                                infotype = SafeVarcharLength(infotype, 1, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：情報区分が桁数超過のためトリミングされました。")
                                End If
                                '消込条件区分
                                reconciletype = SafeVarcharLength(reconciletype, 1, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：消込条件区分が桁数超過のためトリミングされました。")
                                End If
                                '出荷先
                                shipto = SafeVarcharLength(shipto, 25, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：出荷先が桁数超過のためトリミングされました。")
                                End If
                                '請求先
                                billingto = SafeVarcharLength(billingto, 25, isTruncated)
                                If isTruncated = True Then
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {fileidx}：請求先が桁数超過のためトリミングされました。")
                                End If
                                '-----------------


                                'ここまででエラーフラグがあれば登録しない
                                If ErrFlg = True Then

                                    'ErrCustomerCode = customerCode
                                    'ErrTorikomiFile = TorikomiFile

                                    fileidx += 1
                                    errcnt += 1
                                    ErrFileFlg = True
                                    Continue For

                                End If
#If CalenderType Then

                                '受注ワーク登録用リストへ格納
                                rowsForTemp2.Add(New OrdersStageRow With {
                                        .CustomerSettingId = CustomerSettingId,
                                        .CustomerCode = customerCode,
                                        .BillingTo = billingto,
                                        .CustomerOrderNo = customerorderNo,
                                        .DemandStatus = demandstatus,
                                        .ShipTo = shipto,
                                        .OrderDate = orderDate,
                                        .DueDate = FormatDate(dueDate),
                                        .CustomerItemNo = customeritemNo,
                                        .ItemNo = itemNo,
                                        .DemandQty = demandqty,
                                        .DemandUnit = demandunit,
                                        .CurrencyCode = currencycode,
                                        .ShipStockLocation = shipstocklocation,
                                        .CompanyId = "1000",
                                        .ProductCode = productcode,
                                        .BillingStandard = "S",
                                        .ShipProcessType = shipprocesstype,
                                        .DeliveryInstrFlag = deliveryinstrflag,
                                        .Remarks = remarks,
                                        .DeliveryCode = deliverycode,
                                        .TotalShipQty = totalshipqty,
                                        .TransportMethod = "2",
                                        .PreDailyOrderQty = predailyorderqty,
                                        .PreDailyDeliveryDate = predailydeliveryDate,
                                        .ImpFileStageId = impfilestageId,
                                        .OrderType = ordertype,
                                        .ProratedType = proratedtype,
                                        .CustomerInfoType = customerinfotype,
                                        .InfoType = infotype,
                                        .SelfFcstFlag = selffcstflag,
                                        .SelfFcstDeleteFlag = selffcstdeleteflag,
                                        .ReconcileType = reconciletype,
                                        .ImpRunId = newId,
                                        .Status = "IMPORTED",
                                        .ActiveFlag = "Y",
                                        .CustomerOrderLineNo = "0",
                                        .CreatedAt = Now,
                                        .CreatedUserId = UserId,
                                        .CreatedPgId = pgId,
                                        .UpdatedAt = Now,
                                        .UpdatedUserId = UserId,
                                        .UpdatedPgId = pgId,
                                        .CalenderType = calType,
                                        .ExpiryDate = expiryDate,
                                        .EffectiveDate = effectiveDate
                                    })
#Else
                                rowsForTemp2.Add(New OrdersStageRow With {
                                        .CustomerSettingId = CustomerSettingId,
                                        .CustomerCode = customerCode,
                                        .BillingTo = billingto,
                                        .CustomerOrderNo = customerorderNo,
                                        .DemandStatus = demandstatus,
                                        .ShipTo = shipto,
                                        .OrderDate = orderDate,
                                        .DueDate = FormatDate(dueDate),
                                        .CustomerItemNo = customeritemNo,
                                        .ItemNo = itemNo,
                                        .DemandQty = demandqty,
                                        .DemandUnit = demandunit,
                                        .CurrencyCode = currencycode,
                                        .ShipStockLocation = shipstocklocation,
                                        .CompanyId = "1000",
                                        .ProductCode = productcode,
                                        .BillingStandard = "S",
                                        .ShipProcessType = shipprocesstype,
                                        .DeliveryInstrFlag = deliveryinstrflag,
                                        .Remarks = remarks,
                                        .DeliveryCode = deliverycode,
                                        .TotalShipQty = totalshipqty,
                                        .TransportMethod = "2",
                                        .PreDailyOrderQty = predailyorderqty,
                                        .PreDailyDeliveryDate = predailydeliveryDate,
                                        .ImpFileStageId = impfilestageId,
                                        .OrderType = ordertype,
                                        .ProratedType = proratedtype,
                                        .CustomerInfoType = customerinfotype,
                                        .InfoType = infotype,
                                        .SelfFcstFlag = selffcstflag,
                                        .SelfFcstDeleteFlag = selffcstdeleteflag,
                                        .ReconcileType = reconciletype,
                                        .ImpRunId = newId,
                                        .Status = "IMPORTED",
                                        .ActiveFlag = "Y",
                                        .CustomerOrderLineNo = "0",
                                        .CreatedAt = Now,
                                        .CreatedUserId = UserId,
                                        .CreatedPgId = pgId,
                                        .UpdatedAt = Now,
                                        .UpdatedUserId = UserId,
                                        .UpdatedPgId = pgId
                                    })
#End If
                                fileidx += 1

                            Next

                        End Using


                    ElseIf mapResult.FormatType = "MATRIX" Then

                        Dim orderDateErrFlg As Boolean = False
                        Dim HeaderErrFlg As Boolean = False

                        '希望納期がマッピングマスタにない場合は、この後の処理が成立しないため処理を中断する。
                        If mapResult.mKibouNouki = "" Then
                            errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　マッピングマスタに不備があります。(希望納期がマッピングマスタ未登録)")
                            'Continue For
                            Return False
                        End If

                        'ワークブックを作成
                        Using objWorkBook As New XLWorkbook(strWorkFile)
                            objWorkBook.Style.Font.SetFontName("Yu Gothic")

                            'ワークシートを作成
                            Dim objSheet As IXLWorksheet

                            'ワークシート指定があれば指定
                            If mapResult.DefaultSheetName <> "" Then
                                objSheet = objWorkBook.Worksheet(mapResult.DefaultSheetName)
                            Else
                                objSheet = objWorkBook.Worksheet(1)
                            End If

                            '--------------------
                            'ヘッダー部にある項目
                            '--------------------
                            '初期化
                            strTempDate = ""  '日付検証用
                            orderDate = Nothing

                            '受注日   (任意)
                            strTempDate = If(mapResult.mJutyuuBi <> "", objSheet.Cell(mapResult.mJutyuuBi).GetValue(Of String)().Trim(), "")
                            If String.IsNullOrEmpty(strTempDate) Then
                                orderDate = CDate("1900/01/01")
                            Else
                                ' 日付変換を試みる（yyyy/MM/dd形式）
                                If Not DateTime.TryParseExact(strTempDate, formats,
                                            System.Globalization.CultureInfo.InvariantCulture,
                                            System.Globalization.DateTimeStyles.None,
                                            orderDate) Then
                                    ' 変換に失敗した場合（空文字や不正な値など）のデフォルト値
                                    orderDate = CDate("1900/01/01") ' または特定の既定値
                                    'errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {objSheet.Cell(mKibouNouki).Address.ColumnLetter & (objSheet.Cell(mKibouNouki).Address.RowNumber - 1)} ：受注日が不正な値です。")
                                    errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {objSheet.Cell(mapResult.mJutyuuBi).Address.ColumnLetter & (objSheet.Cell(mapResult.mJutyuuBi).Address.RowNumber)} ：受注日が不正な値です。")
                                    ' ErrFlg = True
                                    orderDateErrFlg = True
                                End If
                            End If

                            'データの最終行を取得
                            Dim EdRowNum As Integer = objSheet.LastRowUsed().RowNumber()

                            '納期の行番号をセットする 例:B4=4
                            Dim StRowNum As Integer = objSheet.Cell(mapResult.mKibouNouki).Address.RowNumber
                            '納期の列番号をセットする 例:B4=2
                            Dim StColNum As Integer = objSheet.Cell(mapResult.mKibouNouki).Address.ColumnNumber

                            '行飛ばし数をセットする
                            Dim stepRow As Integer = 9

                            '納期の行をセット
                            Dim xlRow = objSheet.Row(StRowNum)
                            ' 納期の行の最後のセルを取得して最終列とする
                            Dim lastCell = xlRow.LastCellUsed()
                            Dim EdColNum As Integer = lastCell.Address.ColumnNumber


                            '客先品番行(需要数と兼用)へポインタを移動
                            StRowNum += 1


                            Dim ridx As Integer = 0

                            '2026/10/19 重複データ(同一受注区分、同一客先発注No、同一客先品目No)除外処理を追加
                            Dim keyCounts As New Dictionary(Of String, Integer)()

                            For intRowidx As Integer = StRowNum To EdRowNum Step stepRow


                                '客先品目No   (任意だが、MATRIX形式は製品コードの項目がマトリックス共通表サンプルに存在しないので客先品目Noがないと品目Noが取得できない)
                                Dim preCustomerItemNo As String = ""
                                Dim cell1 As Integer = 0
                                'Dim cellname As String = ""
                                If Not String.IsNullOrEmpty(mapResult.mKyakusakiHinmokuNo) Then
                                    xlRow = objSheet.Row(objSheet.Cell(mapResult.mKyakusakiHinmokuNo).Address.RowNumber + (stepRow * ridx))
                                    cell1 = objSheet.Cell(mapResult.mKyakusakiHinmokuNo).Address.ColumnNumber
                                    'cellname = objSheet.Cell(mKyakusakiHinmokuNo).Address.ColumnLetter & xlRow.RowNumber
                                    preCustomerItemNo = If(mapResult.mKyakusakiHinmokuNo <> "", xlRow.Cell(cell1).GetValue(Of String)().Trim(), "")
                                Else
                                    preCustomerItemNo = ""
                                End If

                                '製品コード  （マトリックス共通表サンプルに存在しない）
                                Dim preProductcode As String = ""
                                preProductcode = ""

                                '品目No
                                'STRAMMIC.PRDSLSODRMより取得
                                itemNo = ""
                                errMsg = ""
                                If _oderStageRepo.GetProductCode(customerCode, preCustomerItemNo, preProductcode, itemNo, errMsg) = False Then
                                    If mapResult.mKyakusakiHinmokuNo = "" Then
                                        errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　{errMsg} (マッピングマスタ未登録)")
                                    Else
                                        errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {objSheet.Cell(mapResult.mKyakusakiHinmokuNo).Address.ColumnLetter & xlRow.RowNumber} ：{errMsg}: {If(String.IsNullOrEmpty(preCustomerItemNo), itemNo, preCustomerItemNo)}")
                                    End If
                                    errcnt += 1
                                    '品目Noが取得できなかった場合、エラーメッセージあり、エラーカウントする、また品目NoのPCも取得できないのでこの先のPC一致チェックで取込対象外となる
                                    'ErrFlg = True
                                    'HeaderErrFlg = True
                                End If

                                If String.IsNullOrEmpty(preCustomerItemNo?.Trim()) Then
                                    '客先品目Noが取得できない場合
                                    Continue For ' カウントせず、次の行の読み込みへ飛ばす
                                End If

                                '品目NoのPC
                                Dim preProfitCenter As String = ""
                                _oderStageRepo.GetProfitCenter3(ProfitCenterCache, itemNo, preProfitCenter, errMsg)

                                If String.IsNullOrEmpty(profitcenterCSM) OrElse String.IsNullOrEmpty(preProfitCenter) OrElse profitcenterCSM <> preProfitCenter Then
                                    '取引先設定IDのPCと品目NoのPCが不一致
                                    Continue For ' カウントせず、次の行の読み込みへ飛ばす
                                End If

                                '納期の列番号を始点として最終列までループ(横へループ)
                                For intColIdx As Integer = StColNum To EdColNum

                                    '需要数   (必須)
                                    If Not String.IsNullOrEmpty(mapResult.mJuyouSuu) Then
                                        xlRow = objSheet.Row(objSheet.Cell(mapResult.mJuyouSuu).Address.RowNumber + (stepRow * ridx))
                                        strQtyValue = If(mapResult.mJuyouSuu <> "", xlRow.Cell(intColIdx).GetValue(Of String)().Trim(), "")
                                    Else
                                        strQtyValue = ""
                                    End If
                                    'MATRIXでは、需要数が空だった場合は登録対象外とする
                                    If String.IsNullOrEmpty(strQtyValue) Then
                                        Continue For
                                    End If

                                    '客先発注No   (ordertype = 1:内示は任意、2:確定と3：納入指示は必須)
                                    Dim preCustomerOrderNo As String = ""
                                    xlRow = objSheet.Row(objSheet.Cell(mapResult.mKyakusakiHattyuNo).Address.RowNumber + (stepRow * ridx))
                                    preCustomerOrderNo = If((mapResult.mKyakusakiHattyuNo) <> "", xlRow.Cell(intColIdx).GetValue(Of String)().Trim(), "")

                                    If String.IsNullOrEmpty(preCustomerOrderNo?.Trim()) Then
                                        '客先発注Noが取得できない場合
                                        Continue For ' カウントせず、次の行の読み込みへ飛ばす
                                    End If

                                    Dim PreOrdertype As String = ""
                                    'フォルダタイプで処理分岐
                                    If FolderType = 4 Then
                                        '受注区分   (混在フォルダの場合は必須)
                                        xlRow = objSheet.Row(objSheet.Cell(mapResult.mJutyuKubun).Address.RowNumber + (stepRow * ridx))
                                        PreOrdertype = If(mapResult.mJutyuKubun <> "", xlRow.Cell(intColIdx).GetValue(Of String)().Trim(), "")
                                    Else
                                        '受注区分   (任意)
                                        PreOrdertype = FolderType
                                    End If


                                    '複合キーの作成(受注区分_客先発注No_客先品目No)
                                    Dim uniqueKey As String = $"{PreOrdertype}_{preCustomerOrderNo}_{preCustomerItemNo}"


                                    '辞書にカウントを記録
                                    If keyCounts.ContainsKey(uniqueKey) Then
                                        keyCounts(uniqueKey) += 1
                                    Else
                                        keyCounts.Add(uniqueKey, 1)
                                    End If

                                Next

                                ridx += 1
                            Next
                            '--

                            'Dim ridx As Integer = 0
                            ridx = 0

                            For intRowidx As Integer = StRowNum To EdRowNum Step stepRow

                                '初期化
                                strTempDate = ""  '日付検証用
                                strQtyValue = ""  '数値検証用
                                customerorderNo = ""
                                'orderDate = Nothing
                                dueDate = Nothing
                                customeritemNo = ""
                                demandqty = 0
                                demandunit = ""
                                currencycode = ""
                                productcode = ""
                                remarks = ""
                                deliverycode = ""
                                predailyorderqty = 0
                                predailydeliveryDate = Nothing
                                ordertype = 0
                                proratedtype = 1
                                customerinfotype = ""
                                selffcstflag = ""
                                selffcstdeleteflag = ""
                                shipto = ""
                                billingto = ""
                                itemNo = ""
                                demandstatus = ""
                                shipprocesstype = ""
                                deliveryinstrflag = ""
                                totalshipqty = 0
                                shipstocklocation = ""
                                infotype = ""
                                reconciletype = 1
                                'profitcenterCSM = ""
                                profitcenter = ""

                                If orderDateErrFlg = True Then
                                    HeaderErrFlg = True
                                Else
                                    HeaderErrFlg = False
                                End If


                                '客先品目No   (任意だが、MATRIX形式は製品コードの項目がマトリックス共通表サンプルに存在しないので客先品目Noがないと品目Noが取得できない)
                                Dim cell1 As Integer = 0
                                'Dim cellname As String = ""
                                If Not String.IsNullOrEmpty(mapResult.mKyakusakiHinmokuNo) Then
                                    xlRow = objSheet.Row(objSheet.Cell(mapResult.mKyakusakiHinmokuNo).Address.RowNumber + (stepRow * ridx))
                                    cell1 = objSheet.Cell(mapResult.mKyakusakiHinmokuNo).Address.ColumnNumber
                                    'cellname = objSheet.Cell(mKyakusakiHinmokuNo).Address.ColumnLetter & xlRow.RowNumber
                                    customeritemNo = If(mapResult.mKyakusakiHinmokuNo <> "", xlRow.Cell(cell1).GetValue(Of String)().Trim(), "")
                                Else
                                    customeritemNo = ""
                                End If

                                '製品コード  （マトリックス共通表サンプルに存在しない）
                                productcode = ""

                                '品目No   （必須）
                                'STRAMMIC.PRDSLSODRMより取得
                                itemNo = ""
                                errMsg = ""
                                If _oderStageRepo.GetProductCode(customerCode, customeritemNo, productcode, itemNo, errMsg) = False Then
                                    If mapResult.mKyakusakiHinmokuNo = "" Then
                                        errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　{errMsg} (マッピングマスタ未登録)")
                                    Else
                                        errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {objSheet.Cell(mapResult.mKyakusakiHinmokuNo).Address.ColumnLetter & xlRow.RowNumber} ：{errMsg} :{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    End If
                                    errcnt += 1
                                    '品目Noが取得できなかった場合、エラーメッセージあり、エラーカウントする、また品目NoのPCも取得できないのでこの先のPC一致チェックで取込対象外となる
                                    'ErrFlg = True
                                    'HeaderErrFlg = True
                                End If


                                ''取引先設定IDのPC   （必須）
                                ''CUSTOMER_SETTING_MSTより取得
                                'profitcenterCSM = ""
                                'errMsg = ""
                                'If _oderStageRepo.GetProfitCenterFromCSM(CustomerSettingId, profitcenterCSM, errMsg) = False Then
                                '    'ErrFlg = True
                                'End If

                                '品目NoのPC   （必須）
                                'STRAMMIC.USRDEFFLDFより取得
                                profitcenter = ""
                                errMsg = ""
                                'If _oderStageRepo.GetProfitCenter(itemNo, profitcenter, errMsg) = False Then
                                '    'ErrFlg = True
                                'End If
                                If _oderStageRepo.GetProfitCenter3(ProfitCenterCache, itemNo, profitcenter, errMsg) = False Then
                                    'ErrFlg = True
                                End If

                                '取引先設定IDのPCと同じPCのみ取込対象とする
                                If String.IsNullOrEmpty(profitcenterCSM) OrElse String.IsNullOrEmpty(profitcenter) OrElse profitcenterCSM <> profitcenter Then
                                    ''PCが違う場合は取込しない、エラーメッセージなし、ファイル移動もなし
                                    'Debug用
                                    'errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {objSheet.Cell(mapResult.mKyakusakiHinmokuNo).Address.ColumnLetter & xlRow.RowNumber} ：品目NoのPCが取込対象ではありません。")
                                    'errcnt += 1
                                    'Continue For
                                Else

                                    '需要単位   （任意）
                                    'STRAMMIC.ITEMMより取得
                                    demandunit = ""
                                    errMsg = ""
                                    If _oderStageRepo.GetDemandUnit(productcode, demandunit, errMsg) = False Then
                                        'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：{errMsg}")
                                        'ErrFlg = True
                                    End If

                                    '出荷在庫場所 （任意）
                                    'STRAMMIC.ITEMMより取得
                                    shipstocklocation = ""
                                    errMsg = ""
                                    'If _oderStageRepo.GetShipStockLocation(customerCode, deliverycode, shipstocklocation, errMsg) = False Then
                                    If _oderStageRepo.GetShipStockLocation(productcode, shipstocklocation, errMsg) = False Then
                                        'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：{errMsg}")
                                        'ErrFlg = True
                                    End If

                                    '--------------
#If CalenderType Then
                                    ' 有効日/失効日 取得
                                    If (_oderStageRepo.GetExpiryEffectiveDate(productcode, expiryDate, effectiveDate, errMsg) = False) Then
                                        'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {recordIdx}：{errMsg}:{customerItemNo}")
                                    End If

                                    ' CalenderType 取得
                                    calType = repsec.GetCalenderType(tran.Connection, tran, customerCode, shipstocklocation)
                                    If (String.IsNullOrEmpty(calType)) Then
                                        calType = "00001"
                                    End If
#End If
                                    '--------------
                                    '-----------------
                                    '桁チェック
                                    '-----------------
                                    '客先品目No
                                    customeritemNo = SafeVarcharLength(customeritemNo, 45, isTruncated)
                                    If isTruncated = True Then
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {objSheet.Cell(mapResult.mKyakusakiHinmokuNo).Address.ColumnLetter & xlRow.RowNumber} ：客先品目Noが桁数超過のためトリミングされました。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    End If
                                    '製品コード
                                    productcode = SafeVarcharLength(productcode, 45, isTruncated)
                                    If isTruncated = True Then
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {objSheet.Cell(mapResult.mKyakusakiHinmokuNo).Address.ColumnLetter & xlRow.RowNumber} ：製品コードが桁数超過のためトリミングされました。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    End If
                                    '品目No
                                    itemNo = SafeVarcharLength(itemNo, 45, isTruncated)
                                    If isTruncated = True Then
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {objSheet.Cell(mapResult.mKyakusakiHinmokuNo).Address.ColumnLetter & xlRow.RowNumber} ：品目Noが桁数超過のためトリミングされました。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    End If
                                    '需要単位
                                    demandunit = SafeVarcharLength(demandunit, 4, isTruncated)
                                    If isTruncated = True Then
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {objSheet.Cell(mapResult.mKyakusakiHinmokuNo).Address.ColumnLetter & xlRow.RowNumber} ：需要単位が桁数超過のためトリミングされました。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    End If
                                    '出荷在庫場所
                                    shipstocklocation = SafeVarcharLength(shipstocklocation, 25, isTruncated)
                                    If isTruncated = True Then
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {objSheet.Cell(mapResult.mKyakusakiHinmokuNo).Address.ColumnLetter & xlRow.RowNumber} ：出荷在庫場所が桁数超過のためトリミングされました。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    End If
                                    '-----------------

                                End If


                                '納期の列番号を始点として最終列までループ(横へループ)
                                For intColIdx As Integer = StColNum To EdColNum

                                    '需要数   (必須)
                                    If Not String.IsNullOrEmpty(mapResult.mJuyouSuu) Then
                                        xlRow = objSheet.Row(objSheet.Cell(mapResult.mJuyouSuu).Address.RowNumber + (stepRow * ridx))
                                        strQtyValue = If(mapResult.mJuyouSuu <> "", xlRow.Cell(intColIdx).GetValue(Of String)().Trim(), "")
                                    Else
                                        strQtyValue = ""
                                    End If

                                    If String.IsNullOrEmpty(strQtyValue) Then
                                        'MATRIXでは、需要数が空だった場合は登録対象外(カウント外)とする
                                        If mapResult.mJuyouSuu = "" Then
                                            errors.Add($" 取引先コード：{customerCode} 取込ファイル：[{TorikomiFile} ] 需要数が取得できません。 (マッピングマスタ未登録)")
                                        End If
                                        Continue For
                                    End If

                                    '2026/10/19 重複データ(同一受注区分、同一客先発注No、同一客先品目No)除外処理を追加
                                    Dim PreOrdertype As String = ""
                                    'フォルダタイプで処理分岐
                                    If FolderType = 4 Then
                                        '受注区分   (混在フォルダの場合は必須)
                                        xlRow = objSheet.Row(objSheet.Cell(mapResult.mJutyuKubun).Address.RowNumber + (stepRow * ridx))
                                        PreOrdertype = If(mapResult.mJutyuKubun <> "", xlRow.Cell(intColIdx).GetValue(Of String)().Trim(), "")
                                    Else
                                        '受注区分   (任意)
                                        PreOrdertype = FolderType
                                    End If

                                    '客先発注No   (ordertype = 1:内示は任意、2:確定と3：納入指示は必須)
                                    xlRow = objSheet.Row(objSheet.Cell(mapResult.mKyakusakiHattyuNo).Address.RowNumber + (stepRow * ridx))
                                    customerorderNo = If((mapResult.mKyakusakiHattyuNo) <> "", xlRow.Cell(intColIdx).GetValue(Of String)().Trim(), "")

                                    '複合キーの作成(受注区分_客先発注No_客先品目No)
                                    Dim uniqueKey As String = $"{PreOrdertype}_{customerorderNo}_{customeritemNo}"
                                    '--

                                    '取引先設定IDのPCと同じPCのみ取込対象とする
                                    If String.IsNullOrEmpty(profitcenterCSM) OrElse String.IsNullOrEmpty(profitcenter) OrElse profitcenterCSM <> profitcenter Then
                                        'PCが違う場合は取込しない、エラーメッセージなし、エラーカウントしない、ファイル移動もなし
                                        Continue For
                                    End If


                                    If HeaderErrFlg = True Then
                                        ErrFlg = True
                                    Else
                                        ErrFlg = False
                                    End If


                                    If String.IsNullOrEmpty(strQtyValue) Then
                                        'MATRIXでは、需要数が空だった場合は登録対象外とする
                                        If mapResult.mJuyouSuu = "" Then
                                            errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　需要数が取得できません。 (マッピングマスタ未登録)")
                                        Else
                                            'errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：需要数が不正な値です。")
                                        End If
                                        Continue For
                                    End If
                                    If Not Decimal.TryParse(strQtyValue, demandqty) Then
                                        If mapResult.mJuyouSuu = "" Then
                                            errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　需要数が取得できません。 (マッピングマスタ未登録)")
                                        Else
                                            errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：需要数が不正な値です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        End If
                                        ErrFlg = True
                                    End If

                                    '2026/10/19 重複データ(同一受注区分、同一客先発注No、同一客先品目No)除外処理を追加
                                    If (PreOrdertype = "2" OrElse PreOrdertype = "3") AndAlso
                                        Not String.IsNullOrEmpty(customerorderNo) AndAlso
                                        Not String.IsNullOrEmpty(customeritemNo) Then
                                        '処理区分=2:確定 または 3:納入指示で客先発注Noと客先品目Noがある場合のみ、重複チェックを行う
                                        If keyCounts.ContainsKey(uniqueKey) AndAlso keyCounts(uniqueKey) > 1 Then
                                            errors.Add($" 取引先コード：{customerCode} 取込ファイル：[{TorikomiFile} ] セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：客先発注No、客先品目Noが重複しています。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                            '受注区分、客先発注No、客先品目Noが重複している場合は取込しない
                                            errcnt += 1
                                            Continue For
                                        End If
                                    End If
                                    '--

                                    '日割前受注数 ※需要数をセット
                                    predailyorderqty = demandqty

                                    '-----------------
                                    '桁チェック
                                    '-----------------
                                    '需要数
                                    demandqty = Convert.ToDecimal(SafeVarcharLength(demandqty.ToString(), 10, isTruncated))
                                    If isTruncated = True Then
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：需要数が桁数超過のためトリミングされました。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    End If
                                    '-----------------

                                    'フォルダタイプで処理分岐
                                    If FolderType = 4 Then

                                        '受注区分   (混在フォルダの場合は必須)
                                        If Not String.IsNullOrEmpty(mapResult.mJutyuKubun) Then
                                            xlRow = objSheet.Row(objSheet.Cell(mapResult.mJutyuKubun).Address.RowNumber + (stepRow * ridx))
                                            strQtyValue = If(mapResult.mJutyuKubun <> "", xlRow.Cell(intColIdx).GetValue(Of String)().Trim(), "")
                                        Else
                                            strQtyValue = ""
                                        End If
                                        If String.IsNullOrEmpty(strQtyValue) Then
                                            '必須チェック
                                            If mapResult.mJutyuKubun = "" Then
                                                errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　受注区分が取得できません。 (マッピングマスタ未登録):{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                            Else
                                                errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：受注区分が空です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                            End If
                                            ErrFlg = True
                                        ElseIf Not Decimal.TryParse(strQtyValue, ordertype) Then
                                            '数値チェック
                                            errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：受注区分が不正な値です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                            ErrFlg = True
                                        End If

                                        '-----------------
                                        '桁チェック
                                        '-----------------
                                        '受注区分
                                        ordertype = SafeVarcharLength(ordertype, 1, isTruncated)
                                        If isTruncated = True Then
                                            errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：受注区分が桁数超過のためトリミングされました。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        End If
                                        '-----------------

                                        '分割区分   (混在フォルダの場合は必須)
                                        If Not String.IsNullOrEmpty(mapResult.mBunkatuKubun) Then
                                            xlRow = objSheet.Row(objSheet.Cell(mapResult.mBunkatuKubun).Address.RowNumber + (stepRow * ridx))
                                            strQtyValue = If(mapResult.mBunkatuKubun <> "", xlRow.Cell(intColIdx).GetValue(Of String)().Trim(), "")
                                        Else
                                            strQtyValue = ""
                                        End If
                                        If String.IsNullOrEmpty(strQtyValue) Then
                                            '必須チェック
                                            If mapResult.mBunkatuKubun = "" Then
                                                errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　分割区分が取得できません。 (マッピングマスタ未登録)")
                                            Else
                                                errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：分割区分が空です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                            End If
                                            ErrFlg = True
                                        ElseIf Not Decimal.TryParse(strQtyValue, proratedtype) Then
                                            '数値チェック
                                            errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：分割区分が不正な値です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                            ErrFlg = True
                                        End If

                                        '-----------------
                                        '桁チェック
                                        '-----------------
                                        '分割区分
                                        proratedtype = SafeVarcharLength(proratedtype, 1, isTruncated)
                                        If isTruncated = True Then
                                            errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：分割区分が桁数超過のためトリミングされました。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        End If
                                        '-----------------

                                    Else

                                        '受注区分   (任意)
                                        ordertype = FolderType

                                        '分割区分   (任意)
                                        'IMP_RULE_MSTより取得
                                        proratedtype = 1
                                        errMsg = ""
                                        If _oderStageRepo.GetProratedType(CustomerSettingId, FolderType, proratedtype, errMsg) = False Then
                                            'errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：分割区分が数値ではない、または空です。")
                                            'ErrFlg = True
                                        End If

                                        '-----------------
                                        '桁チェック
                                        '-----------------
                                        '受注区分
                                        ordertype = SafeVarcharLength(ordertype, 1, isTruncated)
                                        If isTruncated = True Then
                                            errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　受注区分が桁数超過のためトリミングされました。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        End If
                                        '分割区分
                                        proratedtype = SafeVarcharLength(proratedtype, 1, isTruncated)
                                        If isTruncated = True Then
                                            errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　分割区分が桁数超過のためトリミングされました。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        End If
                                        '-----------------

                                    End If

                                    ''客先発注No   (ordertype = 1:内示は任意、2:確定と3：納入指示は必須)
                                    'If Not String.IsNullOrEmpty(mapResult.mKyakusakiHattyuNo) Then
                                    'xlRow = objSheet.Row(objSheet.Cell(mapResult.mKyakusakiHattyuNo).Address.RowNumber + (stepRow * ridx))
                                    '    customerorderNo = If((mapResult.mKyakusakiHattyuNo) <> "", xlRow.Cell(intColIdx).GetValue(Of String)().Trim(), "")
                                    'Else
                                    '    customerorderNo = ""
                                    'End If
                                    xlRow = objSheet.Row(objSheet.Cell(mapResult.mKyakusakiHattyuNo).Address.RowNumber + (stepRow * ridx))
                                    'If folderType = 2 OrElse folderType = 3 Then
                                    If ordertype = 2 OrElse ordertype = 3 Then
                                        'ordertype = 1:内示は任意、2:確定と3：納入指示は必須
                                        If String.IsNullOrEmpty(customerorderNo) Then
                                            If mapResult.mKyakusakiHattyuNo = "" Then
                                                errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　客先発注Noが取得できません。 (マッピングマスタ未登録)")
                                            Else
                                                errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：客先発注Noが空です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                            End If
                                            ErrFlg = True
                                        End If
                                    End If

                                    '-----------------
                                    '桁チェック
                                    '-----------------
                                    '客先発注No
                                    customerorderNo = SafeVarcharLength(customerorderNo, 40, isTruncated)
                                    If isTruncated = True Then
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：客先発注Noが桁数超過のためトリミングされました。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    End If
                                    '-----------------

                                    '希望納期   (必須)
                                    If Not String.IsNullOrEmpty(mapResult.mKibouNouki) Then
                                        xlRow = objSheet.Row(objSheet.Cell(mapResult.mKibouNouki).Address.RowNumber)
                                        strTempDate = If(mapResult.mKibouNouki <> "", xlRow.Cell(intColIdx).GetValue(Of String)().Trim(), "")
                                    Else
                                        strTempDate = ""
                                    End If
                                    If String.IsNullOrEmpty(strTempDate) Then
                                        dueDate = CDate("1900/01/01")
                                        If mapResult.mKibouNouki = "" Then
                                            errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　希望納期が取得できません。 (マッピングマスタ未登録)")
                                        Else
                                            errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：希望納期が空です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        End If
                                        ErrFlg = True
                                    Else
                                        If Not DateTime.TryParseExact(strTempDate, formats,
                                            System.Globalization.CultureInfo.InvariantCulture,
                                            System.Globalization.DateTimeStyles.None,
                                            dueDate) Then
                                            ' 変換に失敗した場合（空文字や不正な値など）のデフォルト値
                                            dueDate = CDate("1900/01/01")
                                            errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：希望納期が不正な値です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                            ErrFlg = True
                                        End If
                                    End If

                                    '日割前納期 ※希望納期をセット
                                    predailydeliveryDate = dueDate

                                    '自社予測フラグ   (任意)
                                    If Not String.IsNullOrEmpty(mapResult.mJishaYosokuFlag) Then
                                        xlRow = objSheet.Row(objSheet.Cell(mapResult.mJishaYosokuFlag).Address.RowNumber + (stepRow * ridx))
                                        selffcstflag = xlRow.Cell(intColIdx).GetValue(Of String)().Trim()
                                    Else
                                        selffcstflag = ""
                                    End If

                                    '-----------------
                                    '桁チェック
                                    '-----------------
                                    '自社予測フラグ
                                    selffcstflag = SafeVarcharLength(selffcstflag, 1, isTruncated)
                                    If isTruncated = True Then
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：自社予測フラグが桁数超過のためトリミングされました。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    End If
                                    '-----------------

                                    '自社予測削除フラグ   (自社予測フラグ = Yの時は必須)
                                    If Not String.IsNullOrEmpty(mapResult.mJishaYosokuDelFlag) Then
                                        xlRow = objSheet.Row(objSheet.Cell(mapResult.mJishaYosokuDelFlag).Address.RowNumber + (stepRow * ridx))
                                        selffcstdeleteflag = If(mapResult.mJishaYosokuDelFlag <> "", xlRow.Cell(intColIdx).GetValue(Of String)().Trim(), "")
                                    Else
                                        selffcstdeleteflag = ""
                                    End If
                                    If selffcstflag = "Y" AndAlso String.IsNullOrEmpty(selffcstdeleteflag) Then
                                        If mapResult.mJishaYosokuDelFlag = "" Then
                                            errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　自社予測削除フラグが取得できません。 (マッピングマスタ未登録)")
                                        Else
                                            errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：自社予測削除フラグが空です。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        End If
                                        ErrFlg = True
                                    End If

                                    '-----------------
                                    '桁チェック
                                    '-----------------
                                    '自社予測削除フラグ
                                    selffcstdeleteflag = SafeVarcharLength(selffcstdeleteflag, 1, isTruncated)
                                    If isTruncated = True Then
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：自社予測削除フラグが桁数超過のためトリミングされました。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    End If
                                    '-----------------

                                    '需要ステイタス    （固定値）
                                    demandstatus = If(ordertype = 1, "F", "O")

                                    '累計出荷数    （固定値）
                                    If ordertype = 1 Then
                                        totalshipqty = Nothing
                                    Else
                                        totalshipqty = 0
                                    End If

                                    '出荷プロセスタイプ    （固定値）
                                    Select Case ordertype
                                        Case 1
                                            shipprocesstype = "O"
                                        Case 2
                                            shipprocesstype = "E"
                                        Case 3
                                            shipprocesstype = "K"
                                    End Select

                                    '納入指示フラグ    （固定値）
                                    deliveryinstrflag = If(ordertype = 3, "Y", "N")

                                    '通貨コード  （任意）
                                    If mapResult.mTukaCode <> "" Then
                                        '取得ファイルに存在
                                        If Not String.IsNullOrEmpty(mapResult.mTukaCode) Then
                                            xlRow = objSheet.Row(objSheet.Cell(mapResult.mTukaCode).Address.RowNumber + (stepRow * ridx))
                                            currencycode = If(mapResult.mTukaCode <> "", xlRow.Cell(intColIdx).GetValue(Of String)().Trim(), "")
                                        Else
                                            currencycode = ""
                                        End If
                                    Else
                                        '取得できない場合はSTRAMMIC.SECTMより取得
                                        currencycode = ""
                                        errMsg = ""
                                        If _oderStageRepo.GetCurrencyCode(customerCode, currencycode, errMsg) = False Then
                                            'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：{errMsg}")
                                            'ErrFlg = True
                                        End If
                                    End If

                                    '-----------------
                                    '桁チェック
                                    '-----------------
                                    '通貨コード
                                    currencycode = SafeVarcharLength(currencycode, 3, isTruncated)
                                    If isTruncated = True Then
                                        If mapResult.mTukaCode <> "" Then
                                            errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：通貨コードが桁数超過のためトリミングされました。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        Else
                                            errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　通貨コードが桁数超過のためトリミングされました。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        End If
                                    End If
                                    '-----------------

                                    'コメント   （任意）
                                    If Not String.IsNullOrEmpty(mapResult.mComment) Then
                                        xlRow = objSheet.Row(objSheet.Cell(mapResult.mComment).Address.RowNumber + (stepRow * ridx))
                                        remarks = If(mapResult.mComment <> "", xlRow.Cell(intColIdx).GetValue(Of String)().Trim(), "")
                                    Else
                                        remarks = ""
                                    End If

                                    '-----------------
                                    '桁チェック
                                    '-----------------
                                    'コメント
                                    remarks = SafeVarcharLength(remarks, 45, isTruncated)
                                    If isTruncated = True Then
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：コメントが桁数超過のためトリミングされました。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    End If
                                    '-----------------

                                    '納入先コード   （任意）
                                    If Not String.IsNullOrEmpty(mapResult.mNonyusakiCode) Then
                                        xlRow = objSheet.Row(objSheet.Cell(mapResult.mNonyusakiCode).Address.RowNumber + (stepRow * ridx))
                                        deliverycode = If(mapResult.mNonyusakiCode <> "", xlRow.Cell(intColIdx).GetValue(Of String)().Trim(), "")
                                    Else
                                        deliverycode = ""
                                    End If

                                    '-----------------
                                    '桁チェック
                                    '-----------------
                                    '納入先コード
                                    deliverycode = SafeVarcharLength(deliverycode, 25, isTruncated)
                                    If isTruncated = True Then
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：納入先コードが桁数超過のためトリミングされました。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    End If
                                    '-----------------

                                    '出荷先　　   （必須）
                                    'STRAMMIC.SECTMより取得
                                    shipto = ""
                                    errMsg = ""
                                    If _oderStageRepo.GetShipTo(customerCode, deliverycode, shipto, errMsg) = False Then
                                        'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：{errMsg}")
                                        'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　{errMsg}")
                                        errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & intRowidx} ：{errMsg}:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                        ErrFlg = True
                                    End If

                                    '-----------------
                                    '桁チェック
                                    '-----------------
                                    '出荷先
                                    shipto = SafeVarcharLength(shipto, 25, isTruncated)
                                    If isTruncated = True Then
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & intRowidx} ：出荷先が桁数超過のためトリミングされました。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    End If
                                    '-----------------

                                    '取引先情報区分 （任意）
                                    If Not String.IsNullOrEmpty(mapResult.mTorihikisakiJohoKubun) Then
                                        xlRow = objSheet.Row(objSheet.Cell(mapResult.mTorihikisakiJohoKubun).Address.RowNumber + (stepRow * ridx))
                                        customerinfotype = If(mapResult.mTorihikisakiJohoKubun <> "", xlRow.Cell(intColIdx).GetValue(Of String)().Trim(), "")
                                    Else
                                        customerinfotype = ""
                                    End If

                                    '-----------------
                                    '桁チェック
                                    '-----------------
                                    '取引先情報区分
                                    customerinfotype = SafeVarcharLength(customerinfotype, 50, isTruncated)
                                    If isTruncated = True Then
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：取引先情報区分が桁数超過のためトリミングされました。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    End If
                                    '-----------------

                                    '情報区分 （任意）
                                    'INFO_TYPE_MSTより取得
                                    infotype = ""
                                    errMsg = ""
                                    If _oderStageRepo.GetInfoType(CustomerSettingId, customerinfotype, infotype, errMsg) = False Then
                                        'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：{errMsg}")
                                        'ErrFlg = True
                                    End If

                                    '-----------------
                                    '桁チェック
                                    '-----------------
                                    '情報区分
                                    infotype = SafeVarcharLength(infotype, 1, isTruncated)
                                    If isTruncated = True Then
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：情報区分が桁数超過のためトリミングされました。")
                                    End If
                                    '-----------------

                                    '消込条件区分 ※順次/同月まで/同月内のみ （任意）
                                    'IMP_RULE_MSTより取得
                                    reconciletype = 1
                                    errMsg = ""
                                    If _oderStageRepo.GetReconcileType(CustomerSettingId, FolderType, reconciletype, errMsg) = False Then
                                        'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：{errMsg}")
                                        'ErrFlg = True
                                    End If

                                    '-----------------
                                    '桁チェック
                                    '-----------------
                                    '消込条件区分
                                    reconciletype = SafeVarcharLength(reconciletype, 1, isTruncated)
                                    If isTruncated = True Then
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & intRowidx} ：消込条件区分が桁数超過のためトリミングされました。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    End If
                                    '-----------------

                                    '請求先    (任意）
                                    'STRAMMIC.SECTMより取得
                                    billingto = ""
                                    errMsg = ""
                                    If _oderStageRepo.GetBillingTo(customerCode, billingto, errMsg) = False Then
                                        'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & xlRow.RowNumber} ：{errMsg}")
                                        'ErrFlg = True
                                    End If

                                    '-----------------
                                    '桁チェック
                                    '-----------------
                                    '請求先
                                    billingto = SafeVarcharLength(billingto, 25, isTruncated)
                                    If isTruncated = True Then
                                        errors.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　セル名 {xlRow.Cell(intColIdx).Address.ColumnLetter & intRowidx} ：請求先が桁数超過のためトリミングされました。:{If(String.IsNullOrEmpty(customeritemNo), productcode, customeritemNo)}")
                                    End If
                                    '-----------------

                                    'ここまででエラーフラグがあれば登録しない
                                    If ErrFlg = True Then

                                        errcnt += 1
                                        ErrFileFlg = True
                                        Continue For

                                    End If


                                    '受注ワーク登録用リストへ格納
#If CalenderType Then
                                    rowsForTemp2.Add(New OrdersStageRow With {
                                            .CustomerSettingId = CustomerSettingId,
                                            .CustomerCode = customerCode,
                                            .BillingTo = billingto,
                                            .CustomerOrderNo = customerorderNo,
                                            .DemandStatus = demandstatus,
                                            .ShipTo = shipto,
                                            .OrderDate = orderDate,
                                            .DueDate = FormatDate(dueDate),
                                            .CustomerItemNo = customeritemNo,
                                            .ItemNo = itemNo,
                                            .DemandQty = demandqty,
                                            .DemandUnit = demandunit,
                                            .CurrencyCode = currencycode,
                                            .ShipStockLocation = shipstocklocation,
                                            .CompanyId = "1000",
                                            .ProductCode = productcode,
                                            .BillingStandard = "S",
                                            .ShipProcessType = shipprocesstype,
                                            .DeliveryInstrFlag = deliveryinstrflag,
                                            .Remarks = remarks,
                                            .DeliveryCode = deliverycode,
                                            .TotalShipQty = totalshipqty,
                                            .TransportMethod = "2",
                                            .PreDailyOrderQty = predailyorderqty,
                                            .PreDailyDeliveryDate = predailydeliveryDate,
                                            .ImpFileStageId = impfilestageId,
                                            .OrderType = ordertype,
                                            .ProratedType = proratedtype,
                                            .CustomerInfoType = customerinfotype,
                                            .InfoType = infotype,
                                            .SelfFcstFlag = selffcstflag,
                                            .SelfFcstDeleteFlag = selffcstdeleteflag,
                                            .ReconcileType = reconciletype,
                                            .ImpRunId = newId,
                                            .Status = "IMPORTED",
                                            .ActiveFlag = "Y",
                                            .CustomerOrderLineNo = "0",
                                            .CreatedAt = Now,
                                            .CreatedUserId = UserId,
                                            .CreatedPgId = pgId,
                                            .UpdatedAt = Now,
                                            .UpdatedUserId = UserId,
                                            .UpdatedPgId = pgId,
                                            .CalenderType = calType,
                                            .ExpiryDate = expiryDate,
                                            .EffectiveDate = effectiveDate
                                        })
#Else
                                    rowsForTemp2.Add(New OrdersStageRow With {
                                            .CustomerSettingId = CustomerSettingId,
                                            .CustomerCode = customerCode,
                                            .BillingTo = billingto,
                                            .CustomerOrderNo = customerorderNo,
                                            .DemandStatus = demandstatus,
                                            .ShipTo = shipto,
                                            .OrderDate = orderDate,
                                            .DueDate = FormatDate(dueDate),
                                            .CustomerItemNo = customeritemNo,
                                            .ItemNo = itemNo,
                                            .DemandQty = demandqty,
                                            .DemandUnit = demandunit,
                                            .CurrencyCode = currencycode,
                                            .ShipStockLocation = shipstocklocation,
                                            .CompanyId = "1000",
                                            .ProductCode = productcode,
                                            .BillingStandard = "S",
                                            .ShipProcessType = shipprocesstype,
                                            .DeliveryInstrFlag = deliveryinstrflag,
                                            .Remarks = remarks,
                                            .DeliveryCode = deliverycode,
                                            .TotalShipQty = totalshipqty,
                                            .TransportMethod = "2",
                                            .PreDailyOrderQty = predailyorderqty,
                                            .PreDailyDeliveryDate = predailydeliveryDate,
                                            .ImpFileStageId = impfilestageId,
                                            .OrderType = ordertype,
                                            .ProratedType = proratedtype,
                                            .CustomerInfoType = customerinfotype,
                                            .InfoType = infotype,
                                            .SelfFcstFlag = selffcstflag,
                                            .SelfFcstDeleteFlag = selffcstdeleteflag,
                                            .ReconcileType = reconciletype,
                                            .ImpRunId = newId,
                                            .Status = "IMPORTED",
                                            .ActiveFlag = "Y",
                                            .CustomerOrderLineNo = "0",
                                            .CreatedAt = Now,
                                            .CreatedUserId = UserId,
                                            .CreatedPgId = pgId,
                                            .UpdatedAt = Now,
                                            .UpdatedUserId = UserId,
                                            .UpdatedPgId = pgId
                                        })
#End If

                                Next

                                ridx += 1

                            Next

                        End Using

                    End If

            End Select

            Return True

        End Function

        ''' <summary>
        ''' Yamaha robotex 内示/確定/ASTI 内示 ファイル読み込み Orders_stage テーブルに追加する
        ''' </summary>
        ''' <param name="tran"></param>
        ''' <param name="CustomerSettingId"></param>
        ''' <param name="customerCode"></param>
        ''' <param name="impfilestageId"></param>
        ''' <param name="spprocessType"></param>
        ''' <param name="strWorkFile"></param>
        ''' <param name="TorikomiFile"></param>
        ''' <param name="ErrFlg"></param>
        ''' <param name="ErrFileFlg"></param>
        ''' <param name="errcnt"></param>
        ''' <param name="FolderType"></param>
        ''' <param name="newId"></param>
        ''' <param name="UserId"></param>
        ''' <param name="pgId"></param>
        ''' <param name="errors"></param>
        ''' <param name="rowsForTemp2"></param>
        ''' <returns></returns>
        Public Shared Function YamahaRobotexOrdersStageImport(ByVal tran As OracleTransaction,
                                                       ByVal CustomerSettingId As Long,
                                                       ByVal customerCode As String,
                                                       ByVal impfilestageId As Long,
                                                       ByVal spprocessType As Integer,
                                                       ByVal strWorkFile As String,
                                                       ByVal TorikomiFile As String,
                                                       ByRef ErrFlg As Boolean,
                                                       ByRef ErrFileFlg As Boolean,
                                                       ByRef errcnt As Integer,
                                                       ByRef rpds As Integer,
                                                       ByVal FolderType As Integer,
                                                       ByVal newId As Integer,
                                                       ByVal UserId As String,
                                                       ByVal pgId As String,
                                                       ByVal errors As List(Of String),
                                                       ByVal rowsForTemp2 As List(Of OrdersStageRow)) As Boolean

            Dim calen = New CalenderRepository(Utils.GetConnectionString())
            Dim customerSetting = New CustomerRepository(Utils.GetConnectionString())
            Dim impRunRepo = New ImpRunRepository(Utils.GetConnectionString())
            Dim impFileStage = New ImpFilesStageRepository(Utils.GetConnectionString())
            Dim reps = New OrderStageRepository(Utils.GetConnectionString())
            Dim repsec = New SectmRepository(Utils.GetConnectionString())
            Dim rt As String = ""
            ' 内示 は データ変換後の csv ファイルを読み込む
            ' マトリックス設定は 使用せずに 直値 固定値で読み込む
            ' 受注ワーク(orders_stage)に追加する    
            'Dim customer = customerSetting.GetCustomerSetting(CustomerSettingId)
            'Dim customerCode = customer.Rows(0).Item("CustomerCode").ToString()
            Dim fileidx = 1         ' 行
            Dim deliverycode = "0001"

            Dim runRepo = impRunRepo.GetImpRun(tran.Connection, tran, status:="RUNNING", startedUserId:=UserId)
            Dim impRunId = Long.Parse(runRepo.Rows(0).Item("imp_run_id").ToString())
            'Dim stardedAt = Date.Parse(runRepo.Rows(0).Item("started_at").ToString())


            Dim impfFs = impFileStage.ToClass(impFileStage.GetImpFilesStage(tran.Connection, tran, impFileStageId:=impfilestageId)).ToList()
            Dim stardedAt = impfFs(0).CreatedAt

            Try
                Dim dt As DataTable
                ' ファイル形式確認
                Dim ft = YamahaRobotexFileCheck(strWorkFile)
                Select Case ft
                    Case YamahaRobotexType.Unknown
                        errcnt += 1
                        ErrFileFlg = True
                        Throw New ApplicationException($"ファイル{Path.GetFileName(strWorkFile)}が Yamaha robotex 内示/確定/ASTI内示 フォーマットではありません。")
                    ' ASTI 内示 Excel 形式の場合
                    Case YamahaRobotexType.ASTIInternalNotification2
                        ' Excel形式のCSVをDataTableに変換
                        dt = OrderProductionPlanExcelFile.OrderExcelAstiFileYamaharobotex(strWorkFile)
                    ' 内示
                    Case YamahaRobotexType.UnofficialNotice
                        rpds = 4        ' 1レコード 4データ
                        ' ファイル読み込み Yamaha Robotex 内示/確定/ASTI 追加内示 
                        dt = YamahaRobotexCreateNewDataSetFromCsv(strWorkFile, ft)
                    Case Else
                        ' ファイル読み込み Yamaha Robotex 内示/確定/ASTI 追加内示 
                        dt = YamahaRobotexCreateNewDataSetFromCsv(strWorkFile, ft)
                End Select

                Dim sysDate = DateTime.Now      ' システム日付
                'Dim dt = Utils.ConvertCsvToDataTable(filename)
                Dim ordersStage As New List(Of OrdersStageRow)
                Dim rcnt = 0
                For Each row As DataRow In dt.Rows

                    ErrFlg = False
                    Dim calType = "00001"
                    Dim orderStageRow = New OrdersStageRow
                    Dim shipto = ""
                    Dim customerItemNo As String = ""
                    Dim productCode As String = ""
                    Dim itemNo As String = ""
                    Dim errMsg As String = ""
                    Dim demandunit As String = ""
                    Dim currencycode As String = ""
                    Dim shipstocklocation As String = ""
                    Dim orderType As Integer = FolderType
                    Dim proratedType As Integer = 1
                    Dim reconciletype As Integer = 0
                    Dim dtcvt As DateTime = Nothing
                    Dim firstWorkingDay As Date
                    Dim shipprocesstype = ""
                    Dim totalshipqty As Decimal?
                    Dim demandQty As Long = 0
                    Dim comment = ""
                    Dim selfFcstFlag = ""
                    Dim selfFcstDeleteFlag = ""
                    Dim recordIdx = fileidx
#If CalenderType Then
                    Dim expiryDate As Date?
                    Dim effectiveDate As Date?
#End If
                    Select Case ft
                        Case YamahaRobotexType.UnofficialNotice ' 内示
                            'recordIdx = (fileidx - 1) \ 4 + 1
                            Dim idx = (fileidx - 1) \ 4 + 1
                            ' 実データの行番号を計算する
                            recordIdx = (idx - 1) * 4 + 1 + 1
                        Case Else
                    End Select
                    Dim ItemNoErrorFlag = False

                    ' File 取得
                    customerItemNo = row("客先品目No")
                    If (customerItemNo = "") Then
                        errMsg = "客先品目Noが不正な値です。:{customerItemNo}"
                        errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {recordIdx}：{errMsg}:{If(String.IsNullOrEmpty(customerItemNo), productCode, customerItemNo)}")
                        ErrFlg = True
                        ' このエラーは 以降のチェックをパス
                        ItemNoErrorFlag = True
                    End If
                    If (reps.GetProductCode(customerCode, customerItemNo, productCode, itemNo, errMsg) = False) Then
                        errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {recordIdx}：{errMsg}:{If(String.IsNullOrEmpty(customerItemNo), productCode, customerItemNo)}")
                        ErrFlg = True
                        ' このエラーは 以降のチェックをパス
                        ItemNoErrorFlag = True
                    End If
                    '--------------
#If CalenderType Then
                    ' 有効日/失効日 取得
                    If (reps.GetExpiryEffectiveDate(productCode, expiryDate, effectiveDate, errMsg) = False) Then
                        'errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {recordIdx}：{errMsg}:{customerItemNo}")
                    End If

                    ' CalenderType 取得
                    calType = repsec.GetCalenderType(tran.Connection, tran, customerCode, shipstocklocation)
                    If (String.IsNullOrEmpty(calType)) Then
                        calType = "00001"
                    End If
#End If
                    '--------------
                    If (ItemNoErrorFlag = False) Then
                        Dim ddate = row("希望納期")
                        If (ddate = "") Then
                            ddate = CDate("1900/01/01").ToString("yyyyMMdd")
                            errMsg = "希望納期が不正な値です。"
                            errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {recordIdx}：{errMsg}:{If(String.IsNullOrEmpty(customerItemNo), productCode, customerItemNo)}")
                            ErrFlg = True
                        End If
                        dtcvt = DateTime.ParseExact(ddate, "yyyyMMdd", Nothing)
                        ' 月初稼働日
                        firstWorkingDay = calen.GetFirstWorkingDay(calType, dtcvt)

                        Dim dqty = row("需要数")
                        If (dqty = "") Then
                            dqty = 0
                            errMsg = "需要数が不正な値です。"
                            errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {recordIdx}：{errMsg}:{If(String.IsNullOrEmpty(customerItemNo), productCode, customerItemNo)}")
                            ErrFlg = True
                        End If
                        demandQty = Long.Parse(dqty)

                        comment = row("コメント")
                        If (comment = Nothing) Then
                            comment = ""
                        End If

                        selfFcstFlag = row("ASTI追加内示フラグ")
                        If (selfFcstFlag = "") Then
                            selfFcstFlag = "N"
                            errMsg = "ASTI追加内示フラグが不正な値です。"
                            errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {recordIdx}：{errMsg}:{If(String.IsNullOrEmpty(customerItemNo), productCode, customerItemNo)}")
                            ErrFlg = True
                        End If

                        selfFcstDeleteFlag = row("ASTI追加内示削除フラグ")
                        If (selfFcstDeleteFlag = "") Then
                            selfFcstDeleteFlag = "N"
                            errMsg = "ASTI追加内示削除フラグが不正な値です。"
                            errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {recordIdx}：{errMsg}:{If(String.IsNullOrEmpty(customerItemNo), productCode, customerItemNo)}")
                            ErrFlg = True
                        End If

                        ' Field 検索
                        If (reps.GetShipTo(customerCode, deliverycode, shipto, errMsg) = False) Then
                            errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {recordIdx}：{errMsg}:{If(String.IsNullOrEmpty(customerItemNo), productCode, customerItemNo)}")
                            ErrFlg = True
                        End If

                        If (reps.GetDemandUnit(productCode, demandunit, errMsg) = False) Then
                            errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {recordIdx}：{errMsg}:{If(String.IsNullOrEmpty(customerItemNo), productCode, customerItemNo)}")
                            ErrFlg = True
                        End If
                        If (reps.GetCurrencyCode(customerCode, currencycode, errMsg) = False) Then
                            errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {recordIdx}：{errMsg}:{If(String.IsNullOrEmpty(customerItemNo), productCode, customerItemNo)}")
                        End If
                        If (reps.GetShipStockLocation(productCode, shipstocklocation, errMsg) = False) Then
                            errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {recordIdx}：{errMsg}:{If(String.IsNullOrEmpty(customerItemNo), productCode, customerItemNo)}")
                            ErrFlg = True
                        End If
                        If (reps.GetProratedType(CustomerSettingId, FolderType, proratedType, errMsg) = False) Then
                            errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {recordIdx}：{errMsg}:{If(String.IsNullOrEmpty(customerItemNo), productCode, customerItemNo)}")
                        End If
                        If (reps.GetReconcileType(CustomerSettingId, FolderType, reconciletype, errMsg) = False) Then
                            errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　Row {recordIdx}：{errMsg}:{If(String.IsNullOrEmpty(customerItemNo), productCode, customerItemNo)}")
                        End If

                        ' 固定値 1: 内示 2: 確定 3: それ以外
                        shipprocesstype = If(orderType = 1, "O", If(orderType = 2, "E", "K"))

                        ' Yamaha Data set
                        orderStageRow.CustomerSettingId = CustomerSettingId             ' /IMP_FILES_STAGE.CUSTOMER_SETTING_ID
                        orderStageRow.CustomerCode = customerCode                       ' /CUSTOMER_SETTING_MST.CUSTOMER_CODE
                        orderStageRow.ShipTo = customerCode & "0001"                    ' /'SECTD.FSECTCD + CUSTOMER_CODE
                        orderStageRow.OrderDate = sysDate.Date
                        orderStageRow.ItemNo = itemNo                                   ' (品目No) ASTI 品番
                        orderStageRow.DemandUnit = demandunit                           ' / ITEMM.FUNIT
                        orderStageRow.CurrencyCode = currencycode                       ' / Sectm.FCURR
                        orderStageRow.ShipStockLocation = shipstocklocation             ' /'SHPROUTM.FSHPWHCD
                        orderStageRow.CompanyId = "1000"                                ' 固定値
                        orderStageRow.ProductCode = productCode                         ' / PRDSLSODRM.FPRDCD(品目No)
                        orderStageRow.BillingStandard = "S"                             ' /'S' 固定値
                        orderStageRow.DeliveryInstrFlag = If(orderType = 3, "Y", "N")   ' / 納入指示('Y') 以外('N')
                        'orderStageRow.Remarks = ""
                        orderStageRow.DeliveryCode = "0001"                             ' /0001 '固定値
                        orderStageRow.TransportMethod = 2                               ' / 2 固定値
                        orderStageRow.ImpFileStageId = impfilestageId                   ' IMP_FILES_STAGE.IMP_FILE_STAGE_ID
                        orderStageRow.OrderType = orderType                             ' /内示(1) 確定(2)
                        orderStageRow.ProratedType = proratedType                       ' / 日割り(1)
                        orderStageRow.CustomerInfoType = ""                             ' null
                        orderStageRow.InfoType = "I"                                    ' "I" 新規追加
                        orderStageRow.SelfFcstDeleteFlag = "N"                          ' /'N'
                        orderStageRow.ReconcileType = reconciletype                     ' IMP_RULE_MST.RECONCILE_TYPE
                        orderStageRow.ImpRunId = impRunId                               ' IMP_RUN.IMP_RUN_ID
                        orderStageRow.CreatedAt = stardedAt                             ' IMP_RUN.STARTED_AT
                        orderStageRow.CreatedUserId = UserId                            ' ログイン情報
                        '-----------------------------------------------

                        ' 取込月 
                        If (firstWorkingDay.Date < stardedAt.Value.Date) Then
                            firstWorkingDay = stardedAt.Value.Date
                        End If

                        ' CustomerOrderNo IM_受注仕様_20260113+(1)_天方.xlsx YAMAHAロボティックス取り込み フロー.xlsx [OSMDB Orders]
                        ' 内示: 当月の稼動日初日 確定: "R" + 客先発注No それ以外: 当月の稼動日初日 
                        orderStageRow.CustomerOrderNo = If(ft = YamahaRobotexType.UnofficialNotice, firstWorkingDay.ToString("yyyyMMdd"), If(ft = YamahaRobotexType.Confirmed, "R" & row("客先発注No"), firstWorkingDay.ToString("yyyyMMdd")))

                        'firstWorkingDay = calen.GetFirstWorkingDay(calType, dtcvt)
                        orderStageRow.DueDate = firstWorkingDay
                        orderStageRow.CustomerItemNo = customerItemNo
                        orderStageRow.DemandQty = demandQty
                        orderStageRow.Remarks = comment
                        orderStageRow.SelfFcstFlag = selfFcstFlag
                        orderStageRow.SelfFcstDeleteFlag = selfFcstDeleteFlag

                        orderStageRow.DemandStatus = If(orderType = 1, "F", "O")        ' 内示('F') 内示以外('O')
                        orderStageRow.ShipProcessType = shipprocesstype                 ' / 内示('O') 確定('E') 以外('K')
                        orderStageRow.TotalShipQty = totalshipqty                       ' / 内示(なし) 以外(0)
                        orderStageRow.PreDailyOrderQty = orderStageRow.DemandQty        ' 3.需要数
                        orderStageRow.PreDailyDeliveryDate = orderStageRow.DueDate      ' 2.日付

                        orderStageRow.Status = "IMPORTED"                               ' 固定値
                        orderStageRow.ActiveFlag = "Y"                                  ' 固定値
                        orderStageRow.CreatedPgId = "OrderImport(Execute)"              ' 固定値
                        orderStageRow.UpdatedAt = stardedAt
                        orderStageRow.UpdatedUserId = UserId
                        orderStageRow.UpdatedPgId = "OrderImport(Execute)"              ' 固定値
#If CalenderType Then
                        orderStageRow.CalenderType = calType                            ' / CALENDAR_MST.CAL_TYPE
                        orderStageRow.EffectiveDate = effectiveDate                     ' / EXPIRY_DATE DATE
                        orderStageRow.ExpiryDate = expiryDate                           ' / EFFECTIVE_DATE
#End If
                    End If
                    'ここまででエラーフラグがあれば登録しない
                    If ErrFlg = True Then
                        fileidx += 1
                        errcnt += 1
                        'ErrFileFlg = True
                        Continue For
                    End If

                    ' 登録
                    ordersStage.Add(orderStageRow)
                    fileidx += 1            ' 行カウント+1
                Next

                If (rt = "") Then
                    '' OrderStage 追加
                    'rt = reps.InsertRange(conn, tran, OrderStageRepository.OrdersTable.Orders, ordersStage)
                    For Each osr In ordersStage
                        rowsForTemp2.Add(osr)
                    Next
                End If
            Catch ex As Exception
                errors.Add($"取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　{ex.Message}")
            End Try

            ErrFlg = errors.Count <> 0 And rowsForTemp2.Count = 0

            Return errors.Count = 0

        End Function

        ''' <summary>
        ''' ファイル名（パス）からYamaha robotex 内示ファイルの種類を判定します
        ''' </summary>
        ''' <param name="filename"></param>
        ''' <returns></returns>
        Private Shared Function YamahaRobotexFileCheck(filename As String) As YamahaRobotexType

            If String.IsNullOrEmpty(filename) OrElse Not File.Exists(filename) Then
                Return YamahaRobotexType.Unknown
            End If

            ' ASTI 内示ファイルが Excel 形式の場合
            If (Path.GetExtension(filename).ToLower() = ".xlsx") Then
                Return YamahaRobotexType.ASTIInternalNotification2
            End If

            Try
                ' 先頭行のみを読み込み
                Dim firstLine As String = ""
                Using reader As New StreamReader(filename, Encoding.GetEncoding("Shift_JIS"))
                    firstLine = reader.ReadLine()
                    'タイトル "" 囲まれている場合削除
                    firstLine = firstLine.Replace("""", "")
                    firstLine = Strings.StrConv(firstLine, VbStrConv.Narrow)
                End Using

                If String.IsNullOrEmpty(firstLine) Then
                    Return YamahaRobotexType.Unknown
                End If

                ' 判定処理（前方一致で判定）
                If firstLine.StartsWith(Strings.StrConv("部品番号,部品名称,,日付", VbStrConv.Narrow)) Then
                    Return YamahaRobotexType.UnofficialNotice
                ElseIf firstLine.StartsWith(Strings.StrConv("部品番号,部品名称,納入指示日,", VbStrConv.Narrow)) Then
                    Return YamahaRobotexType.Confirmed
                ElseIf firstLine.StartsWith(Strings.StrConv("取引先コード,客先発注No,", VbStrConv.Narrow)) Then
                    Return YamahaRobotexType.ASTIInternalNotification
                End If

            Catch ex As Exception
                ' エラーハンドリング（必要に応じてログ出力など）
                Return YamahaRobotexType.Unknown
            End Try

            Return YamahaRobotexType.Unknown

        End Function

        Public Shared Function OrdersStageSaved(ByVal tran As OracleTransaction,
                                            ByVal CustomerSettingId As Long,
                                            ByVal impfilestageId As Long,
                                            ByVal FolderType As Integer,
                                            ByVal ReconcileFlag As String,
                                            ByVal FcstReconcileFlag As String,
                                            ByVal blnHandFlag As Boolean,
                                            ByVal UserId As String,
                                            ByVal pgId As String,
                                            ByVal rowsForTemp2 As List(Of OrdersStageRow),
                                            ByVal spprocesstype As Integer
                                            ) As OrderStageImport

            Dim _oderStageRepo As New OrderStageRepository(Utils.GetConnectionString())
            Dim _impFileStageRepo As New ImpFilesStageRepository(Utils.GetConnectionString())
            Dim _prodPlanRepo As New OrderRepository(Utils.GetConnectionString())

            Dim result As New OrderStageImport()

            Dim cnt As Integer = 0

            Dim ReconcileType As Integer = 1
            If rowsForTemp2.Count > 0 AndAlso rowsForTemp2(0).ReconcileType.HasValue Then
                ReconcileType = rowsForTemp2(0).ReconcileType.Value
            End If

            '-----------------
            '受注ワーク削除 ※customerSettingId、folderType単位で削除
            '-----------------
            _oderStageRepo.DeleteRange(tran, CustomerSettingId, FolderType)

            '-----------------
            ' 2026/12/16
            'PROD_PLAN Table の ファイル出力 未完了 データの status を戻す
            '-----------------
            _prodPlanRepo.UpdateStatusToExported(tran, CustomerSettingId)

            '-----------------------------------------------
            '取込ファイルの内容を受注ワーク登録
            cnt = _oderStageRepo.InsertRange(tran, rowsForTemp2)
            '-----------------------------------------------

            result.InsertedCount = cnt

            If cnt > 0 Then


                '-----------------------------------------------
                'IMP_FILE_STAGEを更新
                Dim strHandFlag As String = ""
                'If chkHandFlag.Checked = True Then
                If blnHandFlag = True Then
                    strHandFlag = "Y"
                Else
                    strHandFlag = "N"
                End If

                Dim rowsForTemp3 = New List(Of ImpFilesStageRow) From {
                                                        New ImpFilesStageRow With {
                                                            .ImpFileStageId = impfilestageId,
                                                            .HandFlag = strHandFlag,
                                                            .Status = "PARSED",
                                                            .UpdatedAt = Now,
                                                            .UpdatedUserId = UserId,
                                                            .UpdatedPgId = pgId
                                                            }
                                                        }

                _impFileStageRepo.UpdateRange(tran, rowsForTemp3)
                '-----------------------------------------------
                rowsForTemp2.Clear()

                'ORDER_STAGEにORDERSのレコード追加
                rowsForTemp2 = New List(Of OrdersStageRow) From {
                                        New OrdersStageRow With {
                                            .CustomerSettingId = CustomerSettingId
                                        }
                                    }
                _oderStageRepo.InsertStageFromOrders(tran, CustomerSettingId)
                '-----------------------------------------------

                If spprocesstype = 1 Then
                    '-----------------------------------------------
                    ' スズキ特殊加工 (Stage 2 工程6)
                    '-----------------------------------------------
                    ' 1. 出荷先変換 (SUZUKI_SPIRITS_CONVERSION_MST)
                    _oderStageRepo.ConvertShipToForSuzuki(tran, CustomerSettingId)

                    ' 2. 内示加工 (0602除外、0600/0813/6604洗い替え)
                    _oderStageRepo.ReplaceNaijiRelationSuzuki(tran, impfilestageId, CustomerSettingId, Now, UserId, pgId)

                    ' 3. 受注残加工
                    If ReconcileFlag = "Y" Then
                        _oderStageRepo.BacklogForecast(tran, CustomerSettingId, impfilestageId, ReconcileType, Now, UserId, pgId)
                    End If

                    ' 4. 納入指示加工: 打切 / 取消
                    _oderStageRepo.UpdateClese(tran, impfilestageId, 3)
                    _oderStageRepo.UpdateCancel(tran, impfilestageId, 3)

                    ' 5. 納入指示加工: 内示消込 (0650/0651->0600, 0814->0813, 6624->6604)
                    If FcstReconcileFlag = "Y" Then
                        _oderStageRepo.ReconcileForecastSuzuki(tran, CustomerSettingId, impfilestageId, Now, UserId, pgId)
                    End If

                    ' 6. 納入指示 新規確定
                    _oderStageRepo.UpdateKakuteiNewOrdersSuzuki(tran, impfilestageId)

                    ' 7. 内示 (0600, 0602, 6604) ステータスを 'PROCESSED' に更新
                    _oderStageRepo.UpdateNaijiStatusProcessed(tran, impfilestageId)

                Else

                    '-----------------------------------------------
                    '--------
                    '内示加工
                    '--------
                    '今回取込した内示データの抽出
                    Dim dtNaiji As DataTable = _oderStageRepo.GetNaijiData(tran, impfilestageId)

                    '今回取込した内示データの件数をチェック
                    If dtNaiji.Rows.Count > 0 Then

                        If (spprocesstype <> 3) Then
                            ' Yamaha robotex 以外
                            '内示洗い替え
                            _oderStageRepo.ReplaceNaijiRelation(tran, impfilestageId, CustomerSettingId, Now, UserId, pgId)

                            'ステータス更新
                            _oderStageRepo.UpdateNaijiStatusProcessed(tran, impfilestageId)

                        ElseIf (spprocesstype = 3) Then
                            ' Yamaha robotex 
                            '内示洗い替え
                            _oderStageRepo.ReplaceNaijiRelationYamahaRobotex(tran, impfilestageId, CustomerSettingId, Now, UserId, pgId)

                            'ステータス更新
                            _oderStageRepo.UpdateNaijiStatusProcessed(tran, impfilestageId)
                        End If

                        '2026/05/26 酒井 フェーズ2 受注残対応
                        '受注残加工
                        '消込フラグをチェック
                        If ReconcileFlag = "Y" Then

                            '--------------------------------
                            '受注残消込
                            '--------------------------------
                            _oderStageRepo.BacklogForecast(tran,
                                                       CustomerSettingId,
                                                       impfilestageId,
                                                       ReconcileType,
                                                       Now,
                                                       UserId,
                                                       pgId)
                        End If
                        '--

                    End If
                    '-----------------------------------------------

                    '-----------------------------------------------
                    '--------
                    '確定加工
                    '--------

                    '打切処理
                    _oderStageRepo.UpdateClese(tran, impfilestageId, 2)

                    '取消処理
                    _oderStageRepo.UpdateCancel(tran, impfilestageId, 2)

                    '2026/11/13
                    '取込データ需要数ゼロチェック
                    '需要数ゼロで客先発注No、客先品目Noが一致する過去データが存在しない場合は取込対象
                    _oderStageRepo.UpdateForExclusion(tran, CustomerSettingId, impfilestageId, 2)
                    '--

                    '確定データ無効化(客先発注No、客先品目No)
                    _oderStageRepo.ReplaceKakuteiRelation(tran,
                                                      CustomerSettingId,
                                                      impfilestageId,
                                                      Now,
                                                      UserId,
                                                      pgId)


                    'デバック用
                    'tran.Commit()
                    'Exit Sub
                    '消込フラグをチェック
                    If ReconcileFlag = "Y" Then

                        '確定の抽出
                        Dim dtKakutei As DataTable = _oderStageRepo.GetKakuteiData(tran, impfilestageId)

                        If dtKakutei.Rows.Count > 0 Then

                            '--------------------------------
                            '確定データで内示消込
                            '--------------------------------
                            ' 通常
                            If (spprocesstype <> 3) Then
                                _oderStageRepo.ReconcileForecast(tran,
                                                             CustomerSettingId,
                                                             impfilestageId,
                                                             2,
                                                             ReconcileType,
                                                             Now,
                                                             UserId,
                                                             pgId)


                            Else
                                ' Yamaha Robotex
                                _oderStageRepo.ReconcileForecastYamahaRobotex(tran,
                                                             CustomerSettingId,
                                                             impfilestageId,
                                                             2,
                                                             ReconcileType,
                                                             Now,
                                                             UserId,
                                                             pgId)

                                ' Yamaha robotex 指示日更新
                                '
                                ' 残った内示の指示日は確定指示日の翌日とする。
                                ' ただし、確定指示日が月末日の場合、
                                ' 確定指示日と同じ日付とする
                                _oderStageRepo.ResetShipScheduledateYamahaRobotex(tran,
                                                   CustomerSettingId,
                                                   impfilestageId,
                                                   ReconcileType,
                                                   Now,
                                                   UserId,
                                                   pgId)

                            End If
                        End If
                    End If
                    '--------------------------------
                    '確定 新規 info_type null の場合 ここで "I"
                    '--------------------------------
                    _oderStageRepo.UpdateKakuteiNewOrders(tran, impfilestageId)

                    '-----------------------------------------------


                    '-----------------------------------------------
                    '--------
                    '納入指示加工
                    '--------

                    '打切処理
                    _oderStageRepo.UpdateClese(tran, impfilestageId, 3)

                    '取消処理
                    _oderStageRepo.UpdateCancel(tran, impfilestageId, 3)

                    '2026/11/13
                    '取込データ需要数ゼロチェック
                    '需要数ゼロで客先発注No、客先品目Noが一致する過去データが存在しない場合は取込対象
                    '_oderStageRepo.UpdateForExclusion(tran, CustomerSettingId, impfilestageId, 3)
                    '--

                    '消込フラグをチェック
                    If ReconcileFlag = "Y" Then


                        '--------------------------------
                        '確定消込 ※客先発注No、客先品目Noでの消込
                        '--------------------------------
                        '確定消込(客先発注No、客先品目No)
                        '_oderStageRepo.ExecuteOrderReconciliationByOrderNo(tran,
                        '                                               CustomerSettingId,
                        '                                               impfilestageId,
                        '                                               Now,
                        '                                               UserId,
                        '                                               pgId)
                        '2026/11/19 酒井  PLOD_PLANでも確定消込をする
                        '戻り値として確定消込で消込された品目No毎の数量を引数として受け取る
                        'Dim consumedDict As Dictionary(Of String, Decimal) = _oderStageRepo.ExecuteOrderReconciliationByOrderNo(tran,
                        '                                               CustomerSettingId,
                        '                                               impfilestageId,
                        '                                               Now,
                        '                                               UserId,
                        '                                               pgId)
                        Dim stageConsumedDict As Dictionary(Of String, Decimal) = Nothing
                        Dim prodPlanConsumedDict As Dictionary(Of String, Decimal) = Nothing
                        _oderStageRepo.ExecuteOrderReconciliationByOrderNo(tran,
                                                                       CustomerSettingId,
                                                                       impfilestageId,
                                                                       Now,
                                                                       UserId,
                                                                       pgId,
                                                                       stageConsumedDict,
                                                                       prodPlanConsumedDict)
                        '--

                        '内示消込フラグをチェック
                        If FcstReconcileFlag = "Y" Then

                            '納入指示注文の抽出
                            Dim dtNonyuSiji As DataTable = _oderStageRepo.GetNonyuSijiData(tran, impfilestageId)

                            If dtNonyuSiji.Rows.Count > 0 Then

                                ''デバック用
                                'tran.Commit()
                                'Exit Sub

                                ''--------------------------------
                                ''納入指示データで内示消込
                                ''--------------------------------
                                ' 通常
                                If (spprocesstype <> 3) Then
                                    '_oderStageRepo.ReconcileForecast(tran,
                                    '                             CustomerSettingId,
                                    '                             impfilestageId,
                                    '                             3,
                                    '                             ReconcileType,
                                    '                             Now,
                                    '                             UserId,
                                    '                             pgId)
                                    '確定消込で消込された品目No毎の数量を渡す
                                    _oderStageRepo.ReconcileForecast(tran,
                                                             CustomerSettingId,
                                                             impfilestageId,
                                                             3,
                                                             ReconcileType,
                                                             Now,
                                                             UserId,
                                                             pgId,
                                                             stageConsumedDict,
                                                             prodPlanConsumedDict)
                                    ' Yamaha Robotex
                                Else
                                    _oderStageRepo.ReconcileForecastYamahaRobotex(tran,
                                                             CustomerSettingId,
                                                             impfilestageId,
                                                             2,
                                                             ReconcileType,
                                                             Now,
                                                             UserId,
                                                             pgId,
                                                             stageConsumedDict,
                                                             prodPlanConsumedDict)
                                End If

                            End If

                        End If

                    End If

                    '--------------------------------
                    '納入指示 新規
                    '--------------------------------
                    _oderStageRepo.UpdateNonyuSijiNewOrders(tran, impfilestageId)

                    '-----------------------------------------------

                End If


                'If ErrFlg = False Then

                '    resultCnt += 1
                '    resultRowCnt += cnt

                '    successs.Add($" 取引先コード：{CustomerCode}　取込ファイル：[{TorikomiFile} ]　読込 {cnt} 件　異常 {errcnt} 件")
                '    'successs.Add($" 取引先コード：{customerCode}　取込ファイル：[{TorikomiFile} ]　読込 {cnt} 件")

                '    'errcnt = 0

                'End If

                '2026/10/21 消込済データ件数を取得
                result.ReConciledCount = _oderStageRepo.GetReconciledCount(tran, impfilestageId)
                '--

                ' YamahaRObotex の場合、需要数0 のOrderStageから削除する
                If (spprocesstype = 3) Then
                    ' Demand_Qty 0 のレコードを削除する
                    result.DeleteCount = _oderStageRepo.DeleteZeroDemandOrders(tran, CustomerSettingId)
                End If

            Else

                '取込対象が一件も無い場合、
                'nodata.Add($" 取引先コード：{CustomerCode}　取込ファイル：[{TorikomiFile} ]　対象データが1件も無いため破棄してください。")

            End If

            result.IsValid = True
            Return result

        End Function

        ''' <summary>
        ''' 配列に格納された取込データをワークテーブルに一括保存します。
        ''' </summary>
        Private Shared Sub SaveImportDataToWorkTable(
            ByVal tran As OracleTransaction,
            ByVal impDataList() As ImportDataType,
            ByVal impFileStageId As Long,
            ByVal newId As Integer,
            ByVal UserId As String,
            ByVal pgId As String)

            ' 配列が空、またはデータが1件もない場合は処理を抜ける
            If impDataList Is Nothing OrElse impDataList.Length = 0 Then Return
            ' 配列が初期化（0）のままで、かつ有効なデータが1件もセットされていなければスキップ
            If impDataList.Length = 1 AndAlso String.IsNullOrEmpty(impDataList(0).customeritemNo) Then Return

            Dim nowTime As DateTime = DateTime.Now

            '前回の取込データを一旦すべて無効化する(active_flag = 'N')
            Dim updateSql As String = "
                    UPDATE yamaha_imp_orders
                    SET active_flag = 'N'
                    WHERE active_flag = 'Y'
                      AND created_at < :p_now_time
                      AND customer_code = :p_customer_code
                      AND publication_date = :p_publication_date
                      AND publication_time = :p_publication_time
                      AND customer_item_no = :p_customer_item_no"

            Using updCmd As New OracleCommand(updateSql, tran.Connection)
                updCmd.BindByName = True
                updCmd.CommandType = CommandType.Text

                updCmd.Parameters.Add("p_now_time", OracleDbType.Date)
                updCmd.Parameters.Add("p_customer_code", OracleDbType.Varchar2, 25)
                updCmd.Parameters.Add("p_publication_date", OracleDbType.Date)
                updCmd.Parameters.Add("p_publication_time", OracleDbType.Int32)
                updCmd.Parameters.Add("p_customer_item_no", OracleDbType.Varchar2)

                For i As Integer = 0 To UBound(impDataList)
                    updCmd.Parameters("p_now_time").Value = nowTime
                    updCmd.Parameters("p_customer_code").Value = SafeVarchar(impDataList(i).customercode, 25)
                    updCmd.Parameters("p_publication_date").Value = Date.ParseExact(impDataList(i).hakkobi, "yyyyMMdd", Nothing)
                    updCmd.Parameters("p_publication_time").Value = impDataList(i).hakkojikan
                    updCmd.Parameters("p_customer_item_no").Value = impDataList(i).customeritemNo

                    updCmd.ExecuteNonQuery()
                Next
            End Using

            Dim sql As String = "
                        INSERT INTO yamaha_imp_orders (
                            imp_file_stage_id, hinmoku_gyo_no, order_gyo_no, customer_code, siyosha, status, customer_item_no, nonyuplat,
                            yokisyuuyousuu, yokibangou, ordersikibetu_no, nonyusijibi, nonyujikan,
                            nonyusijisu, cardkubun, naijikubun, icdenpyo_no, nohinsho_no,
                            publication_date, publication_time, imp_run_id, active_flag,
                            created_at, created_user_id, created_pg_id
                        ) VALUES (
                            :p_imp_file_stage_id, :p_hinmoku_gyo_no, :p_order_gyo_no, :p_customer_code, :p_siyosha, :p_status, :p_customer_item_no, :p_nonyuplat,
                            :p_yokisyuuyousuu, :p_yokibangou, :p_ordersikibetu_no, :p_nonyusijibi, :p_nonyujikan,
                            :p_nonyusijisu, :p_cardkubun, :p_naijikubun, :p_icdenpyo_no, :p_nohinsho_no,
                            :p_publication_date, :p_publication_time, :p_imp_run_id, :p_active_flag,
                            :p_created_at, :p_created_user_id, :p_created_pg_id
                        )"

            Using cmd As New OracleCommand(sql, tran.Connection)
                'cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text

                cmd.Parameters.Clear()

                ' 処理高速化のため、ループ外で一度だけ型を定義
                cmd.Parameters.Add("p_imp_file_stage_id", OracleDbType.Int64)
                cmd.Parameters.Add("p_hinmoku_gyo_no", OracleDbType.Int32)
                cmd.Parameters.Add("p_order_gyo_no", OracleDbType.Int32)
                cmd.Parameters.Add("p_customer_code", OracleDbType.Varchar2, 25)
                cmd.Parameters.Add("p_siyosha", OracleDbType.Varchar2)
                cmd.Parameters.Add("p_status", OracleDbType.Varchar2)
                cmd.Parameters.Add("p_customer_item_no", OracleDbType.Varchar2)
                cmd.Parameters.Add("p_nonyuplat", OracleDbType.Varchar2)
                cmd.Parameters.Add("p_yokisyuuyousuu", OracleDbType.Int32)
                cmd.Parameters.Add("p_yokibangou", OracleDbType.Varchar2)
                cmd.Parameters.Add("p_ordersikibetu_no", OracleDbType.Varchar2)
                cmd.Parameters.Add("p_nonyusijibi", OracleDbType.Varchar2)
                cmd.Parameters.Add("p_nonyujikan", OracleDbType.Varchar2)
                cmd.Parameters.Add("p_nonyusijisu", OracleDbType.Int32)
                cmd.Parameters.Add("p_cardkubun", OracleDbType.Varchar2)
                cmd.Parameters.Add("p_naijikubun", OracleDbType.Varchar2)
                cmd.Parameters.Add("p_icdenpyo_no", OracleDbType.Varchar2)
                cmd.Parameters.Add("p_nohinsho_no", OracleDbType.Varchar2)

                cmd.Parameters.Add("p_publication_date", OracleDbType.Date)
                cmd.Parameters.Add("p_publication_time", OracleDbType.Int32)

                cmd.Parameters.Add("p_imp_run_id", OracleDbType.Long)
                cmd.Parameters.Add("p_active_flag", OracleDbType.Char, 1)
                cmd.Parameters.Add("p_created_at", OracleDbType.Date)
                cmd.Parameters.Add("p_created_user_id", OracleDbType.Varchar2, 9)
                cmd.Parameters.Add("p_created_pg_id", OracleDbType.Varchar2, 150)

                ' 配列の全要素をループしてインサートを実行
                For i As Integer = 0 To UBound(impDataList)
                    cmd.Parameters("p_imp_file_stage_id").Value = impFileStageId
                    cmd.Parameters("p_hinmoku_gyo_no").Value = impDataList(i).hinmokugyoNo
                    cmd.Parameters("p_order_gyo_no").Value = impDataList(i).ordergyoNo
                    cmd.Parameters("p_customer_code").Value = SafeVarchar(impDataList(i).customercode, 25)
                    cmd.Parameters("p_siyosha").Value = impDataList(i).siyosha
                    cmd.Parameters("p_status").Value = impDataList(i).status
                    cmd.Parameters("p_customer_item_no").Value = impDataList(i).customeritemNo
                    cmd.Parameters("p_nonyuplat").Value = impDataList(i).nonyuplat
                    cmd.Parameters("p_yokisyuuyousuu").Value = If(String.IsNullOrEmpty(impDataList(i).yokisyuuyousuu), DBNull.Value, Convert.ToInt32(impDataList(i).yokisyuuyousuu))
                    cmd.Parameters("p_yokibangou").Value = impDataList(i).yokibangou
                    cmd.Parameters("p_ordersikibetu_no").Value = impDataList(i).ordersikibetuNo
                    cmd.Parameters("p_nonyusijibi").Value = impDataList(i).nonyusijibi
                    cmd.Parameters("p_nonyujikan").Value = impDataList(i).nonyujikan
                    cmd.Parameters("p_nonyusijisu").Value = If(String.IsNullOrEmpty(impDataList(i).nonyusijisu), DBNull.Value, Convert.ToInt32(impDataList(i).nonyusijisu))
                    cmd.Parameters("p_cardkubun").Value = impDataList(i).cardkubun
                    cmd.Parameters("p_naijikubun").Value = impDataList(i).naijikubun
                    cmd.Parameters("p_icdenpyo_no").Value = impDataList(i).icdenpyoNo
                    cmd.Parameters("p_nohinsho_no").Value = impDataList(i).nohinshoNo

                    cmd.Parameters("p_publication_date").Value = Date.ParseExact(impDataList(i).hakkobi, "yyyyMMdd", Nothing)
                    cmd.Parameters("p_publication_time").Value = impDataList(i).hakkojikan

                    cmd.Parameters("p_imp_run_id").Value = newId
                    cmd.Parameters("p_active_flag").Value = "Y"
                    cmd.Parameters("p_created_at").Value = nowTime
                    cmd.Parameters("p_created_user_id").Value = SafeVarchar(UserId, 9)
                    cmd.Parameters("p_created_pg_id").Value = SafeVarchar(pgId, 150)


                    Try

                        cmd.ExecuteNonQuery()

                    Catch ex As OracleException
                        ' ★ 配列バインドエラーの詳細をキャッチします
                        Dim errorLog As New System.Text.StringBuilder()
                        errorLog.AppendLine($"【Oracle配列バインドエラー】コード: {ex.Number} - {ex.Message}")

                        For Each err As OracleError In ex.Errors
                            ' 何件目（インデックス）でエラーが起きたかを出力
                            errorLog.AppendLine($"発生インデックス (0始まり): {err.ArrayBindIndex} 件目（実データ12件目など）")
                            errorLog.AppendLine($"エラー詳細: {err.Message}")

                            ' エラーが起きた実際のデータの中身を特定
                            If err.ArrayBindIndex >= 0 AndAlso err.ArrayBindIndex < impDataList.Count Then
                                Dim targetData = impDataList(err.ArrayBindIndex)
                                errorLog.AppendLine($"対象 customer_code: {targetData.customercode}")
                                errorLog.AppendLine($"対象 customer_item_no: {targetData.customeritemNo}")
                            End If
                        Next

                        ' ログ出力（コンソルやデバッグウィンドウ、ログファイル等に合わせて変更してください）
                        Console.WriteLine(errorLog.ToString())
                        System.Diagnostics.Debug.WriteLine(errorLog.ToString())

                        ' 外側でコミットされないよう、例外を再スローして上位に知らせる
                        Throw

                    End Try

                Next
            End Using
        End Sub

        ''' <summary>
        ''' 配列に格納された取込データをワークテーブルに一括保存します。
        ''' </summary>
        Private Shared Sub SaveImportDataToWorkTable2(
            ByVal tran As OracleTransaction,
            ByVal impDataList() As ImportDataType,
            ByVal impFileStageId As Long,
            ByVal newId As Integer,
            ByVal UserId As String,
            ByVal pgId As String)

            ' 配列が空、またはデータが1件もない場合は処理を抜ける
            If impDataList Is Nothing OrElse impDataList.Length = 0 Then Return
            ' 配列が初期化（0）のままで、かつ有効なデータが1件もセットされていなければスキップ
            If impDataList.Length = 1 AndAlso String.IsNullOrEmpty(impDataList(0).customeritemNo) Then Return

            Dim dataCount As Integer = impDataList.Length
            Dim nowTime As DateTime = DateTime.Now


            ' -------------------------------------------------------------------------
            ' 配列バインド用のデータ格納領域を準備
            ' -------------------------------------------------------------------------
            Dim arrNowTime(dataCount - 1) As DateTime
            Dim arrCustomerCode(dataCount - 1) As String
            Dim arrPublicationDate(dataCount - 1) As DateTime
            Dim arrPublicationTime(dataCount - 1) As Object
            Dim arrCustomerItemNo(dataCount - 1) As String
            Dim arrCustomerItemNoConv(dataCount - 1) As String
            Dim arrItemNo(dataCount - 1) As String

            Dim arrImpFileStageId(dataCount - 1) As Long
            Dim arrHinmokuGyoNo(dataCount - 1) As Object
            Dim arrOrderGyoNo(dataCount - 1) As Object
            Dim arrSiyosha(dataCount - 1) As String
            Dim arrStatus(dataCount - 1) As String
            Dim arrNonyuplat(dataCount - 1) As String
            Dim arrYokisyuuyousuu(dataCount - 1) As Object
            Dim arrYokibangou(dataCount - 1) As String
            Dim arrOrdersikibetuNo(dataCount - 1) As String
            Dim arrNonyusijibi(dataCount - 1) As String
            Dim arrNonyujikan(dataCount - 1) As String
            Dim arrNonyusijisu(dataCount - 1) As Object
            Dim arrCardkubun(dataCount - 1) As String
            Dim arrNaijikubun(dataCount - 1) As String
            Dim arrIcdenpyoNo(dataCount - 1) As String
            Dim arrNohinshoNo(dataCount - 1) As String

            Dim arrImpRunId(dataCount - 1) As Integer
            Dim arrActiveFlag(dataCount - 1) As String
            Dim arrCreatedUserId(dataCount - 1) As String
            Dim arrCreatedPgId(dataCount - 1) As String


            ' NETのデータをOracleバインド用の配列に詰め替える
            For i As Integer = 0 To dataCount - 1
                Dim pubDate As DateTime = Date.ParseExact(impDataList(i).hakkobi, "yyyyMMdd", Nothing)
                Dim custCode As String = SafeVarchar(impDataList(i).customercode, 25)

                ' 共通パラメータ
                arrNowTime(i) = nowTime
                arrCustomerCode(i) = custCode
                arrPublicationDate(i) = pubDate
                arrPublicationTime(i) = impDataList(i).hakkojikan
                arrCustomerItemNo(i) = impDataList(i).customeritemNo

                ' INSERT専用パラメータ
                arrImpFileStageId(i) = impFileStageId
                arrHinmokuGyoNo(i) = impDataList(i).hinmokugyoNo
                arrOrderGyoNo(i) = impDataList(i).ordergyoNo
                arrSiyosha(i) = impDataList(i).siyosha
                arrStatus(i) = impDataList(i).status
                arrNonyuplat(i) = impDataList(i).nonyuplat
                arrYokisyuuyousuu(i) = If(String.IsNullOrEmpty(impDataList(i).yokisyuuyousuu), DBNull.Value, Convert.ToInt32(impDataList(i).yokisyuuyousuu))
                arrYokibangou(i) = impDataList(i).yokibangou
                arrOrdersikibetuNo(i) = impDataList(i).ordersikibetuNo
                arrNonyusijibi(i) = impDataList(i).nonyusijibi
                arrNonyujikan(i) = impDataList(i).nonyujikan
                arrNonyusijisu(i) = If(String.IsNullOrEmpty(impDataList(i).nonyusijisu), DBNull.Value, Convert.ToInt32(impDataList(i).nonyusijisu))
                arrCardkubun(i) = impDataList(i).cardkubun
                arrNaijikubun(i) = impDataList(i).naijikubun
                arrIcdenpyoNo(i) = impDataList(i).icdenpyoNo
                arrNohinshoNo(i) = impDataList(i).nohinshoNo

                arrCustomerItemNoConv(i) = impDataList(i).customeritemNoConv
                arrItemNo(i) = impDataList(i).itemNo

                arrImpRunId(i) = newId
                arrActiveFlag(i) = "Y"
                arrCreatedUserId(i) = SafeVarchar(UserId, 9)
                arrCreatedPgId(i) = SafeVarchar(pgId, 150)
            Next



            '前回の取込データを一旦すべて無効化する(active_flag = 'N')
            Dim updateSql As String = "
                    UPDATE yamaha_imp_orders
                    SET active_flag = 'N'
                    WHERE active_flag = 'Y'
                        AND created_at < :p_now_time
                        AND customer_code = :p_customer_code
                        AND publication_date = :p_publication_date
                        AND publication_time = :p_publication_time
                        AND customer_item_no = :p_customer_item_no"

            Using updCmd As New OracleCommand(updateSql, tran.Connection)
                updCmd.BindByName = True
                updCmd.CommandType = CommandType.Text
                updCmd.ArrayBindCount = dataCount ' 配列バインドの件数を指定

                updCmd.Parameters.Add("p_now_time", OracleDbType.Date, arrNowTime, ParameterDirection.Input)
                updCmd.Parameters.Add("p_customer_code", OracleDbType.Varchar2, arrCustomerCode, ParameterDirection.Input)
                updCmd.Parameters.Add("p_publication_date", OracleDbType.Date, arrPublicationDate, ParameterDirection.Input)
                updCmd.Parameters.Add("p_publication_time", OracleDbType.Int32, arrPublicationTime, ParameterDirection.Input)
                updCmd.Parameters.Add("p_customer_item_no", OracleDbType.Varchar2, arrCustomerItemNo, ParameterDirection.Input)

                updCmd.ExecuteNonQuery()

            End Using

            Dim sql As String = "
                        INSERT INTO yamaha_imp_orders (
                            imp_file_stage_id, hinmoku_gyo_no, order_gyo_no, customer_code, siyosha, status, customer_item_no, customer_item_no_conv, item_no,
                            nonyuplat, yokisyuuyousuu, yokibangou, ordersikibetu_no, nonyusijibi, nonyujikan,
                            nonyusijisu, cardkubun, naijikubun, icdenpyo_no, nohinsho_no,
                            publication_date, publication_time, imp_run_id, active_flag,
                            created_at, created_user_id, created_pg_id
                        ) VALUES (
                            :p_imp_file_stage_id, :p_hinmoku_gyo_no, :p_order_gyo_no, :p_customer_code, :p_siyosha, :p_status, :p_customer_item_no, :p_customer_item_no_conv, :p_item_no,
                            :p_nonyuplat, :p_yokisyuuyousuu, :p_yokibangou, :p_ordersikibetu_no, :p_nonyusijibi, :p_nonyujikan,
                            :p_nonyusijisu, :p_cardkubun, :p_naijikubun, :p_icdenpyo_no, :p_nohinsho_no,
                            :p_publication_date, :p_publication_time, :p_imp_run_id, :p_active_flag,
                            :p_created_at, :p_created_user_id, :p_created_pg_id
                        )"

            Using cmd As New OracleCommand(sql, tran.Connection)
                'cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.ArrayBindCount = dataCount ' 配列バインドの件数を指定

                cmd.Parameters.Add("p_imp_file_stage_id", OracleDbType.Int64, arrImpFileStageId, ParameterDirection.Input)
                cmd.Parameters.Add("p_hinmoku_gyo_no", OracleDbType.Int32, arrHinmokuGyoNo, ParameterDirection.Input)
                cmd.Parameters.Add("p_order_gyo_no", OracleDbType.Int32, arrOrderGyoNo, ParameterDirection.Input)
                cmd.Parameters.Add("p_customer_code", OracleDbType.Varchar2, arrCustomerCode, ParameterDirection.Input)
                cmd.Parameters.Add("p_siyosha", OracleDbType.Varchar2, arrSiyosha, ParameterDirection.Input)
                cmd.Parameters.Add("p_status", OracleDbType.Varchar2, arrStatus, ParameterDirection.Input)
                cmd.Parameters.Add("p_customer_item_no", OracleDbType.Varchar2, arrCustomerItemNo, ParameterDirection.Input)
                cmd.Parameters.Add("p_customer_item_no_conv", OracleDbType.Varchar2, arrCustomerItemNoConv, ParameterDirection.Input)
                cmd.Parameters.Add("p_item_no", OracleDbType.Varchar2, arrItemNo, ParameterDirection.Input)
                cmd.Parameters.Add("p_nonyuplat", OracleDbType.Varchar2, arrNonyuplat, ParameterDirection.Input)
                cmd.Parameters.Add("p_yokisyuuyousuu", OracleDbType.Int32, arrYokisyuuyousuu, ParameterDirection.Input)
                cmd.Parameters.Add("p_yokibangou", OracleDbType.Varchar2, arrYokibangou, ParameterDirection.Input)
                cmd.Parameters.Add("p_ordersikibetu_no", OracleDbType.Varchar2, arrOrdersikibetuNo, ParameterDirection.Input)
                cmd.Parameters.Add("p_nonyusijibi", OracleDbType.Varchar2, arrNonyusijibi, ParameterDirection.Input)
                cmd.Parameters.Add("p_nonyujikan", OracleDbType.Varchar2, arrNonyujikan, ParameterDirection.Input)
                cmd.Parameters.Add("p_nonyusijisu", OracleDbType.Int32, arrNonyusijisu, ParameterDirection.Input)
                cmd.Parameters.Add("p_cardkubun", OracleDbType.Varchar2, arrCardkubun, ParameterDirection.Input)
                cmd.Parameters.Add("p_naijikubun", OracleDbType.Varchar2, arrNaijikubun, ParameterDirection.Input)
                cmd.Parameters.Add("p_icdenpyo_no", OracleDbType.Varchar2, arrIcdenpyoNo, ParameterDirection.Input)
                cmd.Parameters.Add("p_nohinsho_no", OracleDbType.Varchar2, arrNohinshoNo, ParameterDirection.Input)

                cmd.Parameters.Add("p_publication_date", OracleDbType.Date, arrPublicationDate, ParameterDirection.Input)
                cmd.Parameters.Add("p_publication_time", OracleDbType.Int32, arrPublicationTime, ParameterDirection.Input)

                cmd.Parameters.Add("p_imp_run_id", OracleDbType.Long, arrImpRunId, ParameterDirection.Input)
                cmd.Parameters.Add("p_active_flag", OracleDbType.Char, arrActiveFlag, ParameterDirection.Input)
                cmd.Parameters.Add("p_created_at", OracleDbType.Date, arrNowTime, ParameterDirection.Input)
                cmd.Parameters.Add("p_created_user_id", OracleDbType.Varchar2, arrCreatedUserId, ParameterDirection.Input)
                cmd.Parameters.Add("p_created_pg_id", OracleDbType.Varchar2, arrCreatedPgId, ParameterDirection.Input)



                Dim paramErrorRows As OracleParameter = cmd.Parameters.Add("p_err_rows", OracleDbType.Int32)
                paramErrorRows.Status = OracleParameterStatus.Success

                Try

                    cmd.ExecuteNonQuery()

                Catch ex As OracleException
                    ' ★ 配列バインドエラーの詳細をキャッチします
                    Dim errorLog As New System.Text.StringBuilder()
                    errorLog.AppendLine($"【Oracle配列バインドエラー】コード: {ex.Number} - {ex.Message}")

                    For Each err As OracleError In ex.Errors
                        ' 何件目（インデックス）でエラーが起きたかを出力
                        errorLog.AppendLine($"発生インデックス (0始まり): {err.ArrayBindIndex} 件目（実データ12件目など）")
                        errorLog.AppendLine($"エラー詳細: {err.Message}")

                        ' エラーが起きた実際のデータの中身を特定
                        If err.ArrayBindIndex >= 0 AndAlso err.ArrayBindIndex < impDataList.Count Then
                            Dim targetData = impDataList(err.ArrayBindIndex)
                            errorLog.AppendLine($"対象 customer_code: {targetData.customercode}")
                            errorLog.AppendLine($"対象 customer_item_no: {targetData.customeritemNo}")
                        End If
                    Next

                    ' ログ出力（コンソルやデバッグウィンドウ、ログファイル等に合わせて変更してください）
                    Console.WriteLine(errorLog.ToString())
                    System.Diagnostics.Debug.WriteLine(errorLog.ToString())

                    ' 外側でコミットされないよう、例外を再スローして上位に知らせる
                    Throw

                End Try

            End Using



        End Sub

        ' Yamaha robotex 内示受注ファイル読み込み 変換
        Public Enum YamahaRobotexType
            Unknown = -1                    ' ファイルタイプエラー
            UnofficialNotice = 0            ' 内示ファイル
            Confirmed = 1                   ' 確定受注ファイル
            ASTIInternalNotification = 2    ' ASTI追加内示ファイル  
            ASTIInternalNotification2 = 3   ' ASTI追加内示ファイル Excel形式 
        End Enum
        ''' <summary>
        ''' Yamaha robotex 受注ファイル を読み ASTI追加内示形式のデータ構成に変換する
        ''' 
        ''' 内示の場合 横並びのCSVデータテーブルを、4列の縦並びデータテーブルに展開・変換します。
        ''' </summary>
        ''' <param name="filename">Yamaha robotex 内示受注データファイル</param>
        ''' <returns>部品番号、部品名称、日付、需要数 の4列で構成された新しいDataTable</returns>
        Public Shared Function YamahaRobotexCreateNewDataSetFromCsv(filename As String, type As YamahaRobotexType) As DataTable

            ' CSVをDataTableに変換
            Dim dt = ConvertCsvToDataTable(filename)

            '' 0. 新しいDataTableの構造（列）を作成 長期内示か判断するフラグを追加 (変換後データ)
            '' 内示 および 確定 データを ASTI 追加内示形式の データ構成に並び替える
            Dim astiN As New DataTable()
            astiN.Columns.Add("取引先コード", GetType(String))
            astiN.Columns.Add("客先発注No", GetType(String))
            astiN.Columns.Add("受注日", GetType(String))            ' "20250701" 等の形式
            astiN.Columns.Add("希望納期", GetType(String))          ' "20250701" 等の形式
            astiN.Columns.Add("客先品目No", GetType(String))
            astiN.Columns.Add("需要数", GetType(String))
            astiN.Columns.Add("通貨コード", GetType(String))
            astiN.Columns.Add("製品コード", GetType(String))
            astiN.Columns.Add("納入先コード", GetType(String))
            astiN.Columns.Add("分割区分", GetType(String))
            astiN.Columns.Add("受注区分", GetType(String))
            astiN.Columns.Add("コメント", GetType(String))
            astiN.Columns.Add("情報区分", GetType(String))
            astiN.Columns.Add("ASTI追加内示フラグ", GetType(String))
            astiN.Columns.Add("ASTI追加内示削除フラグ", GetType(String))

            Select Case type
                Case YamahaRobotexType.UnofficialNotice
                    ' 内示


                    ' 条件に合う行だけを抽出
                    Dim sourceDt = RemoveRowsWithoutThisTime(dt)

                    ' 1. 固定の列名を定義 (元データ)
                    Dim fixedColumns As New HashSet(Of String) From {"部品番号", "部品名称", "Column1", "日付"}

                    ' 2. 元のDataTableの列名から、年月ヘッダー（可変）だけを自動抽出 してヘッダー項目に追加
                    '    長期内示 の日付は 可変長
                    Dim dateHeaders As New List(Of String)()
                    For Each col As DataColumn In sourceDt.Columns
                        If Not fixedColumns.Contains(col.ColumnName) Then
                            dateHeaders.Add(col.ColumnName)
                        End If
                    Next
                    ' 3. 新しいDataTableの構造（列）を作成
                    Dim fileDt As New DataTable()
                    fileDt.Columns.Add("部品番号", GetType(String))
                    fileDt.Columns.Add("部品名称", GetType(String))
                    fileDt.Columns.Add("日付", GetType(String))      ' "20250701" 等の形式
                    fileDt.Columns.Add("需要数", GetType(String))
                    fileDt.Columns.Add("長期内示", GetType(String))

                    ' 3. 元のデータが空の場合は、空の構造だけを返す
                    If sourceDt.Rows.Count = 0 Then
                        Return astiN
                    End If

                    ' 内示ファイルの場合の処理
                    ' 4. LINQの SelectMany を使って動的な年月列の数だけ行を展開
                    Dim newRows = sourceDt.AsEnumerable().SelectMany(
                    Function(row)
                        ' Select の引数に index を追加して、何番目の日付（数量）かを判定
                        Return dateHeaders.Select(
                            Function(header, index)
                                Dim newRow As DataRow = fileDt.NewRow()
                                newRow("部品番号") = row("部品番号")
                                newRow("部品名称") = row("部品名称")

                                ' 取得したヘッダー名（可変）に "01" を付加
                                newRow("日付") = header & "01"

                                ' 需要数の安全な数値化
                                Dim qty As String = 0
                                If row(header) IsNot DBNull.Value Then
                                    'Integer.TryParse(row(header).ToString(), qty)
                                    qty = row(header).ToString()
                                End If
                                newRow("需要数") = qty

                                ' 数量の順番に応じて長期内示フラグを設定
                                ' indexは0から始まるので、0〜3（1〜4番目）は "N"、4〜7（5番目以降）は "Y"
                                If index < 4 Then
                                    newRow("長期内示") = "N"
                                Else
                                    newRow("長期内示") = "Y"
                                End If

                                Return newRow
                            End Function)
                    End Function)

                    ' 5. 展開した行データを新しいDataTableに追加
                    Dim cnt = newRows.Count
                    For Each row As DataRow In newRows
                        Dim astiRowDt As DataRow = astiN.NewRow()
                        astiRowDt("客先品目No") = row("部品番号")
                        astiRowDt("コメント") = "" 'row("部品名称")
                        astiRowDt("需要数") = row("需要数")
                        astiRowDt("希望納期") = row("日付")
                        astiRowDt("ASTI追加内示フラグ") = "N"
                        astiRowDt("ASTI追加内示削除フラグ") = "N"
                        'astiRowDt("取引先コード") = "5977"

                        ' 2026/11/25 行がずれるため
                        astiN.Rows.Add(astiRowDt)
                        '' 2026/10/30
                        '' 需要数 0 の場合は追加しない
                        'If (astiRowDt("需要数") <> 0) Then
                        '    astiN.Rows.Add(astiRowDt)
                        'End If

                    Next
                    'Dim cnt2 = newDt.Rows.Count

                Case YamahaRobotexType.Confirmed
                    ' 確定

                    ' 確定受注ファイルの場合の処理
                    Dim sourceDt = dt

                    ' 3. 新しいDataTableの構造（列）を作成
                    Dim fileDt As New DataTable()
                    fileDt.Columns.Add("部品番号", GetType(String))
                    fileDt.Columns.Add("部品名称", GetType(String))
                    fileDt.Columns.Add("納入指示日", GetType(String))
                    fileDt.Columns.Add("納入指示数", GetType(String))
                    fileDt.Columns.Add("オーダーＮｏ", GetType(String))
                    fileDt.Columns.Add("納入場所", GetType(String))
                    fileDt.Columns.Add("支給先", GetType(String))
                    fileDt.Columns.Add("カード発行日", GetType(String))
                    fileDt.Columns.Add("発注理由", GetType(String))
                    fileDt.Columns.Add("特注管理No", GetType(String))

                    Dim newRows = sourceDt.AsEnumerable().Select(
                    Function(row)
                        Dim newRow As DataRow = fileDt.NewRow()
                        newRow("部品番号") = row("部品番号")
                        newRow("部品名称") = row("部品名称")
                        Dim dd As Date
                        Date.TryParse(row("納入指示日").ToString(), dd)
                        newRow("納入指示日") = dd.ToString("yyyyMMdd")
                        Dim qty As String = ""
                        'Integer.TryParse(row("納入指示数").ToString(), qty)
                        If row("納入指示数") IsNot DBNull.Value Then
                            qty = row("納入指示数").ToString()
                        End If
                        newRow("納入指示数") = qty
                        newRow("オーダーＮｏ") = row("オーダーＮｏ")

                        '5.納入場所
                        '6.支給先
                        '7.カード発行日
                        '8.発注理由
                        '9.特注管理No
                        Return newRow
                    End Function)
                    ' 5. 展開した行データを新しいDataTableに追加
                    Dim cnt = newRows.Count
                    For Each row As DataRow In newRows
                        Dim astiRowDt As DataRow = astiN.NewRow()
                        astiRowDt("客先品目No") = row("部品番号")
                        astiRowDt("コメント") = "" 'row("部品名称")
                        astiRowDt("希望納期") = row("納入指示日")
                        astiRowDt("需要数") = row("納入指示数")
                        astiRowDt("客先発注No") = row("オーダーＮｏ")
                        astiRowDt("ASTI追加内示フラグ") = "N"
                        astiRowDt("ASTI追加内示削除フラグ") = "N"
                        'Dim qty As String = ""
                        'If row("需要数（需要単位ベース）") IsNot DBNull.Value Then
                        '    qty = row("需要数（需要単位ベース）").ToString()
                        'End If
                        'astiRowDt("需要数") = qty

                        'astiRowDt("取引先コード") = "5977"
                        astiN.Rows.Add(astiRowDt)
                    Next

                Case YamahaRobotexType.ASTIInternalNotification
                    ' 追加内示

                    If dt.Columns.Contains("希望納期（納入予定日)") Then
                        ' 2. 存在する場合、列名を変更
                        dt.Columns("希望納期（納入予定日)").ColumnName = "希望納期"
                    End If
                    If dt.Columns.Contains("需要数（需要単位ベース）") Then
                        ' 2. 存在する場合、列名を変更
                        dt.Columns("需要数（需要単位ベース）").ColumnName = "需要数"
                    End If

                    '受注日、希望納期
                    For Each row As DataRow In dt.Rows
                        Dim result As DateTime
                        Dim formats As String() = {"yyyy/M/d", "yyyyMd", "yyyy/M/d h:m:s"}

                        Dim ddate = row("受注日")
                        If (Date.TryParseExact(ddate, formats, CultureInfo.InvariantCulture, DateTimeStyles.None, result)) Then
                            row("受注日") = result.ToString("yyyyMMdd")
                        Else
                            row("受注日") = CDate("1900/01/01").ToString("yyyyMMdd")
                        End If

                        ddate = row("希望納期")
                        If (Date.TryParseExact(ddate, formats, CultureInfo.InvariantCulture, DateTimeStyles.None, result)) Then
                            row("希望納期") = result.ToString("yyyyMMdd")
                        Else
                            row("希望納期") = CDate("1900/01/01").ToString("yyyyMMdd")
                        End If
                    Next

                    ' ASTI追加内示ファイルの場合の処理 (File 読み込み DataTable(ASTI追加内示形式)をそのまま返す)
                    astiN = dt
                Case YamahaRobotexType.ASTIInternalNotification2
                    'astiN = OrderProductionPlanExcelFile.OrderExcelAstiFileYamaharobotex(filename)

                Case Else
                    Throw New ArgumentException("不明な YamahaRobotex File 形式 です。", NameOf(type))
            End Select

            ' 6. 変換後のDataTableを返す
            Return astiN
        End Function

    End Class

End Namespace
