Imports System.Formats.Asn1
Imports System.IO
Imports DocumentFormat.OpenXml.VariantTypes
Imports OMS.Common
Imports OMS.Data
Imports OMS.Web.Pages.Masters.File
Imports Oracle.ManagedDataAccess.Client

Namespace Pages.Orders
    Public Class OrderExport
        Inherits System.Web.UI.Page

#Region "ページ ライフサイクル"
        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            If Not IsPostBack Then
                ' Web.config の設定を確認してテスト環境ラベルを表示
                Dim isTestEnv As String = ConfigurationManager.AppSettings("IsTestEnvironment")
                If String.Equals(isTestEnv, "true", StringComparison.OrdinalIgnoreCase) Then
                    lblTestEnv.Visible = True
                End If
                ' ユーザー名表示
                PageHelpers.SetUserName(Me, lblUser)

                ' 検索候補を初期化
                LoadSearchConditionLists()

                ' データバインド
                'gvSelectCustomers_Init()
                ' 初期表示（一覧）
                BindSelectCustomersGrid()
            End If
        End Sub
#End Region

#Region "検索候補：リスト初期化"
        Private Sub LoadSearchConditionLists()
            Dim loginUserId As String = PageHelpers.GetUserId(Me)
            Dim repo As New CustomerRepository(Utils.GetConnectionString())

            Dim customerCodeList As List(Of String) = repo.GetCustomerCodes(loginUserId)
            Dim profitCenterList As List(Of String) = repo.GetProfitCenters(loginUserId)
            Dim customerUnitNameList As List(Of String) = repo.GetCustomerUnitNames(loginUserId)

            lstSearchCustomerCode.InnerHtml = BuildOptions(customerCodeList)
            lstSearchProfitCenter.InnerHtml = BuildOptions(profitCenterList)
            lstSearchCustomerUnitName.InnerHtml = BuildOptions(customerUnitNameList)
        End Sub
#End Region

#Region "ナビゲーション / 検索ボタン"
        ' 受注メニューボタン
        Protected Sub btnOrderMenu_Click(sender As Object, e As EventArgs)
            Response.Redirect("OrderMenu.aspx")
        End Sub

        ' 検索ボタン
        Protected Sub btnSearchGv_Click(sender As Object, e As EventArgs)
            Dim customerCode As String = NullIfWhite(txtSearchCustomerCode.Value)
            Dim customerName As String = NullIfWhite(txtSearchCustomerName.Value)
            Dim profitCenter As String = NullIfWhite(txtSearchProfitCenter.Value)
            Dim customerUnitName As String = NullIfWhite(txtSearchCustomerUnitName.Value)
            'gvSelectCustomers_Init(customerCode, customerName, profitCenter, customerUnitName)
            BindSelectCustomersGrid(customerCode, customerName, profitCenter, customerUnitName)
        End Sub

        ' クリアボタン
        Protected Sub btnDefaultGv_Click(sender As Object, e As EventArgs)
            txtSearchCustomerCode.Value = ""
            txtSearchCustomerName.Value = ""
            txtSearchProfitCenter.Value = ""
            txtSearchCustomerUnitName.Value = ""
            'gvSelectCustomers_Init()
            BindSelectCustomersGrid()
        End Sub
#End Region

#Region "GridView バインド / イベント"
        '' GridViewデータバインド
        'Private Sub gvSelectCustomers_Init(
        '    Optional ByVal customerCode As String = Nothing,
        '    Optional ByVal customerName As String = Nothing,
        '    Optional ByVal profitCenter As String = Nothing,
        '    Optional ByVal customerUnitName As String = Nothing
        ')
        '    Dim repo As New CustomerRepository(Utils.GetConnectionString())
        '    Dim dt As DataTable = repo.GetCustomerList(
        '                                customerCode:=customerCode,
        '                                customerName:=customerName,
        '                                profitCenter:=profitCenter,
        '                                customerUnitName:=customerUnitName,
        '                                prodMgmtUserId:=PageHelpers.GetUserId(Me))
        '    gvSelectCustomers.DataSource = dt
        '    gvSelectCustomers.DataBind()
        'End Sub
        Private Sub BindSelectCustomersGrid(
            Optional ByVal customerCode As String = Nothing,
            Optional ByVal customerName As String = Nothing,
            Optional ByVal profitCenter As String = Nothing,
            Optional ByVal customerUnitName As String = Nothing
        )
            Dim repo As New CustomerRepository(Utils.GetConnectionString())
            Dim dt = repo.GetCustomerList(
                customerCode:=customerCode,
                customerName:=customerName,
                profitCenter:=profitCenter,
                customerUnitName:=customerUnitName,
                prodMgmtUserId:=PageHelpers.GetUserId(Me)
            )

            gvSelectCustomers.DataSource = dt
            gvSelectCustomers.DataBind()
        End Sub

        ' GridViewヘッダーバインド
        Protected Sub gvSelectCustomers_RowDataBound(sender As Object, e As GridViewRowEventArgs) Handles gvSelectCustomers.RowDataBound
            If e.Row.RowType = DataControlRowType.DataRow Then
                Dim chk As CheckBox = TryCast(e.Row.FindControl("chkOrderExport"), CheckBox)
                If chk IsNot Nothing Then
                    ' 個別のチェック操作時にヘッダー状態を更新
                    chk.InputAttributes("onclick") =
                        $"OMS.Grid.updateHeader('{gvSelectCustomers.ClientID}', 'chkOrderExportAll', 'chkOrderExport');"
                End If
            End If
        End Sub
#End Region

#Region "CSV出力 / エラー出力"
        ' CSV出力ボタン
        Protected Sub btnOrderExport_Click(sender As Object, e As EventArgs)
            lblResult.Text = ""
            lblError.Text = ""
            'lblError.Text = "開発未着手"
            Dim FileDate = DateTime.Now
            'Dim count = 0
            'Dim valid = 0
            Dim unofficialNotice = 0
            Dim confirmed = 0
            Dim pastErrorCnt = 0
            Dim sippingStatusErrorCnt = 0
            Dim errors As New List(Of String)()
            Dim loginUserId As String = PageHelpers.GetUserId(Me)

            ' 値取得
            Dim ProcessingStartDate As Date = DateTime.Now

            ' Oracle connection/Transaction
            Dim conn As New OracleConnection(Utils.GetConnectionString())
            conn.Open()
            Dim tran As OracleTransaction = conn.BeginTransaction()
            ' Table class access 
            ' 受注
            Dim repo As New OrderRepository(Utils.GetConnectionString())
            ' 受注ワーク
            Dim reps As New OrderStageRepository(Utils.GetConnectionString())
            ' 受注履歴
            Dim reph = New OrderHistoryRepository(Utils.GetConnectionString())
            ' 生産計画条件
            Dim prodp = New ProdPlanRuleRepository(Utils.GetConnectionString())
            ' Customer Setting mst
            Dim repm = New CustomerRepository(Utils.GetConnectionString())
            ' 分割条件
            Dim splitp = New SplitCaseRepository(Utils.GetConnectionString())
            ' 処理対象となる CustomerSettingId リスト
            Dim idList As New List(Of Long)

            Dim fileList As List(Of String) = New List(Of String)()
            Dim strPath = Server.MapPath("~/App_Data/Files/")
            Dim FileOutKeyList = New List(Of (CustomerCode As String, ProfitCenter As String, CustomerSettingId As String, CustomerUnitName As String))
            Dim order_date As Date
            'Dim count As (unofficialNotice As Integer, confirmed As Integer, rerr As Integer) = (0, 0, 0)
            Try
                '値取得
                '[処理開始日時]を取得する。

                'DELETE
                '(生産計画ワーク)
                ' ①	STATUS（ステータス） = 'POST_PLAN_DUE_SET' 	
                errors.Add(reps.Delete(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, status:="POST_PLAN_DUE_SET"))
                errors.Add(reps.Delete(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, status:="EXPORTED"))
                If (CheckError(errors)) Then
                    ' エラー
                End If
                '#If DEBUG Then
                '                ' #### DEBUG
                '                tran.Commit()
                '                tran = conn.BeginTransaction()
                '                ' #### DEBUG
                '#End If
                ' 処理対象 がチェックされている行
                For Each row In gvSelectCustomers.Rows

                    Dim chk = TryCast(row.FindControl("chkOrderExport"), WebControls.CheckBox)

                    If chk IsNot Nothing Then
                        ' チェックがある時
                        If chk.Checked Then

                            Dim idx As Integer = row.RowIndex
                            Dim keys = gvSelectCustomers.DataKeys(idx)

                            ' 取引先設定ID 取得＆安全化
                            'Dim profitCenter As String = gvSelectCustomers

                            Dim customerSettingId As Long
                            Dim csidObj = keys("CustomerSettingId")
                            If csidObj Is Nothing OrElse Not Long.TryParse(csidObj.ToString(), customerSettingId) Then
                                errors.Add($"Row {idx}：CustomerSettingIdが不正")
                                Continue For
                            End If
                            csidObj = keys("CustomerCode")
                            Dim customerCode As String = csidObj.ToString()
                            csidObj = keys("ProfitCenter")
                            Dim profitCenter As String = csidObj.ToString()
                            csidObj = keys("CustomerUnitId")
                            Dim customerUnitId As String = csidObj.ToString()
                            'csidObj = keys("CustomerUnitName")
                            'Dim customerUnitName As String = csidObj.ToString()
                            Dim customerUnitName = repm.GetCustomerUnitName(conn, tran, Long.Parse(customerSettingId))
                            Dim updatedAt = DateTime.Now
                            ' Customer Setting ID リストに追加
                            idList.Add(customerSettingId)

                            ' 2026/11/18
                            Dim FileOutKey As (CustomerCode As String, ProfitCenter As String, CustomerSettingId As String, CustomerUnitName As String)
                            FileOutKey.CustomerCode = customerCode
                            FileOutKey.ProfitCenter = profitCenter
                            FileOutKey.CustomerSettingId = customerSettingId
                            FileOutKey.CustomerUnitName = customerUnitName                         ' 工場名 
                            FileOutKeyList.Add(FileOutKey)

                            ' 生産計画ワーク追加
                            'PROD_PLAN（生産計画テーブル）から以下全ての条件を満たすレコードをPROD_PLAN_STAGE（生産計画ワークテーブル）へ追加する。	
                            '①	CUSTOMER_SETTING_ID = 処理中のCUSTOMER_SETTING_ID（取引先設定ID） 
                            '②	STATUS（ステータス） = 'POST_PLAN_DUE_SET'
                            '③	ACTIVE_FLAG（有効フラグ）= 'Y'
                            Dim orderStageRowsOrg = repo.ToClass(repo.GetOrders(conn, tran, OrderRepository.OrdersTable.ProductPlan, status:="POST_PLAN_DUE_SET", activeFlag:="Y", customerSettingId:=customerSettingId))
                            '-----------------------------
                            ' INSERT 生産計画ワークテーブル
                            '-----------------------------
                            errors.Add(reps.InsertRange(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, orderStageRowsOrg))
                            If (CheckError(errors)) Then
                                ' エラー DB更新無効
                                DBError(tran)
                                Continue For
                            End If
                            '#If DEBUG Then
                            '                            ' #### DEBUG
                            '                            tran.Commit()
                            '                            tran = conn.BeginTransaction()
                            '                            ' #### DEBUG
                            '#End If
                            '以下項目をキーとしてPROD_PLAN_HISTORY（生産計画履歴）とPROD_PLAN_STAGE（生産計画ワークテーブル）を比較し、
                            '該当するPROD_PLAN_STAGEのレコードを更新する。

                            '-----------------------------
                            ' 出荷状況チェック 
                            '-----------------------------
#If False Then
                            ' SQL の場合
                            'customerOrderNo
                            'itemNo
                            errors.Add(reps.ShippingStatusCheck(conn, tran, customerSettingId, customerOrderNo, itemNo, ProcessingStartDate, loginUserId))
#Else
                            '[PROD_PLAN_HISTORY]
                            'CUSTOMER_SETTING_ID(取引先設定ID)  処理中のCUSTOMER_SETTING_ID
                            'STATUS(ステータス)                 'EXPORTED'
                            'ACTIVE_FLAG(有効フラグ)             'Y'
                            Dim ordersh = reph.GetOrders(conn, tran, OrderHistoryRepository.OrdersTable.ProductPlan, customerSettingId:=customerSettingId, status:="EXPORTED", activeFlag:="Y")
                            '[PROD_PLAN_STAGE]
                            '書式・条件（PROD_PLAN_STAGE）処理中のCUSTOMER_ETTING_ID
                            'STATUS(ステータス)                 'POST_PLAN_DUE_SET'
                            'CTIVE_FLAG(有効フラグ)             'Y'
                            Dim orderss = reps.GetOrders(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, customerSettingId:=customerSettingId, status:="POST_PLAN_DUE_SET", activeFlag:="Y")

                            '一致比較
                            'CUSTOMER_SETTING_ID（取引先設定ID）
                            'CUSTOMER_ORDER_NO(客先発注No)
                            'ITEM_NO（品目No）
                            Dim updatedRows = reps.ToClass((From rowT In orderss.AsEnumerable()
                                                            Join rowH In ordersh.AsEnumerable()
                                                            On rowT.Field(Of Long)("customer_setting_id") Equals rowH.Field(Of Long)("customer_setting_id") And
                                                               rowT.Field(Of String)("customer_order_no") Equals rowH.Field(Of String)("customer_order_no") And
                                                               rowT.Field(Of String)("item_no") Equals rowH.Field(Of String)("item_no")
                                                            Select rowT).
                                                            GroupBy(Function(r) r.Field(Of Long)("stage_id")).
                                                            Select(Function(g) g.First()))
                            'ACTIVE_FLAG(有効フラグ)            'N'
                            'UPDATED_AT(更新日時)              [処理開始日時]
                            'UPDATED_USER_ID(更新ユーザーID)        [ログインユーザーID]
                            'UPDATED_PG_ID(更新プログラムID)      'OrderExport'
                            errors.Add(reps.UpdateByOrderId(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, updatedRows, activeFlag:="N", updatedPgId:="OrderExport", updatedUserId:=loginUserId, updatedAt:=updatedAt))
#End If
                            If (CheckError(errors)) Then
                                ' エラー DB更新無効
                                DBError(tran)
                                Continue For
                            End If
                            '#If DEBUG Then
                            '                            ' #### DEBUG
                            '                            tran.Commit()
                            '                            tran = conn.BeginTransaction()
                            '                            ' #### DEBUG
                            '#End If

                            '-----------------------------
                            ' 過去日チェック 2026/08/06
                            '-----------------------------
                            '[PROD_PLAN_STAGE]
                            '書式・条件（PROD_PLAN_STAGE）処理中のCUSTOMER_SETTING_ID
                            'SHIP_SCHEDULED_DATE(出荷予定日) < ORDER_DATE(受注日)
                            'STATUS(ステータス)                 'POST_PLAN_DUE_SET'
                            'CTIVE_FLAG(有効フラグ)             'Y'

#If CalenderType Then
                            Dim orderso = reps.ToClass(reps.GetOrders(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, customerSettingId:=customerSettingId, status:="POST_PLAN_DUE_SET", activeFlag:="Y",
                            additionalConditions:="AND TRUNC(order_date) <  TRUNC(due_date) OR TRUNC(due_date) <  TRUNC(order_date) OR (TRUNC(ship_schedulr_date) >=  TRUNC(effective_date) AND TRUNC(ship_schedulr_date) <=  TRUNC(effective_date))"))
                            If orderso.Count > 0 Then
                                order_date = orderso(0).DueDate
                            End If
#Else
                            Dim orderso = reps.ToClass(reps.GetOrders(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, customerSettingId:=customerSettingId, status:="POST_PLAN_DUE_SET", activeFlag:="Y", additionalConditions:="AND TRUNC(ship_scheduled_date) <  TRUNC(order_date) "))
#End If
                            'ACTIVE_FLAG(有効フラグ)           'N'
                            'UPDATED_AT(更新日時)              [処理開始日時]
                            'UPDATED_USER_ID(更新ユーザーID)   [ログインユーザーID]
                            'UPDATED_PG_ID(更新プログラムID)   'OrderExport'
                            errors.Add(reps.UpdateByOrderId(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, orderso, activeFlag:="N", updatedPgId:="OrderExport", updatedUserId:=loginUserId, updatedAt:=updatedAt))
                            If (CheckError(errors)) Then
                                ' エラー DB更新無効
                                DBError(tran)
                                Continue For
                            End If
                            '#If DEBUG Then
                            '                            ' #### DEBUG
                            '                            tran.Commit()
                            '                            tran = conn.BeginTransaction()
                            '                            ' #### DEBUG
                            '#End If

                            ' SQL で過去日チェックする場合
                            ' (customerSettingId 考慮無し)
                            'errors.Add(reps.UpdateProdPlanStage(conn, tran, updatedAt, loginUserId))
                            'If (CheckError(errors)) Then
                            '    ' エラー DB更新無効
                            '    DBError(tran)
                            '    Continue For
                            'End If

                            'Dim cnt = repo.ProdPlanCount(conn, tran, OrderRepository.OrdersTable.ProductPlan, loginUserId, customerSettingId)
                            'count = (count.unofficialNotice + cnt.unofficialNotice, count.confirmed + cnt.confirmed, count.rerr + cnt.rerr)
                        End If
                    End If
                Next

                '--------------------------
                'リスト出力
                '--------------------------
                Dim trfilename = ""
                ''出荷状況エラーリスト出力	
                Dim repos = New OrderStraRepository(Utils.GetConnectionString())
#If CalenderType Then
                ' 2026/12/15 出荷状況エラーリスト 条件 希望納期 >= 受注日  
                'Dim orderso = repos.ToClass(reps.GetOrders(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, status:="POST_PLAN_DUE_SET", activeFlag:="N", additionalConditions:=" AND TRUNC(due_date) >=  TRUNC(order_date)  AND order_type > 1 ORDER BY customer_setting_id, customer_item_no, due_date ")
                Dim sysDate as Date = order_date
                Dim errorRows = repos.GetOrderStage(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, status:="POST_PLAN_DUE_SET", activeFlag:="N",
                            additionalConditions:="AND TRUNC(order_date) <=  TRUNC(due_date) OR TRUNC(due_date) <=  TRUNC(sysDate) OR (TRUNC(ship_schedulr_date) >=  TRUNC(effective_date) AND TRUNC(ship_schedulr_date) <=  TRUNC(effective_date)) AND order_type > 1 ORDER BY customer_setting_id, customer_item_no, due_dat")
#Else
                Dim errorRows = repos.GetOrderStage(conn, tran, status:="POST_PLAN_DUE_SET", activeFlag:="N", additionalConditions:=" AND TRUNC(due_date) >=  TRUNC(order_date)  AND order_type > 1 ORDER BY customer_setting_id, customer_item_no, due_date ")
                'Dim errorRows = repos.GetOrderStage(conn, tran, status:="POST_PLAN_DUE_SET", activeFlag:="N", additionalConditions:=" AND TRUNC(ship_scheduled_date) >=  TRUNC(order_date)  AND order_type > 1 ORDER BY customer_setting_id, customer_item_no, due_date ")
#End If
                sippingStatusErrorCnt = errorRows.Rows.Count
                If (errorRows.Rows.Count <> 0) Then
                    errors.Add(OrderProductionPlanExcelFile.ShippingStatusErrorExcelOut(strPath, FileDate, repos.ToClass(errorRows)))
                    If (CheckError(errors)) Then
                        ' エラー
                        DBError(tran)
                    End If
                    trfilename = OrderProductionPlanExcelFile.GetErrorListExcelFilename(strPath, FileDate)
                    fileList.Add(trfilename)
                End If
                '過去日エラーリスト出力
#If CalenderType Then
                ' 2026/12/15 有効 条件 希望納期 < 受注日  
                sysDate = order_date
                Dim pastErrorRows = repos.GetOrderStage(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, status:="POST_PLAN_DUE_SET", activeFlag:="N",
                            additionalConditions:="AND TRUNC(order_date) >  TRUNC(due_date) AND TRUNC(due_date) >  TRUNC(sysDate) AND (TRUNC(ship_schedulr_date) <  TRUNC(effective_date) AND TRUNC(ship_schedulr_date) >  TRUNC(effective_date)) AND order_type > 1 ORDER BY customer_setting_id, customer_item_no, due_dat")
#Else
                Dim pastErrorRows = repos.GetOrderStage(conn, tran, status:="POST_PLAN_DUE_SET", activeFlag:="N", additionalConditions:=" AND TRUNC(due_date) <  TRUNC(order_date) ORDER BY customer_setting_id, customer_item_no, due_date ")
                'Dim pastErrorRows = repos.GetOrderStage(conn, tran, status:="POST_PLAN_DUE_SET", activeFlag:="N", additionalConditions:=" AND TRUNC(ship_scheduled_date) <  TRUNC(order_date) ORDER BY customer_setting_id, customer_item_no, due_date ")
#End If
                ' 2026/12/15 有効 条件 希望納期 < 受注日  
                sysDate = order_date
                Dim pastErrorRows = repos.GetOrderStage(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, status:="POST_PLAN_DUE_SET", activeFlag:="N",
                            additionalConditions:="AND TRUNC(order_date) >  TRUNC(due_date) AND TRUNC(due_date) >  TRUNC(sysDate) AND (TRUNC(ship_schedulr_date) <  TRUNC(effective_date) AND TRUNC(ship_schedulr_date) >  TRUNC(effective_date)) AND order_type > 1 ORDER BY customer_setting_id, customer_item_no, due_dat")
#Else
                Dim pastErrorRows = repos.GetOrderStage(conn, tran, status:="POST_PLAN_DUE_SET", activeFlag:="N", additionalConditions:=" AND TRUNC(due_date) <  TRUNC(order_date) ORDER BY customer_setting_id, customer_item_no, due_date ")
                'Dim pastErrorRows = repos.GetOrderStage(conn, tran, status:="POST_PLAN_DUE_SET", activeFlag:="N", additionalConditions:=" AND TRUNC(ship_scheduled_date) <  TRUNC(order_date) ORDER BY customer_setting_id, customer_item_no, due_date ")
#End If
                pastErrorCnt = pastErrorRows.Rows.Count
                If (pastErrorRows.Rows.Count <> 0) Then
                    errors.Add(OrderProductionPlanExcelFile.PastDateErrorExcelOut(strPath, FileDate, repos.ToClass(pastErrorRows)))
                    If (CheckError(errors)) Then
                        ' エラー
                        DBError(tran)
                    End If
                    trfilename = OrderProductionPlanExcelFile.GetPastDateListExcelFilename(strPath, FileDate)
                    fileList.Add(trfilename)
                End If
                ' 処理数を 集計する
                Dim cnt = repo.ProdPlanCount(conn, tran, OrderRepository.OrdersTable.ProductPlan, loginUserId, idList)
                unofficialNotice = cnt.unofficialNotice
                confirmed = cnt.confirmed

                '--------------------
                'CSVファイルへPROD_PLAN_STRA_VIEW（生産計画出力一覧）を書き出し、ブラウザで設定されているダウンロードフォルダへ出力する。
                '--------------------
                Dim formatEx As New List(Of (name As String, format As String)) From {
                                                                                        ("ORDER_DATE", "yyyyMMdd"),
                                                                                        ("DUE_DATE", "yyyyMMdd"),
                                                                                        ("SHIP_SCHEDULED_DATE", "yyyyMMdd"),
                                                                                        ("SHIP_DATE", "yyyyMMdd"),
                                                                                        ("SHIP_PLAN_DATE", "yyyyMMdd"),
                                                                                        ("PRE_DAILY_DELIVERY_DATE", "yyyyMMdd")
                                                                                      }
                ' #### 2026/09/15 (要チェック)
                ' このSQLでは 過去日チェックの条件は考慮されないので、エラーレコードも出力される。
                '
                tran.Commit()
                tran = conn.BeginTransaction()
                '---------------
                'CSV出力(内示)
                ' 2026/11/18 仕様変更
                For Each fok In FileOutKeyList

                    Dim delimiter = DELIMITER_COMMA
                    Dim enclosure = QUOTE_NONE
                    Dim headerYN = "N"
                    Dim lineEnding = NEWLINE_CRLF
                    Dim charset = ENCODING_UTF8_BOM
                    Dim processDate = FileDate

                    'Dim sql = " SELECT * 
                    '        FROM prod_plan_stra_view 
                    '        WHERE demand_status = 'F' "

                    Dim sql = $" SELECT * 
                                FROM prod_plan_stra_view 
                                WHERE demand_status = 'F' 
                                AND CUSTOMER_CODE = {fok.CustomerCode} 
                                AND CUSTOMER_SETTING_ID = {fok.CustomerSettingId} 
                                -- AND = {fok.ProfitCenter} 
                                ORDER BY customer_setting_id, customer_item_no, due_date 
                                "
                    Dim fileBaseName = $"A-R-COEDI-F"
                    ''ExportQueryToCsvResponse2(sql, delimiter, enclosure, headerYN, lineEnding, charset, processDate, fileBaseName:=fileBaseName, formatEx:=formatEx)

                    'Dim fCustomerCode = ""
                    'Dim fProfitCenter = ""
                    'Dim customerUnitName = ""
                    Dim ignList = New List(Of String) From {"CUSTOMER_SETTING_ID"}
                    Dim fCustomerCode = fok.CustomerCode
                    Dim fProfitCenter = fok.ProfitCenter
                    Dim fCustomerUnitName = fok.CustomerUnitName
                    trfilename = repo.GetProdPlanStraViewCsvFilename(strPath, fileBaseName, FileDate, fCustomerCode, fProfitCenter, fCustomerUnitName)

                    Dim rt = repo.ProdPlanStraViewCsvFile(sql, delimiter, enclosure, headerYN, lineEnding, charset, processDate, ignList, filename:=trfilename, formatEx:=formatEx)
                    errors.Add(rt.err)
                    If (rt.cnt = 0) Then
                        If (File.Exists(trfilename)) Then
                            File.Delete(trfilename)
                            unofficialNotice = 0
                        End If
                        'errors.Add($"内示データが存在しないため、CSV出力は行われませんでした。")
                    Else
                        fileList.Add(trfilename)
                    End If

                    'CSV出力(確定/納入指示)
                    'sql = " SELECT * 
                    '            FROM prod_plan_stra_view 
                    '            WHERE  demand_status = 'O' "
                    sql = $" SELECT * 
                                FROM prod_plan_stra_view 
                                WHERE demand_status = 'O' 
                                AND CUSTOMER_CODE = {fok.CustomerCode} 
                                AND CUSTOMER_SETTING_ID = {fok.CustomerSettingId} 
                                -- AND = {fok.ProfitCenter} 
                                ORDER BY customer_setting_id, customer_item_no, due_date 
                                "
                    fileBaseName = "A-R-COEDI-O"

                    ''ExportQueryToCsvResponse2(sql, delimiter, enclosure, headerYN, lineEnding, charset, processDate, fileBaseName:=fileBaseName, formatEx:=formatEx)

                    trfilename = repo.GetProdPlanStraViewCsvFilename(strPath, fileBaseName, FileDate, fCustomerCode, fProfitCenter, fCustomerUnitName)
                    rt = repo.ProdPlanStraViewCsvFile(sql, delimiter, enclosure, headerYN, lineEnding, charset, processDate, ignList, filename:=trfilename, formatEx:=formatEx)
                    errors.Add(rt.err)
                    If (rt.cnt = 0) Then
                        If (File.Exists(trfilename)) Then
                            File.Delete(trfilename)
                            confirmed = 0
                        End If
                        'errors.Add($"内示データが存在しないため、確定/納入指示 出力は行われませんでした。")
                    Else
                        fileList.Add(trfilename)
                    End If
                Next
                '-------------------------------

                ' 最後の Ordere レコード更新用に取得しておく
                Dim rowsu = reps.ToClass(reps.GetOrders(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, status:="POST_PLAN_DUE_SET", activeFlag:="Y"))

                ' UPDATE (生産計画ワーク)prod_plan_stage
                '生産計画ワーク prod_plan_stage CSV出力したレコードを更新する
                errors.Add(reps.ProductionPlanWorkUpdate(conn, tran, ProcessingStartDate, loginUserId))
                If (CheckError(errors)) Then
                    ' エラー
                    DBError(tran)
                    Throw New Exception("生産計画ワークの更新に失敗しました。")
                End If
                '#If DEBUG Then
                '                ' #### DEBUG
                '                tran.Commit()
                '                tran = conn.BeginTransaction()
                '                ' #### DEBUG
                '#End If

                '--------------------------
                ' UPDATE (生産計画) prod_plan
                '--------------------------
                'PROD_PLAN_ID（生産計画ID）をキーとして、PROD_PLAN（生産計画テーブル）をPROD_PLAN_STAGEの値に更新
                errors.Add(repo.ProductionPlanUpdate(conn, tran, ProcessingStartDate, loginUserId))
                If (CheckError(errors)) Then
                    ' エラー
                    DBError(tran)
                    Throw New Exception("生産計画ワークの更新に失敗しました。")
                End If

                '' 2026/12/1 -> update の中に 組み込んだ
                '' ワークエラー/過去日エラー の prod_plan status を EXPORTED にする
                'errors.Add(repo.ProductionPlanUpdateError(conn, tran, ProcessingStartDate, loginUserId))
                'If (CheckError(errors)) Then
                '    ' エラー
                '    DBError(tran)
                '    Throw New Exception("生産計画ワークの更新に失敗しました。")
                'End If

                ' (DB 操作なので ファイル出力前に 処理を移動した)

                ' Pharse-2
                ' PROD_PLAN_STAGE 読み直し
                rowsu = reps.ToClass(reps.GetOrders(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, status:="EXPORTED", activeFlag:="Y"))

                '--------------------------
                ' UPDATE (受注) orders
                '--------------------------
                ' CUSTOMER_ORDER_NO（客先発注No）をキーとして、ORDERS（受注テーブル）をPROD_PLAN_STAGEの値に更新
                For Each customerSettingId In idList
                    Dim trgRow = rowsu.FirstOrDefault(Function(x) x.CustomerSettingId = customerSettingId)
                    If (trgRow IsNot Nothing) Then
                        If (trgRow.OrderType <> 1) Then
                            errors.Add(repo.UpdateOrderStatus(conn, tran, trgRow.UpdatedAt, trgRow.UpdatedUserId, trgRow.UpdatedPgId))
                        End If
                    End If
                Next
                If (CheckError(errors)) Then
                    ' エラー
                    DBError(tran)
                End If

                '--------------------------
                ' UPDATE (受注) ordersStage
                '--------------------------
                Dim repost = New OrderStageRepository(Utils.GetConnectionString())
                ' CUSTOMER_ORDER_NO（客先発注No）をキーとして、ORDERS（受注テーブル）をPROD_PLAN_STAGEの値に更新
                For Each customerSettingId In idList
                    Dim trgRow = rowsu.FirstOrDefault(Function(x) x.CustomerSettingId = customerSettingId)
                    If (trgRow IsNot Nothing) Then
                        If (trgRow.OrderType <> 1) Then
                            errors.Add(repost.UpdateOrderStageStatus(conn, tran, trgRow.UpdatedAt, trgRow.UpdatedUserId, trgRow.UpdatedPgId))
                        End If
                    End If
                Next
                If (CheckError(errors)) Then
                    ' エラー
                    DBError(tran)
                End If

                ' 2026/11/06 仕様変更
                ' 2026/10/01 Orders status を 'EXPORTED'に更新を中止 (再 生産管理実行 のため)
                '--------------------------
                ' UPDATE (受注) orders の status を 'EXPORTED' に更新
                ' 2026/11/27 と orders_stage の status を合わせるため、orders の status を 'EXPORTED' に更新する
                '--------------------------
                For Each customerSettingId In idList
                    Dim trgRow = rowsu.FirstOrDefault(Function(x) x.CustomerSettingId = customerSettingId)
                    If (trgRow IsNot Nothing) Then
                        'errors.Add(repo.Update(conn, tran, OrderRepository.OrdersTable.Orders, kCustomerSettingId:=customerSettingId, kDemandStatus:="F", kStatus:="DUE_SET", kActiveFlag:="Y", updatedAt:=trgRow.UpdatedAt, updatedUserId:=trgRow.UpdatedUserId, updatedPgId:=trgRow.UpdatedPgId))
                        errors.Add(repo.Update(conn, tran, OrderRepository.OrdersTable.Orders, kCustomerSettingId:=customerSettingId, kStatus:="DUE_SET", kActiveFlag:="Y", status:="EXPORTED", updatedAt:=trgRow.UpdatedAt, updatedUserId:=trgRow.UpdatedUserId, updatedPgId:=trgRow.UpdatedPgId))
                        ' 2026/11/27 
                        errors.Add(reps.Update(conn, tran, OrderRepository.OrdersTable.Orders, kCustomerSettingId:=customerSettingId, kStatus:="DUE_SET", kActiveFlag:="Y", status:="EXPORTED", updatedAt:=trgRow.UpdatedAt, updatedUserId:=trgRow.UpdatedUserId, updatedPgId:=trgRow.UpdatedPgId))
                    End If
                Next
                If (CheckError(errors)) Then
                    ' エラー
                    DBError(tran)
                End If

                '#If DEBUG Then
                '                ' #### DEBUG
                '                tran.Commit()
                '                tran = conn.BeginTransaction()
                '                ' #### DEBUG
                '#End If

                If (fileList.Count <> 0) Then
                    ' 作成したファイルの転送 (Zip)
                    '受注ファイル出力_出力日時(yyyyMMddhhmmss).zip
                    Dim orderFilename = repo.GeOrderZipFilename("受注ファイル出力", FileDate)
                    ' 裏画面 Download
                    'Utils.FilesTransfer(Response, Server, fileList, orderFilename)

                    Dim fileListName = Path.Combine(strPath, Utils.GetTempFileName("FileList"))
                    Utils.SaveFileList(fileListName, fileList)
                    Dim url As String = $"DownloadProcess.ashx?file={HttpUtility.UrlEncode(orderFilename)}&list={HttpUtility.UrlEncode(fileListName)}"
                    Dim script As String = $"document.getElementById('downloadFrame').src = '{url}';"
                    ClientScript.RegisterStartupScript(Me.GetType(), "downloadScript", script, True)

                    '完了メッセージ表示
                    'lblResult.Text = "ファイル出力完了しました。"
                End If
            Catch ex As Exception
                Dim m = ex.Message
                errors.Add(ex.Message)
                'lblError.Text = ex.Message
            Finally
                ' 取引先単位で 確定/取り消し が必要なので ループ内で 行う必要がある
                ' Commit/Rollback  Transaction
                If errors.Count = 0 Then
                    tran.Commit()
                Else
                    If (errors.Count > 0) Then
                        lblError.Text = String.Join("<br/>", errors.Select(Function(s) Server.HtmlEncode(s)))
                    End If
                    'tran.Rollback()
                End If
                If (unofficialNotice = 0 And confirmed = 0 And pastErrorCnt = 0) Then
                    lblResult.Text = $"有効なデータが無かったため受注データの出力は行われませんでした。"
                Else
                    lblResult.Text = $"内示{unofficialNotice}件、確定{confirmed}件、出荷状況エラー{sippingStatusErrorCnt}件、過去エラー{pastErrorCnt}件の受注データの出力を行いました。"
                End If
                tran.Dispose()
                conn.Close()
                conn.Dispose()
            End Try

        End Sub
        ''' <summary>
        ''' Error メッセージ以外を削除する エラー数を返す
        ''' </summary>
        ''' <param name="errors"></param>
        ''' <returns>true:error false:non error</returns>
        Private Function CheckError(ByRef errors As List(Of String)) As Boolean

            Dim errorsCheck = New List(Of String)
            errors.ForEach(Sub(x)
                               If x <> "" Then
                                   errorsCheck.Add(x)
                               End If
                           End Sub)
            errors.Clear()
            ' 参照元 更新
            errors = errorsCheck
            Return errors.Count <> 0
        End Function

        ''' <summary>
        ''' DB error
        ''' </summary>
        ''' <param name="tran"></param>
        Private Sub DBError(tran As OracleTransaction)

            tran.Rollback()

        End Sub

        ' エラーリスト出力ボタン
        Protected Sub btnExportErrorList_Click(sender As Object, e As EventArgs)
            lblResult.Text = ""
            lblError.Text = ""
            'lblError.Text = "開発未着手"
            Dim errors As New List(Of String)()

            ' 値取得
            Dim ProcessingStartDate As Date = DateTime.Now

            ' Oracle connection/Transaction
            Dim conn As New OracleConnection(Utils.GetConnectionString())
            conn.Open()
            Dim tran As OracleTransaction = conn.BeginTransaction()
            ' Table class access                            
            ' 受注ワーク
            Dim reps As New OrderStageRepository(Utils.GetConnectionString())
            Dim repo = New OrderRepository(Utils.GetConnectionString())
            Dim errorCount = 0
            Dim pastErrorCnt = 0

            Try
                Dim FileDate = DateTime.Now
                Dim fileList As List(Of String) = New List(Of String)()
                Dim repos = New OrderStraRepository(Utils.GetConnectionString())
                Dim errorRows = repos.GetOrderStage(conn, tran, status:="POST_PLAN_DUE_SET", activeFlag:="N", additionalConditions:=" AND ship_scheduled_date >=  order_date  AND order_type > 1 ")
                Dim trfilename = ""
                Dim strPath = Server.MapPath("~/App_Data/Files/")

                '出荷状況エラーリスト出力	
                errorCount = errorRows.Rows.Count
                If (errorCount <> 0) Then
                    errors.Add(OrderProductionPlanExcelFile.ShippingStatusErrorExcelOut(strPath, FileDate, repos.ToClass(errorRows)))
                    CheckError(errors)
                    trfilename = OrderProductionPlanExcelFile.GetErrorListExcelFilename(strPath, FileDate)
                    fileList.Add(trfilename)
                End If

                '過去日エラーリスト出力
                Dim pastErrorRows = repos.GetOrderStage(conn, tran, status:="POST_PLAN_DUE_SET", activeFlag:="N", additionalConditions:=" AND ship_scheduled_date <  order_date ")
                pastErrorCnt = pastErrorRows.Rows.Count
                If (pastErrorCnt <> 0) Then
                    errors.Add(OrderProductionPlanExcelFile.PastDateErrorExcelOut(strPath, FileDate, repos.ToClass(pastErrorRows)))
                    CheckError(errors)
                    trfilename = OrderProductionPlanExcelFile.GetPastDateListExcelFilename(strPath, FileDate)
                    fileList.Add(trfilename)
                End If

                ' 裏画面 Download
                If (errorCount <> 0 Or pastErrorCnt <> 0) Then
                    Dim fileListName = Path.Combine(strPath, Utils.GetTempFileName("FileList.txt"))
                    Dim orderFilename = repo.GeOrderZipFilename("エラーリスト", ProcessingStartDate)
                    Utils.SaveFileList(fileListName, fileList)
                    Dim url As String = $"DownloadProcess.ashx?file={HttpUtility.UrlEncode(orderFilename)}&list={HttpUtility.UrlEncode(fileListName)}"
                    Dim script As String = $"document.getElementById('downloadFrame').src = '{url}';"
                    ClientScript.RegisterStartupScript(Me.GetType(), "downloadScript", script, True)
                End If
            Catch ex As Exception
                Dim m = ex.Message
                errors.Add(ex.Message)
            Finally
                If (errors.Count > 0) Then
                    lblError.Text = String.Join("<br/>", errors.Select(Function(s) Server.HtmlEncode(s)))
                Else
                    If (errorCount <> 0 Or pastErrorCnt <> 0) Then
                        lblResult.Text = $"出荷状況エラーリストファイルを出力しました。"
                    Else
                        lblResult.Text = $"エラーデータが存在しないため、出荷状況エラーリスト 出力は行われませんでした。"
                    End If
                End If
            End Try

        End Sub
#End Region

    End Class
End Namespace