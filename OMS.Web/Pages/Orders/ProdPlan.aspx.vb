Imports System
Imports System.Data
Imports System.Globalization
Imports System.IO
Imports System.IO.Packaging
Imports System.Linq
Imports System.Runtime.Remoting.Metadata.W3cXsd2001
Imports System.Web.UI
Imports System.Web.UI.WebControls
Imports DocumentFormat.OpenXml.Bibliography
Imports DocumentFormat.OpenXml.Drawing.Diagrams
Imports DocumentFormat.OpenXml.Math
Imports DocumentFormat.OpenXml.Office2010.Excel
Imports DocumentFormat.OpenXml.Office2010.Ink
Imports DocumentFormat.OpenXml.Office2013.Excel
Imports DocumentFormat.OpenXml.Spreadsheet
Imports DocumentFormat.OpenXml.VariantTypes
Imports DocumentFormat.OpenXml.Vml
Imports DocumentFormat.OpenXml.Vml.Wordprocessing
Imports DocumentFormat.OpenXml.Wordprocessing
Imports OMS.Common
Imports OMS.Data
Imports OMS.Web.Pages.Masters
Imports OMS.Web.Pages.Masters.CustomerSetting
Imports OMS.Web.Pages.Masters.File
Imports OMS.Web.Pages.Masters.Folder
Imports Oracle.ManagedDataAccess.Client
Imports CheckBox = System.Web.UI.WebControls.CheckBox

Namespace Pages.Orders
    Public Class ProdPlan
        Inherits System.Web.UI.Page

#Region "ページ ライフサイクル"
        Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
            If Not IsPostBack Then
                ' Web.config の設定を確認してテスト環境ラベルを表示
                Dim isTestEnv As String = ConfigurationManager.AppSettings("IsTestEnvironment")
                If String.Equals(isTestEnv, "true", StringComparison.OrdinalIgnoreCase) Then
                    lblTestEnv.Visible = True
                End If
                ' ユーザー名表示
                PageHelpers.SetUserName(Me, lblUser)

                ' 検索候補を初期化（Utils.BuildOptions で <option> を生成）
                LoadSearchConditionLists()

                ' 初期表示（一覧）
                BindSelectCustomersGrid()

                lblProdPlanContinueMessage.Visible = False
                btnProdPlanOK.Visible = False
                btnProdPlanNO.Visible = False

                ' スズキ Sprit Download 時間
                Dim suzukiLogPath = ConfigurationManager.AppSettings("SuzukiLogFolderRoot")
                Dim sdate = GetSuzukiSpritsDownloadDate()
                If (String.IsNullOrEmpty(sdate)) Then
                    sdate = "--/--/-- --:--:--"
                End If
                SuzukiTimeValue.Text = sdate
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

            lstSearchCustomerCode.InnerHtml = Utils.BuildOptions(customerCodeList)
            lstSearchProfitCenter.InnerHtml = Utils.BuildOptions(profitCenterList)
            lstSearchCustomerUnitName.InnerHtml = Utils.BuildOptions(customerUnitNameList)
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

            BindSelectCustomersGrid(customerCode, customerName, profitCenter, customerUnitName)
        End Sub

        ' クリアボタン
        Protected Sub btnDefaultGv_Click(sender As Object, e As EventArgs)
            txtSearchCustomerCode.Value = ""
            txtSearchCustomerName.Value = ""
            txtSearchProfitCenter.Value = ""
            txtSearchCustomerUnitName.Value = ""

            BindSelectCustomersGrid()
        End Sub
#End Region

#Region "GridView バインド / イベント"
        ' 顧客候補の一覧をバインド
        Private Sub BindSelectCustomersGrid(
            Optional ByVal customerCode As String = Nothing,
            Optional ByVal customerName As String = Nothing,
            Optional ByVal profitCenter As String = Nothing,
            Optional ByVal customerUnitName As String = Nothing
        )
            Dim repo As New CustomerRepository(Utils.GetConnectionString())
            Dim dt As DataTable = repo.GetCustomerList(
                customerCode:=customerCode,
                customerName:=customerName,
                profitCenter:=profitCenter,
                customerUnitName:=customerUnitName,
                prodMgmtUserId:=PageHelpers.GetUserId(Me)
            )

            gvSelectCustomers.DataSource = dt
            gvSelectCustomers.DataBind()
        End Sub

        ' 行データバウンドイベント
        Protected Sub gvSelectCustomers_RowDataBound(sender As Object, e As GridViewRowEventArgs) _
            Handles gvSelectCustomers.RowDataBound

            If e.Row.RowType = DataControlRowType.DataRow Then
                Dim chk As CheckBox = TryCast(e.Row.FindControl("chkProdPlan"), CheckBox)
                If chk IsNot Nothing Then
                    ' 個別のチェック操作時にヘッダー状態を更新
                    chk.InputAttributes("onclick") =
                        $"OMS.Grid.updateHeader('{gvSelectCustomers.ClientID}', 'chkProdPlanAll', 'chkProdPlan');"
                End If
            End If
        End Sub
#End Region

#Region "アクション（生産計画／Excel出力／Excel取込）"

        ' 生産計画ボタン
        Protected Sub btnProdPlan_Click(sender As Object, e As EventArgs) Handles btnProdPlan.Click
            'lblError.Text = "開発未着手"

            lblError.Text = ""
            lblResult.Text = ""
            Dim errors As New List(Of String)()
            Dim valid As Integer = 0
            Dim count As Integer = 0
            Dim loginUserId As String = PageHelpers.GetUserId(Me)

            ' 値取得
            Dim ProcessingStartDate As Date = New Date(DateTime.Now.Year, DateAndTime.Now.Month, DateAndTime.Now.Day)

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
            ' 分割条件
            Dim splitp = New SplitCaseRepository(Utils.GetConnectionString())
            ' 処理対象となる CustomerSettingId リスト
            Dim idList As New List(Of Long)

            Try
                ' 処理対象 がチェックされている行
                For Each row In gvSelectCustomers.Rows

                    Dim chk = TryCast(row.FindControl("chkProdPlan"), CheckBox)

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

                            ' Customer Setting ID リストに追加
                            idList.Add(customerSettingId)

                            '' ++++++++++++++++++++++ DEBUG
                            '' DEBUG Data
                            'customerCode = "7158"
                            'customerSettingId = 24
                            '' ++++++++++++++++++++++ DEBUG

                            ' 生産計画ワーク削除
                            ' ①	CUSTOMER_SETTING_ID = 処理中のCUSTOMER_SETTING_ID（取引先設定ID） 	
                            errors.Add(reps.Delete(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, customerSettingId:=customerSettingId))
                            '#If DEBUG Then
                            '                            ' #### DEBUG
                            '                            'repo.Update(conn, tran, OrderRepository.OrdersTable.Orders, kOrderId:=21, status:="PROCESSED")
                            '                            tran.Commit()
                            '                            tran = conn.BeginTransaction()
                            '                            ' #### DEBUG
                            '#End If
                            If (CheckError(errors)) Then
                                ' エラー
                            End If

                            ' 生産計画ワーク追加
                            ' ①	CUSTOMER_SETTING_ID = 処理中のCUSTOMER_SETTING_ID（取引先設定ID） 
                            ' ②	STATUS（ステータス） = 'DUE_SET'
                            ' ③	ACTIVE_FLAG（有効フラグ）= 'Y'
                            Dim orders = repo.GetOrders(conn, tran, OrderRepository.OrdersTable.Orders, status:="DUE_SET", activeFlag:="Y", customerSettingId:=customerSettingId, additionalConditions:=$"And created_user_id = '{loginUserId}'")
                            Dim orderRows = repo.ToClass(orders)
                            errors.Add(reps.InsertRange(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, orderRows))
                            '#If DEBUG Then
                            '                            ' #### DEBUG
                            '                            tran.Commit()
                            '                            tran = conn.BeginTransaction()
                            '                            ' #### DEBUG
                            '#End If
                            If (CheckError(errors)) Then
                                ' エラー    
                            End If

                            ' 生産計画条件マスタ取得 (正常確認)
                            ' ①取引先設定ID：    選択されたデータのCUSTOMER_SETTING_ID（取引先設定ID）   
                            ' ②受注区分：        選択されたデータのORDER_TYPE（受注区分）    
                            ' ③分割区分：        選択されたデータのPRORATED_TYPE（分割区分）
                            For Each orderRow In orderRows
                                count = count + 1
                                Dim orderType = orderRow.OrderType
                                Dim proratedType = orderRow.ProratedType
                                'Dim prodPlanRule = prodp.GetProdPlanRule(conn, tran, customerSettingId, orderType, proratedType)
                                Dim prodPlanRule = prodp.GetProdPlanRule(conn, tran, customerSettingId)
                                If (prodPlanRule IsNot Nothing) Then
                                    Dim splitCaseFlag = prodPlanRule.SplitCaseFlag
                                    Dim prodPlanRuleId = prodPlanRule.ProdPlanRuleId
                                    ' SPLIT_CASE_FLAG 分割パターンを使用するとき
                                    If (splitCaseFlag = "Y") Then
                                        Dim splitCase = splitp.GetSplitCaseRuleListSortByPriolity(conn, tran, prodPlanRuleId)
                                        If (splitCase.Count <> 0) Then
                                            valid = valid + 1
                                        Else
                                        End If
                                    Else
                                        ' 分割していないときは +1
                                        valid = valid + 1
                                    End If
                                End If
                            Next
                        End If
                    End If
                Next
                ' Customer Setting ID リスト重複をまとめる
                Dim idSelect = idList.Distinct().ToList()

                ' judge
                tran.Commit()
                tran.Dispose()
                conn.Close()
                conn.Dispose()

                ' SPLIT_CASE_FLAG = Y で分割指定が正しいとき
                ' SPLIT_CASE_FLAG = N のとき
                If (count = valid) Then
                    ' 分割処理を呼び出す
                    btnProdPlanOK_Click(sender, e)
                Else
                    ' SPLIT_CASE_FLAG = Y で分割指定がないとき
                    ' 確認メッセージを表示する
                    ' 生産計画条件マスタに登録されていないデータを検出しました。​生産計画を続行しますか？
                    lblProdPlanContinueMessage.Visible = True
                    btnProdPlanOK.Visible = True
                    btnProdPlanNO.Visible = True
                End If
            Catch ex As Exception
                Dim m = ex.Message
                errors.Add(ex.Message)
            Finally
                ' 取引先単位で 確定/取り消し が必要なので ループ内で 行う必要がある
                ' Commit/Rollback  Transaction
                If errors.Count = 0 Then
                    'tran.Commit()
                Else
                    'tran.Rollback()
                    lblError.Text = String.Join(vbCrLf, errors)
                End If
                'tran.Dispose()
                'conn.Close()    
                'conn.Dispose()
            End Try

        End Sub

        ' いいえボタン click event handler
        Protected Sub btnProdPlanNO_Click(sender As Object, e As EventArgs) Handles btnProdPlanNO.Click

            ' 確認ボタン/メッセージ非表示
            lblProdPlanContinueMessage.Visible = False
            btnProdPlanOK.Visible = False
            btnProdPlanNO.Visible = False
        End Sub

        ' はいボタン click event handler
        Protected Sub btnProdPlanOK_Click(sender As Object, e As EventArgs) Handles btnProdPlanOK.Click

            'lblError.Text = "開発未着手"
            lblError.Text = ""
            lblResult.Text = ""
            Dim errors As New List(Of String)()
            Dim valid As Integer = 0
            Dim count As Integer = 0
            Dim loginUserId As String = PageHelpers.GetUserId(Me)

            ' 確認ボタン/メッセージ非表示
            ' File転送が入るため コードでコントロールを非表示にすることができないため
            ' aspx 内で OK Click のevent 内に非表示処理を入れ java で実行する

            ' 値取得(処理開始日 時間 00:00:00 に丸める )
            Dim ProcessingStartDate As Date = DateSerial(DateAndTime.Year(DateTime.Now), DateAndTime.Month(DateTime.Now), DateAndTime.Day(DateTime.Now))
#If DEBUG Then  '#DEBUG
            'Dim ProcessingStartDate As Date = DateSerial(2026, 3, 1)
#End If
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
            ' 分割条件
            Dim splitp = New SplitCaseRepository(Utils.GetConnectionString())
            ' 処理対象となる CustomerSettingId リスト
            Dim idList As New List(Of Long)
            ' 削除対象 CUstomerSettingId リスト
            Dim EraceCustomerSettingIdList As List(Of Long) = New List(Of Long)()

            Try
                ' 処理対象 がチェックされている行
                For Each row In gvSelectCustomers.Rows

                    Dim chk = TryCast(row.FindControl("chkProdPlan"), WebControls.CheckBox)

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

                            '' ++++++++++++++++++++++ DEBUG
                            '' DEBUG Data
                            'customerCode = "7752"
                            'customerSettingId = 24
                            '' ++++++++++++++++++++++ DEBUG

                            ' Customer Setting ID リストに追加
                            idList.Add(customerSettingId)

                            '' 受注ワーク追加
                            '' ①	CUSTOMER_SETTING_ID = 処理中のCUSTOMER_SETTING_ID（取引先設定ID） 
                            '' ②	STATUS（ステータス） = 'DUE_SET'
                            '' ③	ACTIVE_FLAG（有効フラグ）= 'Y'
                            'Dim ordersRowsOrg = repo.ToClass(repo.GetOrders(conn, tran, status:="DUE_SET", activeFlag:="Y", customerSettingId:=customerSettingId))

                            ''------------------------------
                            '' ORDER_STAGE　Insert Range 取引先単位 全レコード追加
                            ''------------------------------
                            'errors.Add(reps.InsertRange(conn, tran, ordersRowsOrg))
                            'If (CheckError(errors)) Then
                            '    ' エラー
                            'End If

                            ' 仕様書では ワークレコードは 取得済みになっているためここで取得する
                            ' 生産計画ワーク取得
                            ' Orders -> OrdersStage に追加した OrderRow 
                            ' 作業用に 追加した OrderStege レコードを取得
                            Dim orderStageRowsOrg = reps.ToClass(reps.GetOrders(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, status:="DUE_SET", activeFlag:="Y", customerSettingId:=customerSettingId, additionalConditions:=$"And created_user_id = '{loginUserId}'"))
                            count += orderStageRowsOrg.Count
                            ' 生産計画条件マスタ 振り分け リスト取得 
                            ' CUSTOMER_SETTING_ID で抽出した Order を 下記の条件でグループ分けを行う
                            ' CUSTOMER_SETTING_ID（取引先設定ID）
                            ' CUSTOMER_ITEM_NO（客先品目No）
                            ' ORDER_TYPE（受注区分）
                            ' PRORATED_TYPE（分割区分）
                            ' SHIP_SCHEDULED_DATE（出荷予定日）のyyyy/mm
                            ' 上記 Order.Field でグループ分け
                            Dim prodPlanRule = prodp.GetProdPlanRule(conn, tran, customerSettingId)
                            Dim isGroup As Boolean = False
                            If (prodPlanRule IsNot Nothing) Then
                                isGroup = prodPlanRule.SplitStartType = 3
                            End If
                            ' 2026/11/20 4週前は Group 分けを行わない

                            Dim ordersStageRowsGroup = orderStageRowsOrg.GroupBy(
                                Function(x) New With {
                                    Key x.CustomerSettingId,
                                    Key x.CustomerItemNo,
                                    Key x.OrderType,
                                    Key x.ProratedType,
                                    Key x.ShipScheduledDate.Value.Year,
                                    Key x.ShipScheduledDate.Value.Month,
                                    Key .UniqueKey = If(isGroup, Nothing, x)}).ToList()

                            Dim cal = New CalenderRepository(Utils.GetConnectionString())
                            ' ### DEBUG ###
                            'Dim bdt As Date = #4/10/2027#
                            'Dim lDay = -3
                            'Dim shipScaduleDate2 = cal.AddWorkingDays(conn, tran, "00001", bdt, lDay)
                            ' ### DEBUG ###

                            ' 当月 顧客単位の OrderStage リスト 
                            Dim ordersStageRows = New List(Of OrdersStageRow)
                            ' グループ分け　Loop
                            'For Each og In orderRowsGroup 
                            For Each og In ordersStageRowsGroup
                                ordersStageRows.Clear()
                                ' グループ内 order record リスト作成 (yyyymm でグループ分けされたものを取得)
                                For Each ri In og.ToList()
                                    ordersStageRows.Add(ri)
                                Next
                                ' 更新しない項目については、出荷予定日の昇順で最初のレコードの情報を反映させる。
                                Dim ordersStageRow = ordersStageRows.ToList().OrderBy(Function(x) x.ShipScheduledDate).FirstOrDefault()
                                'prodPlanRule = Nothing
                                If (prodPlanRule IsNot Nothing) Then
                                    Dim splitCaseFlag = prodPlanRule.SplitCaseFlag
                                    'Dim prodPlanRuleId = prodPlanRule.ProdPlanRuleId
                                    ' SPLIT_CASE_FLAG 分割パターンを使用するとき
                                    If (splitCaseFlag = "Y") Then
                                        'Dim splitCase = splitp.GetSplitCaseRuleListSortByPriolity(prodPlanRuleId)
                                        'If (splitCase IsNot Nothing) Then
                                        'Else
                                        'End If
                                    End If
                                    ' 分割フラグ確認 (SPLIT_FLAG)
                                    Dim splitFlag = prodPlanRule.SplitFlag
                                    Dim orderType = ordersStageRow.OrderType
                                    Dim proratedType = ordersStageRow.ProratedType
                                    Dim splitMethodType = prodPlanRule.SplitMethodType
                                    ' 内示の場合は 削除対象とする フラグをセットする
                                    If (orderType = 1) Then
                                        If (Not EraceCustomerSettingIdList.Contains(customerSettingId)) Then
                                            EraceCustomerSettingIdList.Add(customerSettingId)
                                        End If
                                    End If

                                    '' ++++++++++++++++++++++ DEBUG
                                    'splitFlag = "Y"
                                    'orderType = 1
                                    'proratedType = 2
                                    '' ++++++++++++++++++++++ DEBUG
                                    If (splitFlag = "Y") Then   ' 分割指定なし そのまま抜ける

                                        ' Demand_qty 0 の時出力 (Stramic 削除用)
                                        'If (splitFlag = "Y") Or (ordersStageRow.SelfFcstFlag = "Y" And ordersStageRow.SelfFcstDeleteFlag = "Y") Then

                                        ' 2026/03/09 仕様変更分 ----
                                        ' 内示指定の時 かつ 日割り指定以外
                                        If (orderType = 1 And proratedType = 2) Then
                                            ' 2026/03/09 仕様変更分 ------
                                            If (proratedType = 2) Then
                                                ' 分割方法 0:集計しない 6:ハンド 以外 2026/11/9 除外処理をこの場所に移動
                                                If (Not (splitMethodType = 0 Or splitMethodType = 6)) Then

                                                    ' 任意分割を使用する場合 ※この段階では注文数がわからないため何もしない
                                                    'Dim splitCaseFlag = prodPlanRule.SplitCaseFlag
                                                    If (splitCaseFlag = "Y") Then
                                                    End If

                                                    '●	生産計画の適用
                                                    '１.CALEM（カレンダーファイル）から対象月の稼働日でレコードを作成する。	
                                                    Dim startDate As Date
                                                    Dim endDate As Date

                                                    ' 日割り期間 を計算
                                                    Dim splitStartType = prodPlanRule.SplitStartType
                                                    Dim shipScheduledDate = ordersStageRow.ShipScheduledDate

                                                    '' ++++++++++++++++++++++ DEBUG
                                                    '' DEBUG Data
                                                    '' customerCode: 7752
                                                    '' profitCenter: P1
                                                    '' ItemNo : MDSNSS0161MZ
                                                    '' ShipTo: 71587158
                                                    '' shipStockLocation: M999
                                                    '' 希望納期: 2026/6/1
                                                    '' 需要数:150
                                                    '' 品揃LT: 1
                                                    '' 搬送LT: 0
                                                    '' 納期設定後 出荷予定日: 2026/8/27

                                                    'splitMethodType = 1 '1(日割り) 2(4分割) 3(3分割) 4(2分割) 5(週まるめ) 6(分割なし)    
                                                    'splitStartType = 1  '1(月初) 2(前月第4週) 3(納期の4週前)
                                                    'shipScheduledDate = New Date(2026, 6, 1)

                                                    ''Dim shproutm = New ShproutmRepository(Utils.GetConnectionString())
                                                    ''FUSRDEC1 ((A)品揃リードタイム)
                                                    ''Dim assortLeadTime = shproutm.GetAssortmentLeadTime(customerCode, profitCenter, "MDSNSS0161MZ")
                                                    ''FTRANLT(輸送L/T)
                                                    ''Dim transferLeadTime = shproutm.GetTransferLeadTime("71587158", "M999")
                                                    '' ++++++++++++++++++++++ DEBUG

                                                    'SPLIT_START_TYPE（分割開始区分）出荷予定日 期間を決定
                                                    ' 指定期間の カレンダーを取得(仕様書では カレンダーは もっと上で取得することになっているが 期間が判明するここで取得する)
                                                    Dim calm As CalenderRepository = New CalenderRepository(Utils.GetConnectionString())

                                                    'Dim bdt As Date = #4/10/2027#
                                                    'Dim lDay = -3
                                                    'Dim shipScaduleDate2 = cal.AddWorkingDays(conn, tran, "00001", bdt, lDay)

                                                    Select Case (splitStartType)
                                                        Case 1
                                                            '   1(月初)        ：  月初～月末                         （例：2026年3月が対象の場合、3/1～3/31）
                                                            startDate = DateSerial(DateAndTime.Year(shipScheduledDate), DateAndTime.Month(shipScheduledDate), 1)
                                                            endDate = DateSerial(DateAndTime.Year(shipScheduledDate), DateAndTime.Month(shipScheduledDate), DateTime.DaysInMonth(DateAndTime.Year(shipScheduledDate), DateAndTime.Month(shipScheduledDate)))
                                                        Case 2
                                                            '   2(前月第4週)    ：  前月第4週～当月第3週              （例：2026年3月が対象の場合、2/23～3/20）→ 2/23 ～ 3/21
                                                            startDate = Get4WeekOfLastMonth(shipScheduledDate)
                                                            endDate = Get3WeekOfThisMonth(shipScheduledDate)
                                                        Case 3
                                                            '   3(納期の4週前)  ：  出荷予定日4週前～出荷予定日1週前  （例：出荷予定日が2026/3/13の場合、2/13～3/6）→ 2/12 ～ 3/14
                                                            startDate = Get4WeeksBefore(shipScheduledDate)
                                                            endDate = startDate.AddDays(28 - 1)
                                                            ' 2026/11/19
                                                            'case 4
                                                            '	" 3営業日前 2026/11/18追加
                                                            '    startDate = Get3DaysBefore(shipScheduledDate)
                                                            '    endDate = startDate.AddDays(28 - 1)

                                                    End Select
                                                    'Order_Stage テーブルに 対象月の稼働日でレコードを作成
                                                    Dim ordersStage = New List(Of OrdersStageRow)()
                                                    Dim baseOrder = New OrdersStageRow(ordersStageRow)
#If CalenderType Then
                                                    Dim calType = baseOrder.CalenderType
#Else
                                                    Dim calType = "00001"
#End If
                                                    Dim calender = calm.GetCalenderList(conn, tran, calType, startDate, endDate)
                                                    If (calender.Count < 20) Then
                                                        endDate.AddDays(7)
                                                    End If
                                                    ' 需要数 集計数
                                                    Dim qty = ordersStageRows.Sum(Function(x) x.DemandQty)
                                                    ' 端数の行先 1: 先頭 2: 最後尾
                                                    Dim carryToType = prodPlanRule.CarryToType
                                                    ' 丸め単位
                                                    Dim unit = prodPlanRule.SplitRoudingUnit
                                                    ' 分割比
                                                    Dim splitRationType = prodPlanRule.SplitRationType
                                                    ' 1、2 以外は 1に固定
                                                    splitRationType = If(splitRationType <> 1 And splitRationType <> 2, 1, splitRationType)

                                                    ' 丸め 1以下の場合 強制的に 1
                                                    If (unit < 1 Or unit Is Nothing) Then
                                                        unit = 1
                                                    End If

                                                    '' ++++++++++++++++++++++ DEBUG
                                                    'splitRationType = 1 ' 1:1 2:1
                                                    'unit = 1            ' 丸め数
                                                    '' ++++++++++++++++++++++ DEBUG

                                                    ' 分割条件 読み込み
                                                    Dim prodPlanRuleId = prodPlanRule.ProdPlanRuleId
                                                    Dim splitCase = splitp.GetSplitCaseRuleListSortByPriolity(conn, tran, prodPlanRuleId)
                                                    ' Split case Flag 判断
                                                    If (splitCaseFlag = "Y") Then
                                                        ' 条件がない場合は prodPlanRule を使用する
                                                        For Each sc In splitCase
                                                            Dim judge = False

                                                            Select Case sc.QtyConditionType
                                                                Case "GT"   ' 超え
                                                                    If (qty > sc.Qty) Then
                                                                        judge = True
                                                                    End If
                                                                Case "GE"   ' 以上
                                                                    If (qty >= sc.Qty) Then
                                                                        judge = True
                                                                    End If
                                                                Case "LT"   ' 未満
                                                                    If (qty < sc.Qty) Then
                                                                        judge = True
                                                                    End If
                                                                Case "LE"   ' 以下
                                                                    If (qty <= sc.Qty) Then
                                                                        judge = True
                                                                    End If
                                                            End Select
                                                            ' 分割条件 あり
                                                            If (judge = True) Then
                                                                ' 分割条件が確定をする
                                                                splitMethodType = sc.SplitMethodType
                                                                Exit For
                                                            End If
                                                        Next
                                                    End If

                                                    ' 週まるめ 時 (開始が月をさかのぼることがある、SPLIT_START_TYPEとは両立できない)
                                                    If (splitMethodType = 5) Then
                                                        ' start / end が変わる可能性がある
                                                        Dim spDate = ordersStageRow.ShipScheduledDate
                                                        ' 週先頭の月曜日
                                                        startDate = GetDateMonday(spDate)
                                                        endDate = DateSerial(DateAndTime.Year(shipScheduledDate), DateAndTime.Month(shipScheduledDate), DateTime.DaysInMonth(DateAndTime.Year(shipScheduledDate), DateAndTime.Month(shipScheduledDate)))
                                                    End If

                                                    ' 対象 ProdPlanStage のDemandQtyをクリアして 削除対象とする
                                                    ' 2026/3/31 追加 DemandQty クリア
                                                    If (Not (splitMethodType = 0 Or splitMethodType = 6)) Then
                                                        For Each tg In ordersStageRows
                                                            reps.Update(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, kOrderId:=tg.OrderId, demandQty:=0)
                                                        Next
                                                    End If
                                                    ' 指定期間の カレンダーを取得(仕様書では カレンダーは もっと上で取得することになっているが 期間が判明するここで取得する)
                                                    'Dim calm As CalenderRepository = New CalenderRepository(Utils.GetConnectionString())
                                                    'Dim calender = calm.GetCalenderList(conn, tran, "00001", startDate, endDate)
                                                    ' 営業日リスト
                                                    Dim businessDayList As List(Of CalenderRow) = calender.Where(Function(x) x.HolidayFlag = "W").ToList()
                                                        ' 営業日日数
                                                        Dim businessDay = businessDayList.Count

                                                        ' 抽出しているレコードの Calender 該当日を取得 order id でフィルタをしないと 他の製番も入るため修正
                                                        'Dim targetDay = ordersStageRows.Join(businessDayList, Function(ord) ord.ShipScheduledDate, Function(bus) bus.DefDate, Function(ord, bus) bus).ToList()
                                                        Dim targetDay = ordersStageRows.Where(Function(ord) ord.OrderId = ordersStageRow.OrderId).Join(businessDayList, Function(ord) ord.ShipScheduledDate, Function(bus) bus.DefDate, Function(ord, bus) bus).ToList()

                                                        ' Base order record
                                                        For Each bday In businessDayList
                                                            ' すでにレコードがある日付
                                                            If (targetDay.Any(Function(x) x.DefDate = bday.DefDate)) Then
                                                            Else
                                                                ' 未登録の稼働日
                                                                baseOrder.ShipScheduledDate = bday.DefDate  ' 営業日
                                                                baseOrder.UpdatedAt = ProcessingStartDate   ' 更新日
                                                                baseOrder.UpdatedUserId = loginUserId
                                                                baseOrder.UpdatedPgId = "ProductionPlanning(Execute)"
                                                                baseOrder.DemandQty = 0
                                                                ' 営業日の OrderStage Recode をリストに追加
                                                                ordersStage.Add(New OrdersStageRow(baseOrder))
                                                            End If
                                                        Next
                                                        '------------------------------
                                                        ' PROD_PLAN_STAGE　Insert Range 全営業日追加 (0,6 以外)
                                                        '------------------------------
                                                        If (Not (splitMethodType = 0 Or splitMethodType = 6)) Then

                                                            errors.Add(reps.InsertRange(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, ordersStage))
                                                            If (CheckError(errors)) Then
                                                                ' エラー
                                                                DBError(tran)
                                                                Continue For
                                                            End If
                                                            ' 読み直し
                                                            Dim dt = reps.GetOrders(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, orderId:=baseOrder.OrderId)
                                                            If (CheckError(errors)) Then
                                                                ' エラー 
                                                                DBError(tran)
                                                                Continue For
                                                            End If
                                                            ordersStage.Clear()
                                                            ordersStage = reps.ToClass(dt)
                                                        End If
                                                        '#If DEBUG Then
                                                        '                                            ' #### DEBUG
                                                        '                                            tran.Commit()
                                                        '                                            tran = conn.BeginTransaction()
                                                        '                                            ' #### DEBUG
                                                        '#End If
                                                        ' 需要数 0 対応 2026/09/09
                                                        If (qty <> 0) Then
                                                            ' 分割方法確認 (SPLIT_METHOD_TYPE)
                                                            Select Case (splitMethodType)
                                                            ' 何もしない
                                                            Case 0, 6
                                                            ' 元の DemandQty を戻す
                                                            'For Each osr In ordersStageRows
                                                            '    If (splitStartType = 3) Then
                                                            '        If (orderType = 1) Then
                                                            '            Dim tg2 = ordersStage.Find(Function(x) x.ShipScheduledDate = Get4WeeksBefore(osr.ShipScheduledDate))
                                                            '            If (tg2 IsNot Nothing) Then
                                                            '                tg2.DemandQty = osr.DemandQty
                                                            '            Else
                                                            '                Throw New Exception("日付設定範囲でエラーが発生しました。")
                                                            '            End If
                                                            '        End If
                                                            '    Else
                                                            '        Dim tg = ordersStage.Find(Function(x) x.ShipScheduledDate = osr.ShipScheduledDate)
                                                            '        If (tg IsNot Nothing) Then
                                                            '            tg.DemandQty = osr.DemandQty
                                                            '        Else
                                                            '            Throw New Exception("日付設定範囲でエラーが発生しました。")
                                                            '        End If
                                                            '    End If
                                                            'Next
                                                            '日割り
                                                            Case 1
                                                                    Dim ans = GetRoundCalc(qty, businessDay, unit, splitRationType, splitMethodType)
                                                                    Dim roundup = ans.roundedUp     ' 注文/day
                                                                    Dim days = ans.days             ' 期間
                                                                    Dim fraction = ans.fraction     ' 端数
                                                                    For cnt = 0 To days - 1
                                                                        'Dim setDay = GetDesignationDay(calender, "W", cnt)
                                                                        Dim setDay = businessDayList(cnt).DefDate

                                                                        Dim dqty = roundup
                                                                        If (fraction <> 0) Then
                                                                            ' 先頭端数の時
                                                                            If (cnt = 0) And (carryToType = 1) Then
                                                                                dqty = fraction
                                                                            End If
                                                                            ' 先後尾端数の時
                                                                            If (cnt = days - 1) And (carryToType = 2) Then
                                                                                dqty = fraction
                                                                            End If
                                                                        End If
                                                                        Dim tg = ordersStage.Find(Function(x) x.ShipScheduledDate = setDay)
                                                                        tg.DemandQty = dqty
                                                                        tg.ShipPlanDate = setDay
                                                                        'tg.CustomerOrderLineNo = (cnt + 1).ToString() ' ????? 仕様不明
                                                                        ' 分割比
                                                                        If (splitRationType = 2) Then
                                                                            If (cnt = 0) Then
                                                                                tg.DemandQty += roundup
                                                                            End If
                                                                        End If
                                                                    Next
                                                            '4分割
                                                                Case 2
                                                                    Dim ans = GetRoundCalc(qty, 4, unit, splitRationType, splitMethodType)
                                                                    Dim roundup = ans.roundedUp     ' 注文/day
                                                                    Dim days = ans.days + If(splitRationType = 1, -1, -2)           ' 期間
                                                                    Dim fraction = ans.fraction     ' 端数
                                                                    For cnt = 0 To 3
                                                                        ' 1.
                                                                        'Dim setDay = GetDesignationDay(calender, "W", cnt * (businessDay / 4))

                                                                        ' 2.
                                                                        'Dim offsetDays As Integer = Convert.ToInt32(Math.Round(cnt * (businessDay / 4), MidpointRounding.AwayFromZero))
                                                                        'Dim offsetDays = Convert.ToInt32(Math.Round(CDbl(cnt) * CDbl(businessDay) / CDbl(4), MidpointRounding.))
                                                                        'Dim setDay = GetDesignationDay(calender, "W", offsetDays)

                                                                        ' 3. 稼働日配列から 切り上げで 取得
                                                                        Dim offsetDays = Math.Ceiling(CDbl(businessDay) / CDbl(4))
                                                                        Dim setDay = businessDayList(cnt * offsetDays).DefDate

                                                                        Dim dqty = roundup
                                                                        ' 先頭端数の時
                                                                        If (cnt = 0) And (carryToType = 1) And (fraction <> 0) Then
                                                                            dqty = fraction
                                                                        End If
                                                                        ' 先後尾端数の時
                                                                        If (cnt = 3) And (carryToType = 2) And (fraction <> 0) Then
                                                                            dqty = fraction
                                                                        End If
                                                                        Dim tg = ordersStage.Find(Function(x) x.ShipScheduledDate = setDay)
                                                                        tg.DemandQty = dqty
                                                                        tg.ShipPlanDate = setDay
                                                                        'tg.CustomerOrderLineNo = (cnt + 1).ToString() ' ????? 仕様不明
                                                                        ' 分割比
                                                                        If (splitRationType = 2) Then
                                                                            If (cnt = 0) Then
                                                                                tg.DemandQty += roundup
                                                                            End If
                                                                        End If
                                                                    Next

                                                            '3分割
                                                                Case 3
                                                                    Dim ans = GetRoundCalc3D(qty, 4, unit, splitRationType)
                                                                    Dim roundup = ans.roundedUp     ' 注文/day
                                                                    Dim days = ans.days             ' 期間
                                                                    Dim fraction = ans.fraction     ' 端数

                                                                    For cnt = 0 To 3 ' 日付は月 4分割 のため
                                                                        'Dim setDay = GetDesignationDay(calender, "W", cnt * (businessDay / 4))


                                                                        Dim offsetDays = Math.Ceiling(CDbl(businessDay) / CDbl(4))
                                                                        Dim setDay = businessDayList(cnt * offsetDays).DefDate


                                                                        Dim dqty = roundup
                                                                        ' 先頭端数の時
                                                                        If (cnt = 0) And (carryToType = 1) And (fraction <> 0) Then
                                                                            dqty = fraction
                                                                        End If
                                                                        ' 先後尾端数の時
                                                                        If (cnt = 3) And (carryToType = 2) And (fraction <> 0) Then
                                                                            dqty = fraction
                                                                        End If

                                                                        ' 第2週をパス
                                                                        If (cnt = 1) Then
                                                                            Continue For
                                                                        End If
                                                                        Dim tg = ordersStage.Find(Function(x) x.ShipScheduledDate = setDay)
                                                                        tg.ShipPlanDate = setDay
                                                                        tg.DemandQty = dqty
                                                                        tg.CustomerOrderLineNo = (cnt + 1).ToString() ' ????? 仕様不明
                                                                        If (splitRationType = 2) Then
                                                                            If (cnt = 0) Then
                                                                                tg.DemandQty += roundup
                                                                            End If
                                                                        End If
                                                                    Next

                                                            '2分割
                                                                Case 4
                                                                    Dim ans = GetRoundCalc(qty, 2, unit, splitRationType, splitMethodType)
                                                                    Dim roundup = ans.roundedUp     ' 注文/day
                                                                    Dim days = ans.days             ' 期間
                                                                    Dim fraction = ans.fraction     ' 端数
                                                                    'If (splitRationType = 2) Then
                                                                    '    days -= 1
                                                                    'End If
                                                                    For cnt = 0 To 1
                                                                        'Dim setDay = GetDesignationDay(calender, "W", cnt * (businessDay / 2))
                                                                        Dim offsetDays = Math.Ceiling(CDbl(businessDay) / CDbl(2))
                                                                        Dim setDay = businessDayList(cnt * offsetDays).DefDate
                                                                        Dim dqty = roundup
                                                                        ' 先頭端数の時
                                                                        If (cnt = 0) And (carryToType = 1) And (fraction <> 0) Then
                                                                            dqty = fraction
                                                                        End If
                                                                        ' 先後尾端数の時
                                                                        If (cnt = 1) And (carryToType = 2) And (fraction <> 0) Then
                                                                            dqty = fraction
                                                                        End If
                                                                        Dim tg = ordersStage.Find(Function(x) x.ShipScheduledDate = setDay)
                                                                        tg.DemandQty = dqty
                                                                        tg.ShipPlanDate = setDay
                                                                        'tg.CustomerOrderLineNo = (cnt + 1).ToString() ' ????? 仕様不明
                                                                        ' 分割比
                                                                        If (splitRationType = 2) Then
                                                                            If (cnt = 0) Then
                                                                                tg.DemandQty += roundup
                                                                            End If
                                                                        End If
                                                                    Next
                                                            '週まるめ
                                                                Case 5
                                                                    ' 月内の 週数
                                                                    Dim wCount = GetWeeksInMonth(ordersStageRow.ShipScheduledDate)
                                                                    Dim weekStart = startDate
                                                                    ' 週 回数
                                                                    For i As Integer = 0 To wCount - 1
                                                                        Dim wOrders = ordersStageRows.FindAll(Function(x) x.ShipScheduledDate >= weekStart And x.ShipScheduledDate <= DateSerial(DateAndTime.Year(weekStart), DateAndTime.Month(weekStart), DateAndTime.Day(weekStart) + 6))
                                                                        Dim dqty = wOrders.Sum(Function(x) x.DemandQty)
                                                                        ' 週単位で 週内の DemandQty に 0代入 
                                                                        wOrders.ForEach(Sub(x) x.DemandQty = 0)
                                                                        ' その週の先頭営業日を取得 
                                                                        If (dqty <> 0) Then
                                                                            Dim setDay = GetDateWeekBusinessDay(calender, weekStart)
                                                                            Dim tg = ordersStage.Find(Function(x) x.ShipScheduledDate = setDay)
                                                                            tg.DemandQty = dqty
                                                                            tg.ShipPlanDate = setDay
                                                                        End If
                                                                        ' 次の週 
                                                                        weekStart = DateSerial(DateAndTime.Year(weekStart), DateAndTime.Month(weekStart), DateAndTime.Day(weekStart) + 7)
                                                                    Next
                                                            End Select
                                                        End If
                                                        '
                                                        '----------------------------
                                                        ' Update
                                                        ' (生産計画) PROD_PLAN_STAGE
                                                        '----------------------------
                                                        ' orderStageRow は DB から取得した内容 (処理経過で Dqty などは 変更される)
                                                        ' 最終的に生成されるのは ordersStage で 開始日から終了日までの営業日レコードデータが
                                                        ' 生成される。(不要なレコードも 含まれる。 DemandQty 0 のものも含まれるため)
                                                        '【３．処理日以前のDEMAND_QTY（需要数）を集約する。】
                                                        '・以下の条件に合致するデータが存在する場合、以下の処理を行う。
                                                        '-条件：[処理開始日]より過去のSHIP_SCHEDULED_DATE（出荷予定日）に需要数が割り当てられたレコードが存在する
                                                        '-処理：[処理開始日]より過去の出荷予定日に割り当てられた需要数を[処理開始日]のデータに合算する
                                                        '
                                                        '[処理開始日]の出荷予定日のレコードが存在しない場合は、新規にレコードを作成し、
                                                        '需要数以外の項目は集約対象期間の昇順で先頭のレコードを参照する
                                                        '（例：処理開始日が3/10の場合、3/1～3/9に割り当てられた需要数を3/10に合算する）
                                                        '集約されたレコードの需要数をブランクに更新する

                                                        ' 過去データの集約
                                                        Dim oldOrders = ordersStage.FindAll(Function(x) x.ShipScheduledDate < ProcessingStartDate).OrderBy(Function(x) x.ShipScheduledDate).ToList()
                                                        Dim orders = ordersStage.FindAll(Function(x) x.ShipScheduledDate >= ProcessingStartDate).OrderBy(Function(x) x.ShipScheduledDate).ToList()

                                                        If (oldOrders.Count > 0) Then
                                                            ' 作業日に該当する レコードを取得
                                                            Dim thisRecord = ordersStage.Find(Function(x) x.ShipScheduledDate = ProcessingStartDate)
                                                            ' 日付範囲 
                                                            If (thisRecord Is Nothing) Then
                                                                ' 昇順先頭レコードを先頭レコードをもとに作成 CopyConstructor 内で 詳細仕様書(96) Suzuki 対応 2026/08/18
                                                                thisRecord = New OrdersStageRow(oldOrders(0))
                                                                thisRecord.ShipScheduledDate = ProcessingStartDate
                                                                thisRecord.DemandQty = 0
                                                                thisRecord.StageId = Nothing
                                                                ordersStage.Add(thisRecord)
                                                                ' 分割期間よりも以前の場合 prod_plan_stage にレコードが無いため追加する
                                                                errors.Add(reps.Insert(conn, tran, OrderRepository.OrdersTable.ProductPlan, thisRecord))
                                                                '#If DEBUG Then
                                                                '                                                    ' #### DEBUG
                                                                '                                                    tran.Commit()
                                                                '                                                    tran = conn.BeginTransaction()
                                                                '                                                    ' #### DEBUG
                                                                '#End If
                                                                If (CheckError(errors)) Then
                                                                    ' エラー
                                                                    DBError(tran)
                                                                    Continue For
                                                                End If
                                                            End If
                                                            ' 日付範囲に 該当するレコードがない場合は、全て 過去日として 全数 作業日に 集約する
                                                            If (orders.Count = 0) Then
                                                                thisRecord.DemandQty = thisRecord.DemandQty + oldOrders.Sum(Function(x) x.DemandQty)
                                                            Else
                                                                ' 作業日以前の Qty をまとめる
                                                                ' 自身の数量を加算していない 修正 2026/7/22
                                                                thisRecord.DemandQty = thisRecord.DemandQty + oldOrders.Sum(Function(x) x.DemandQty)
                                                                ' 作業日以前の Qty を0クリア
                                                            End If
                                                            oldOrders.ForEach(Sub(x) x.DemandQty = 0)
                                                        End If

                                                        For Each tg In ordersStage
                                                            'Prod_Plan_Stage 更新
                                                            'kOrderStageId:=tg.StageId, 追加したレコード検索できないので除く
                                                            errors.Add(reps.Update(conn, tran, OrderStageRepository.OrdersTable.ProductPlan,
                                                                        kOrderStageId:=tg.StageId,
                                                                        kOrderId:=tg.OrderId,
                                                                        kShipScheduledDate:=tg.ShipScheduledDate,
                                                                        demandQty:=tg.DemandQty,
                                                                        orderNo:=tg.OrderNo,
                                                                        shipPlanDate:=tg.ShipScheduledDate,
                                                                        updatedAt:=tg.UpdatedAt,
                                                                        updatedUserId:=tg.UpdatedUserId,
                                                                        updatedPgId:=tg.UpdatedPgId))
                                                        Next
                                                        '#If DEBUG Then
                                                        '                                            ' #### DEBUG
                                                        '                                            tran.Commit()
                                                        '                                            tran = conn.BeginTransaction()
                                                        '                                            ' #### DEBUG
                                                        '#End If
                                                        If (CheckError(errors)) Then
                                                            ' エラー
                                                            DBError(tran)
                                                            Continue For
                                                        End If
                                                        '' ++++++++++++++++++++++ DEBUG
                                                        'tran.Commit()
                                                        'tran = conn.BeginTransaction()
                                                        'Throw New Exception("デバッグ 中 Exception")
                                                        '' ++++++++++++++++++++++ DEBUG

                                                        ' 不要なレコードを削除する (DEMAND_QTY（需要数）がブランク)
                                                        '----------------------------
                                                        ' Delete 1レコードずつDelete
                                                        '----------------------------
                                                        ' 生産計画ワーク削除
                                                        errors.Add(reps.Delete(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, customerSettingId:=customerSettingId, demandQty:=0))
                                                        '#If DEBUG Then
                                                        '                                            ' #### DEBUG
                                                        '                                            tran.Commit()
                                                        '                                            tran = conn.BeginTransaction()
                                                        '                                            ' #### DEBUG
                                                        '#End If
                                                        If (CheckError(errors)) Then
                                                            ' エラー
                                                            DBError(tran)
                                                            Continue For
                                                        End If
                                                    End If
                                                End If
                                        End If
                                    End If
                                End If

                                ' 2026/10/20 仕様更新
                                '----------------------------
                                ' UPDATE
                                ' (生産計画ワーク) PROD_PLAN_STAGE
                                ' Update STATUS "PLAN_SET" 一括Update
                                '----------------------------
                                For Each tg In ordersStageRows
                                    errors.Add(reps.Update(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, kOrderId:=tg.OrderId, kCustomerSettingId:=customerSettingId, kStatus:="DUE_SET", status:="PLAN_SET"))
                                    If (CheckError(errors)) Then
                                        ' エラー
                                        DBError(tran)
                                        Continue For
                                    End If
                                Next
                                valid += ordersStageRows.Count
                                '#If DEBUG Then
                                '                                ' #### DEBUG
                                '                                tran.Commit()
                                '                                tran = conn.BeginTransaction()
                                '                                ' #### DEBUG
                                '#End If
                                If (CheckError(errors)) Then
                                    ' エラー
                                    DBError(tran)
                                    Continue For
                                End If
                            Next
                        End If
                    End If
                    ' 1046行 以降の 削除は ここに入れて 1取引先(CustomerSettingID)ずつ消した方が 良い 2026/12/07 
                Next

                ' Customer Setting ID リスト重複をまとめる
                Dim idSelectList = idList.Distinct().ToList()
                ' データあるとき
                If (idSelectList.Count <> 0) Then

                    ' 2026/11/28 
                    ' stage の 条件区分を確認する
                    ' 1内示/2確定/3納入指示 のレコード数
                    ' 1 があるとき prod_plan のレコード削除
                    ' 2 があるとき 客先発注No と 品目No. が一致するprod_planレコードを削除
                    ' 3 があるとき 情報区分があるとき 2.と同じ
                    '                        無いとき なにもしない
                    Dim additionalparam = ""
                    Dim oderTypeCount = reps.GetOrderTypeCounts(conn, tran, OrderRepository.OrdersTable.ProductPlan)
                    If (oderTypeCount.count1 <> 0) Then
                        If (oderTypeCount.count4 <> 0) Then
                            ' ASTI 追加内示
                            'additionalparam = "AND active_flag = 'Y'  AND demand_status = 'F' AND order_type = 1 AND SELF_FCST_FLAG = 'N' "
                            'errors.Add(repo.DeleteRegisteredOrders(conn, tran, OrderRepository.OrdersTable.ProductPlan, idSelectList, additionalparam))
                        Else
                            ' 通常の内示
                            additionalparam = "AND active_flag = 'Y'  AND demand_status = 'F' AND order_type = 1 AND status <> 'POST_PLAN_DUE_SET' "
                            errors.Add(repo.DeleteRegisteredOrders(conn, tran, OrderRepository.OrdersTable.ProductPlan, idSelectList, additionalparam))
                        End If
                    End If
                    If (oderTypeCount.count2 <> 0) Then
                        ' 確定
                        ' CustomerOrderNo と ItemNo が一致する prod_plan レコードを削除する 
                        errors.Add(repo.DeleteMatchingProdPlans(conn, tran, OrderRepository.OrdersTable.ProductPlan))
                    End If
                    If (oderTypeCount.count3 <> 0) Then
                        ' 納入指示
                        ' CustomerOrderNo と ItemNo が一致する infoType があるとき  prod_plan レコードを削除する
                        errors.Add(repo.DeleteValidMatchingProdPlans(conn, tran, OrderRepository.OrdersTable.ProductPlan))
                    End If
                    If (CheckError(errors)) Then
                        ' エラー
                        DBError(tran)
                    End If

                    ' 情報区分
                    'I:新規(Insert)
                    'U:変更(Update)
                    'D:取消(Delete)
                    'N:打切(No Action)

                    '----------------------------
                    ' DELETE (生産計画)
                    ' Delete 登録済みの Orders を 生産計画から 削除
                    '----------------------------
                    'Dim additionalparam = "AND active_flag = 'Y'  AND demand_status = 'F' AND status = 'EXPORTED' "
                    'errors.Add(repo.DeleteRegisteredOrders(conn, tran, OrderRepository.OrdersTable.ProductPlan, idSelectList, additionalparam))
                    '    '#If DEBUG Then
                    '    '                ' #### DEBUG
                    '    '                tran.Commit()
                    '    '                tran = conn.BeginTransact ion()
                    '    '                ' #### DEBUG
                    '    '#End If
                    '    If (CheckError(errors)) Then
                    '        ' エラー
                    '        DBError(tran)
                    '    End If
                    '---------------------------- 
                    ' INSERT (生産計画)
                    ' Insert 登録済みの ProdPlanStageからPlodPlan へ登録                    
                    '----------------------------
                    additionalparam = "ORDER BY customer_setting_id, customer_item_no, due_date "
                    Dim registerdOrders = OrdersStageRow.ToOrdersRow(reps.ToClass(reps.GetRegisteredOrders(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, idSelectList, additionalparam)))
#If False Then
                    ' 2026/12/11 この修正部分がなくても 正常に動作する、修正履歴を念のために残す
                    ' 登録対象 内示
                    Dim registerOrdersF As List(Of OrdersRow) = registerdOrders.Where(Function(x) x.DemandStatus = "F").ToList()
                    ' 登録対象 確定/納入指示 新規もしくは打切
                    Dim registerOrdersO As List(Of OrdersRow) = registerdOrders.Where(Function(x) x.DemandStatus = "O" And (x.InfoType = "I" Or x.InfoType = "N")).ToList()
                    ' 上書き対象 確定/納入指示 変更 もしくは 取消
                    Dim registerOrdersOUpdate As List(Of OrdersRow) = registerdOrders.Where(Function(x) x.DemandStatus = "O" And (x.InfoType = "U" Or x.InfoType = "D")).ToList()

                    ' 追加 内示/確定/納入指示 新規もしくは打切
                    errors.Add(repo.InsertRange(conn, tran, OrderRepository.OrdersTable.ProductPlan, registerOrdersF))
                    errors.Add(repo.InsertRange(conn, tran, OrderRepository.OrdersTable.ProductPlan, registerOrdersO))

                    ' 削除して追加
                    repo.DeleteProdPlanByOrderIds(conn, tran, registerOrdersOUpdate)
                    errors.Add(repo.InsertRange(conn, tran, OrderRepository.OrdersTable.ProductPlan, registerOrdersOUpdate))
#Else
                    errors.Add(repo.InsertRange(conn, tran, OrderRepository.OrdersTable.ProductPlan, registerdOrders))
#End If
                    '#If DEBUG Then
                    '                ' #### DEBUG
                    '                tran.Commit()
                    '                tran = conn.BeginTransaction()
                    '                ' #### DEBUG
                    '#End If

                    If (CheckError(errors)) Then
                        ' エラー
                        DBError(tran)
                    End If

                    '---------------------------- 
                    ' INSERT (生産計画履歴)
                    ' Insert 登録済みの ProdPlanStageからPlodPlanHistory へ登録
                    '---------------------------- 
                    errors.Add(reph.InsertRange(conn, tran, OrderRepository.OrdersTable.ProductPlan, registerdOrders))
                    '#If DEBUG Then
                    '                ' #### DEBUG
                    '                tran.Commit()
                    '                tran = conn.BeginTransaction()
                    '                ' #### DEBUG
                    '#End If
                    If (CheckError(errors)) Then
                        ' エラー
                        DBError(tran)
                    End If

                    '' 2026/11/06 仕様変更 ---------------------
                    '' 2026/10/08 仕様変更 ---------------------
                    ''idSelectList 生産計画処理を行った　CustomerSettingId リスト
                    ''---------------------------- 
                    '' DELETE (受注)
                    ''---------------------------- 
                    'errors.Add(repo.DeleteOrders(conn, tran, idSelectList))
                    'If (CheckError(errors)) Then
                    '    ' エラー
                    '    DBError(tran)
                    'End If
                    ''---------------------------- 
                    '' INSERT (受注)
                    ''---------------------------- 
                    'errors.Add(repo.CopyStageToOrders(conn, tran, idSelectList))
                    'If (CheckError(errors)) Then
                    '    ' エラー
                    '    DBError(tran)
                    'End If
                    ''---------------------------- 
                    '' INSERT (受注履歴)
                    ''---------------------------- 
                    'errors.Add(repo.CopyOrderToHistory(conn, tran, idSelectList))                        
                    'If (CheckError(errors)) Then
                    '    ' エラー
                    '    DBError(tran)
                    'End If
                    '' 2026/10/08 仕様変更 ---------------------

                    '----------------------------
                    ' Excel 出力
                    '----------------------------
                    If (registerdOrders.Count <> 0) Then
                        Dim fileList As List(Of String) = New List(Of String)()
                        Dim filename = IO.Path.Combine(Server.MapPath("~/App_Data/Files/"), GetExcelFilename())
                        'errors.Add(exout.OrderExcelFile(filename, registerdOrders))
                        errors.Add(ProductPlanExcelOut(filename, registerdOrders))
                        If (CheckError(errors)) Then
                            ' エラー
                        End If
                        ' Excel ファイル転送
                        fileList.Add(filename)
                        Dim orderFilename = repo.GeOrderZipFilename("生産計画_出力日時", ProcessingStartDate)

                        ' 別ページでDownload 処理を行う
                        Dim fileListName = IO.Path.Combine(Server.MapPath("~/App_Data/Files/"), Utils.GetTempFileName("FileList.txt"))
                        Utils.SaveFileList(fileListName, fileList)
                        Dim url As String = $"DownloadProcess.ashx?file={HttpUtility.UrlEncode(orderFilename)}&list={HttpUtility.UrlEncode(fileListName)}"
                        Dim script As String = $"document.getElementById('downloadFrame').src = '{url}';"
                        ClientScript.RegisterStartupScript(Me.GetType(), "downloadScript", script, True)
                    End If
                End If
            Catch ex As Exception
                errors.Add(ex.Message)
            Finally
                ' 取引先単位で 確定/取り消し が必要なので ループ内で 行う必要がある
                ' Commit/Rollback  Transaction
                If errors.Count = 0 Then
                    tran.Commit()
                Else
                    lblError.Text = String.Join("<br/>", errors.Select(Function(s) Server.HtmlEncode(s)))
                    tran.Rollback()
                End If

                If (count = 0 And valid = 0) Then
                    lblResult.Text = $"有効なデータが無かったため生産計画設定は行われませんでした。"
                Else
                    lblResult.Text = $"{count}件中{valid}件の生産計画設定を行いました。"
                End If
                tran.Dispose()
                conn.Close()
                conn.Dispose()
                btnProdPlanOK.Visible = False
                btnProdPlanNO.Visible = False
                lblProdPlanContinueMessage.Visible = False
            End Try

        End Sub

        ''' <summary>
        ''' Error メッセージ以外を削除する エラー数を返す
        ''' </summary>
        ''' <param name="errors"></param>.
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
        ''' <summary>
        ''' Excel出力ボタン event handler
        ''' </summary>
        ''' <param name="sender"></param>
        ''' <param name="e"></param>
        Protected Sub btnExportProdPlanList_Click(sender As Object, e As EventArgs)

            'lblError.Text = "開発未着手"
            lblError.Text = ""
            lblResult.Text = ""
            Dim errors As New List(Of String)()
            Dim customerSettingIdList As List(Of Long) = New List(Of Long)()
            Dim ProcessingStartDate As Date = DateTime.Now
            Dim repo As New OrderRepository(Utils.GetConnectionString())
            ' Oracle connection/Transaction
            Dim conn As New OracleConnection(Utils.GetConnectionString())
            conn.Open()
            Dim tran As OracleTransaction = conn.BeginTransaction()

            ' 処理対象となる CustomerSettingId リスト
            Dim idList As New List(Of Long)

            ' Customer setting id を収集する
            ' 処理対象 がチェックされている行
            For Each row In gvSelectCustomers.Rows
                Dim chk = TryCast(row.FindControl("chkProdPlan"), WebControls.CheckBox)
                If chk IsNot Nothing Then
                    Dim idx As Integer = row.RowIndex
                    Dim keys = gvSelectCustomers.DataKeys(idx)
                    ' チェックがある時
                    If chk.Checked Then
                        Dim customerSettingId As Long
                        Dim csidObj = keys("CustomerSettingId")
                        If csidObj Is Nothing OrElse Not Long.TryParse(csidObj.ToString(), customerSettingId) Then
                            errors.Add($"Row {idx}：CustomerSettingIdが不正")
                            Continue For
                        End If
                        ' Customer Setting ID リストに追加
                        idList.Add(customerSettingId)
                    End If
                End If
            Next

            Dim count = 0
            Try
                ' Customer Setting ID リスト重複をまとめる
                Dim idSelectList = idList.Distinct().ToList()
                Dim fileList As List(Of String) = New List(Of String)()
                Dim filename = IO.Path.Combine(Server.MapPath("~/App_Data/Files/"), GetExcelFilename())
                Dim additionalparam = "AND demand_qty <> 0 ORDER BY customer_setting_id, customer_item_no, due_date "
                'Dim registerdOrders = repo.ToClass(repo.GetRegisteredOrders(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, "PLAN_SET", idSelectList, additionalparam))
                Dim registerdOrders = repo.ToClass(repo.GetRegisteredOrders(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, "", idSelectList, additionalparam))
                count = registerdOrders.Count
                If (count <> 0) Then
                    errors.Add(ProductPlanExcelOut(filename, registerdOrders))
                    If (CheckError(errors)) Then

                    End If
                    fileList.Add(filename)

                    ' 別ページでDownload 処理を行う
                    Dim planFilename = repo.GeOrderZipFilename("生産計画リスト", ProcessingStartDate)
                    Dim fileListName = IO.Path.Combine(Server.MapPath("~/App_Data/Files/"), Utils.GetTempFileName("FileList.txt"))
                    Utils.SaveFileList(fileListName, fileList)
                    Dim url As String = $"DownloadProcess.ashx?file={HttpUtility.UrlEncode(planFilename)}&list={HttpUtility.UrlEncode(fileListName)}"
                    Dim script As String = $"document.getElementById('downloadFrame').src = '{url}';"
                    ' Excel ファイル転送
                    ClientScript.RegisterStartupScript(Me.GetType(), "downloadScript", script, True)
                End If
            Catch ex As Exception
                lblError.Text = ex.Message
            Finally
                If (count = 0) Then
                    lblResult.Text = $"有効なデータが無かったためExcel出力は行われませんでした。"
                Else
                    lblResult.Text = $"生産計画 Excelファイルを出力しました。"
                End If
            End Try

        End Sub

        ''' <summary>
        ''' Orders stage の excel 出力
        ''' </summary>
        ''' <param name="filename"></param>
        ''' <param name="registerdOrders"></param>
        ''' <returns></returns>
        Private Function ProductPlanExcelOut(filename As String, registerdOrders As List(Of OrdersRow)) As String
            Dim path = IO.Path.GetDirectoryName(filename)
            ' フォルダがない場合作成
            If (Not IO.File.Exists(path)) Then
                EnsureDirectory(path)
            End If
            Dim excel = New OrderProductionPlanExcelFile()
            Return excel.OrdersExcelFile(filename, registerdOrders)

        End Function

        ''' <summary>
        ''' 生産計画 Excel ファイル名取得
        ''' </summary>
        ''' <returns></returns>
        Private Function GetExcelFilename() As String
            Dim loginUserId As String = PageHelpers.GetUserId(Me)
            Dim ext = ".xlsx"
            '生産計画_[ログインユーザーID]_yyyyMMddHHmmss.xlsx
            Dim filename As String = $"生産計画_{loginUserId}_{DateTime.Now:yyyyMMddHHmmss}{ext}"

            Return filename

        End Function

        ''' <summary>
        ''' Excel取込ボタン
        ''' </summary>
        ''' <param name="sender"></param>
        ''' <param name="e"></param>
        Protected Sub btnImportProdPlanList_Click(sender As Object, e As EventArgs) Handles Button1.Click

            ' ++++++++++++++++++++++++++++++
            'Dim shipScheduledDate = New DateTime(2026, 3, 13)
            'Dim startDate As Date
            'Dim endDate As Date
            ''   1(月初)        ：  月初～月末                         （例：2026年3月が対象の場合、3/1～3/31）
            'startDate = DateSerial(Year(shipScheduledDate), Month(shipScheduledDate), 1)
            'endDate = DateSerial(Year(shipScheduledDate), Month(shipScheduledDate), DateTime.DaysInMonth(Year(shipScheduledDate), Month(shipScheduledDate)))

            ''   2(前月第4週)    ：  前月第4週～当月第3週              （例：2026年3月が対象の場合、2/23～3/20）
            'startDate = Get4WeekOfLastMonth(shipScheduledDate)
            'endDate = Get3WeekOfThisMonth(shipScheduledDate)

            ''   3(納期の4週前)  ：  出荷予定日4週前～出荷予定日1週前  （例：出荷予定日が2026/3/13の場合、2/13～3/6）
            'startDate = Get4WeeksBefore(shipScheduledDate)
            'endDate = Get1WeeksBefore(shipScheduledDate)


            'Dim sd = startDate

            ' ++++++++++++++++++++++++++++++

            'lblError.Text = "開発未着手"
            lblError.Text = ""
            lblResult.Text = ""
            Dim errors As New List(Of String)()

            ' カレントディレクトリを取得する。
            Dim url As New Uri(Server.MapPath("."))                             ' url.AbsolutePath "I:/VS2022SRC_NET/VM-KAI05/OrderManagementSystem/OrderManagementSystem/OMS.Web/Pages/Orders"
            Dim path As String = GetWorkPath()  'url.LocalPath                  ' フォルダ: ユーザーのローカルパス
            Dim fileName As String = fileUploadActual.PostedFile.FileName            ' "受注フォーマット変換仕様まとめ案_20260218.xlsx"
            'Dim fullFileName As String = System.IO.Path.Combine(path, fileName) ' "I:\VS2022SRC_NET\VM-KAI05\OrderManagementSystem\OrderManagementSystem\OMS.Web\Pages\Orders\受注フォーマット変換仕様まとめ案_20260218.xlsx"

            If (fileName = "") Then
                lblError.Text = "取り込むExcelファイルを指定してください。"
                Return
            End If

            ' ファイルを保存する。
            Dim strPath = Server.MapPath("~/App_Data/Files/")
            fileUploadActual.SaveAs(IO.Path.Combine(strPath, fileName))

            'If (FileUpload1.HasFile) // ファイルがアップロードされているか Then
            '                {
            '    String Path = @"C:\temp";    //保存先ディレクトリのパス指定
            '    String fileName = FileUpload1.PostedFile.FileName;    //ファイル名を取得
            '    String filePath = Path.Combine(Path, fileName);    //パス+ファイル名
            '    FileUpload1.SaveAs(filePath);    //保存を実行
            '}

            Dim loginUserId As String = PageHelpers.GetUserId(Me)
            ' Oracle connection/Transaction
            Dim conn As New OracleConnection(Utils.GetConnectionString())
            conn.Open()
            Dim tran As OracleTransaction = conn.BeginTransaction()
            Dim repir As New ImpRunRepository(Utils.GetConnectionString())
            Dim repis As New ImpFilesStageRepository(Utils.GetConnectionString())
            Dim repif As New ImpFilesRepository(Utils.GetConnectionString())
            Dim repo As New OrderRepository(Utils.GetConnectionString())
            Dim reps As New OrderStageRepository(Utils.GetConnectionString())
            Dim reph = New OrderHistoryRepository(Utils.GetConnectionString())
            Dim importCount = 0
            Dim ordersCount = 0
            Dim correctCount = 0
            Try

                '実行管理
                'IMP_RUN（取込実行テーブル）に新規レコードを作成する。
                'STARTED_AT         実行開始日時        SYSDATE
                'STATUS             ステータス          'RUNNNING'
                'STARTED_USER_ID    実行開始ユーザーID  [ログインユーザーID]
                'STARTED_PG_ID      実行プログラムID    'ProductionPlanningImport(Execute)'
                '----------------------------
                ' Insert 取込実行 IMP_RUN
                '----------------------------
#If DEBUG Then
                'Dim s = repir.GetImpRunIdNext(conn, tran)
                'repir.Delete(conn, tran, impRunId:="0")
#End If
                Dim startedAt = DateTime.Now
                Dim impRun = New ImpRunRow(startedAt, "RUNNING", loginUserId, "ProductionPlanningImport(Execute)")
                ' 次のIndexNo.
                'impRun.ImpRunId = repir.GetImpRunIdNext(conn, tran)
                errors.Add(repir.Insert(conn, tran, impRun))
                '#If DEBUG Then
                '            ' #### DEBUG
                '            tran.Commit()
                '            tran = conn.BeginTransaction()
                '            ' #### DEBUG
                '#End If
                If (CheckError(errors)) Then
                    ' エラー
                    DBError(tran)
                    Throw New Exception()
                End If
                ' 読み直し
                impRun = repir.GetImpRunRow(conn, tran, startedAt:=startedAt, startedUserId:=loginUserId)
                'impRun = repir.GetImpRun(conn, tran, startedAt:=startedAt)
                If (impRun Is Nothing) Then
                    errors.Add("Excel 取り込み ユーザー設定がありません。")
                End If
                If (CheckError(errors)) Then
                    ' エラー
                    DBError(tran)
                    'Return
                    Throw New Exception()
                End If

                Dim impRunId = impRun.ImpRunId
                'データインサート
                'IMP_FILES_STAGE（取込ファイルワークテーブル）に追加する。
                'CUSTOMER_SETTING_ID     取引先設定ID        9999999999                                  固定値
                'FOLDER_TYPE             フォルダ区分        4                                           固定値
                'FOLDER_PATH             フォルダパス        [フォルダパス]                              取得ファイル ?
                'FILE_NAME               ファイル名          [ファイル名]                                取得ファイル
                'STAGED_FOLDER_PATH      ワークフォルダパス  [フォルダパス]                              取得ファイル ?
                'STAGED_FILE_NAME        ワークファイル名    [ファイル名]                                取得ファイル
                'RECONCILE_FLAG          消込フラグ          'S'                                         固定値
                'FCST_RECONCILE_FLAG     内示消込フラグ      'N'                                         固定値
                'HAND_FLAG               ハンドフラグ        'Y'                                         固定値
                'STATUS                  ステータス          'PARSED'                                    固定値
                'CREATED_AT              登録日時            [処理日時]                                  OS日時
                'CREATED_USER_ID         登録ユーザーID      [ログインユーザーID]                        ログイン情報
                'CREATED_PG_ID           登録プログラムID    'ProductionPlanningImport(Execute)'         固定値
                'UPDATED_AT              更新日時            [処理日時]                                  OS日時
                'UPDATED_USER_ID         更新ユーザーID      [ログインユーザーID]                        ログイン情報
                'UPDATED_PG_ID           更新プログラムID    'ProductionPlanningImport(Execute)'         固定値
                '----------------------------
                ' Insert 取込実行 IMP_FILES_STAGE
                '----------------------------
                Dim osTime = DateTime.Now
                'path = ""
                Dim impFIlesStage = New ImpFilesStageRow(9999999999, 4, path, fileName, path, fileName, "S", "N", "Y", "PARSED", osTime, loginUserId, "ProductionPlanningImport(Execute)", osTime, loginUserId, "ProductionPlanningImport(Execute)")
                errors.Add(repis.Insert(conn, tran, impFIlesStage))
                '#If DEBUG Then
                '            ' #### DEBUG
                '            tran.Commit()
                '            tran = conn.BeginTransaction()
                '            ' #### DEBUG
                '#End If
                If (CheckError(errors)) Then
                    ' エラー
                    DBError(tran)
                    Throw New Exception()
                End If
                ' DB から 読み直し (ImpFileStageId 取得するため
                impFIlesStage = repis.GetImpFilesStageFilename(conn, tran, fileName:=fileName)

                'PROD_PLAN_STAGE（生産計画ワークテーブル）より、全レコードを削除する。
                '----------------------------
                ' Delete 生産計画ワーク
                '----------------------------
                errors.Add(reps.Delete(conn, tran, OrderStageRepository.OrdersTable.ProductPlan))
                '#If DEBUG Then
                '            ' #### DEBUG
                '            tran.Commit()
                '            tran = conn.BeginTransaction()
                '            ' #### DEBUG
                '#End If
                If (CheckError(errors)) Then
                    ' エラー
                    DBError(tran)
                    Throw New Exception()
                End If
                '選択されたExcelファイルからデータを取り込む。
                '----------------------------
                ' Insert 生産計画ワーク 
                '----------------------------
                Dim excel = New OrderProductionPlanExcelFile()
                Dim ordersRows = excel.OrderExcelFile(IO.Path.Combine(strPath, fileName))
                importCount = ordersRows.Count
                If (importCount = 0) Then
                    errors.Add($"{fileName}ファイルの取り込みはデータが無いため中止しました。")
                    CheckError(errors)
                    DBError(tran)
                    Throw New Exception()
                End If
                errors.Add(reps.InsertRange(conn, tran, OrderStageRepository.OrdersTable.ProductPlan, ordersRows))
                If (CheckError(errors)) Then
                    ' エラー
                    DBError(tran)
                    Throw New Exception()
                End If
                '#If DEBUG Then
                '            ' #### DEBUG
                '            tran.Commit()
                '            tran = conn.BeginTransaction()
                '            ' #### DEBUG
                '#End If
                '----------------------------
                ' エラーチェック
                '----------------------------
                ' 1.入力内容の真偽は判断できないため、必須チェック（NULLでないか）のみ
                ' 2.確定[ORDER_TYPE=2]、納入指示{ORDER_TYPE=3]のレコードについては
                ' CUSTOMER_ORDER_NO（客先発注No）が必須となるため、
                ' 対象の受注区分は客先発注Noを必須チェックに加える
                ordersCount = ordersRows.Count
                correctCount = ordersRows.Where(Function(x) x.IsCorrect()).Count()
                If (correctCount <> ordersCount) Then
                    ' エラー
                    errors.Add($"取り込みレコード{ordersCount}行/エラー行{ordersCount - correctCount}でエラーが発生しています。")
                    CheckError(errors)
                    ' IMP_FILES_STAGE から追加したレコードを削除
                    ' 実行管理更新へ
                    'Throw New Exception()
                End If

                '選択したExcelファイルを完了フォルダにコピーする。
                'コピーしたExcelファイルは以下の命名規則によってリネームする。
                '   [元のファイル名]_[ログインユーザーID]_yyyyMMddhhmmss.xlsx
                '   （例：[生産計画01.xlsx]→[生産計画01_ast04710_20260304164802.xlsx]）
                '----------------------------
                ' ファイルコピー
                '----------------------------
                'Dim name As String = TryCast(Page.Session("UserName"), String)
                Dim pathDone As String = IO.Path.Combine(strPath, "Copy")
                EnsureDirectory(pathDone)
                'Dim pathDone As String = GetDonePath()
                Dim newFilename As String = IO.Path.GetFileNameWithoutExtension(fileName) & loginUserId & DateTime.Now.ToString("yyyyMMddHHmmss") & ".xlsx"
                ' コピー先に 同名ファイルがある
                If (IO.File.Exists(IO.Path.Combine(pathDone, fileName)) Or File.Exists(IO.Path.Combine(pathDone, newFilename))) Then
                    ' エラー
                    'Throw New Exception()
                End If
                File.Copy(IO.Path.Combine(strPath, fileName), IO.Path.Combine(pathDone, fileName))
                File.Move(IO.Path.Combine(pathDone, fileName), IO.Path.Combine(pathDone, newFilename))
                '----------------------------
                ' Update IMP_FILES_STAGE 取込ファイルワークテーブル
                '----------------------------
                'STAGED_FOLDER_PATH  (ワークフォルダパス)
                'STAGED_FILE_NAME(ワークファイル名)
                'UPDATED_AT(更新日時) 
                Dim impFileStageId = impFIlesStage.ImpFileStageId
                Dim updateAt = DateTime.Now
                impFIlesStage.StagedFolderPath = pathDone
                impFIlesStage.StagedFileName = newFilename
                impFIlesStage.UpdatedAt = updateAt
                errors.Add(repis.Update(conn, tran, kImpFileStageId:=impFileStageId, stagedFolderPath:=pathDone, stagedFileName:=newFilename, updatedAt:=updateAt))
                If (CheckError(errors)) Then
                    ' エラー 
                    DBError(tran)
                    Throw New Exception()
                End If
                '#If DEBUG Then
                '            ' #### DEBUG
                '            tran.Commit()
                '            tran = conn.BeginTransaction()
                '            ' #### DEBUG
                '#End If

                'IMP_FILES（取込ファイルテーブル）データ挿入
                'IMP_FILES（取込ファイルテーブル）に、IMP_FILES_STAGE（取込ファイルワークテーブル）のレコードを追加する。
                '追加時に自動作成される IMP_FILE_ID（取込ファイルID） を保持する。
                '追加したデータはIMP_FILES_STAGE から物理削除する。

                '----------------------------
                ' INSERT (取込ファイルテーブル) imp_files
                '----------------------------
                ' impFIlesStage のレコードを 追加する
                Dim impFIles = ImpFilesStageRow.ToImpFilesRow(impFIlesStage)
                'impFIlesStage.Status = "PARSED"
                errors.Add(repif.Insert(conn, tran, impFIles))
                If (CheckError(errors)) Then
                    ' エラー 
                    DBError(tran)
                    Throw New Exception()
                End If
                '#If DEBUG Then
                '            ' #### DEBUG
                '            tran.Commit()
                '            tran = conn.BeginTransaction()
                '            ' #### DEBUG
                '#End If
                ' 追加した レコードを読み直し(imp_file_id を取得するため
                impFIles = repif.GetImpFilesFilename(conn, tran, fileName:=fileName)
                Dim impFileId = impFIles.ImpFileId

                '----------------------------
                ' DELETE (取込ファイルワークテーブル) imp_files_stage
                '----------------------------
                Dim impFIlesStageId = impFIlesStage.ImpFileStageId
                Dim status = impFIlesStage.Status
                errors.Add(repis.Delete(conn, tran, impFileStageId:=impFIlesStageId, status:=status))
                If (CheckError(errors)) Then
                    ' エラー 
                    DBError(tran)
                    Throw New Exception()
                End If
                '#If DEBUG Then
                '            ' #### DEBUG
                '            tran.Commit()
                '            tran = conn.BeginTransaction()
                '            ' #### DEBUG
                '#End If
                '----------------------------
                ' UPDATE (生産計画ワーク)
                '----------------------------
                'ORDERS_STAGE（生産計画ワークテーブル）データ更新
                'IMP_FILE_STAGE_ID(一時取込ファイルID)(取込ファイルワークテーブル)
                'IMP_FILE_ID(取込ファイルID)(取込ファイルテーブル)
                ''IMP_RUN_ID(取込実行ID)                  取込実行テーブル
                'status(ステータス)                      "PLAN_SET"
                'ACTIVE_FLAG(有効フラグ)                 "Y"
                'CREATED_AT(登録日時)                    imp_run.startedAt
                'CREATED_USER_ID(登録ユーザーID)         ログイン情報
                'CREATED_PG_ID(登録プログラムID)         "ProductionPlanningImport(Execute)"
                'UPDATED_AT(更新日時)                    imp_run.startedAt
                'UPDATED_USER_ID(更新ユーザーID)         ログイン情報
                'UPDATED_PG_ID(更新プログラムID)         "ProductionPlanningImport(Execute)"
                ' 変数
                'ordersRows
                'impRun
                'impFIlesStage
                'impFIles
                errors.Add(reps.UpdateByOrderId(conn, tran, OrderStageRepository.OrdersTable.ProductPlan,
                                     OrdersRow.ToOrdersStageRow(ordersRows),
                                     impFileStageId:=impFileStageId,
                                     impFileId:=impFileId,
                                     impRunId:=impRunId,
                                     status:="PLAN_SET",
                                     activeFlag:="Y",
                                     createdAt:=startedAt,
                                     createdUserId:=loginUserId,
                                     createdPgId:="ProductionPlanningImport(Execute)",
                                     updatedAt:=startedAt,
                                     updatedUserId:=loginUserId,
                                     updatedPgId:="ProductionPlanningImport(Execute)"))
                If (CheckError(errors)) Then
                    ' エラー 
                    DBError(tran)
                    Throw New Exception()
                End If
                '#If DEBUG Then
                '            ' #### DEBUG
                '            tran.Commit()
                '            tran = conn.BeginTransaction()
                '            ' #### DEBUG
                '#End If

                'PROD_PLAN_STAGE（生産計画ワークテーブル）のCUSTOMER_SETTING_ID（取引先設定ID）と一致するレコード
                '----------------------------
                ' DELETE (生産計画)
                '----------------------------
                Dim idList As New List(Of Long)
                ' 処理対象となる CustomerSettingId リスト
                ordersRows.ForEach(Sub(x) idList.Add(x.CustomerSettingId))
                ' Customer Setting ID リスト重複をまとめる
                Dim idSelectList = idList.Distinct().ToList()

                If (idSelectList.Count <> 0) Then
                    ' 1 があるとき prod_plan のレコード削除
                    ' 2 があるとき 客先発注No と 品目No. が一致するprod_planレコードを削除
                    ' 3 があるとき 情報区分があるとき 2.と同じ
                    '                        無いとき なにもしない
                    Dim additionalparam = ""
                    Dim oderTypeCount = reps.GetOrderTypeCounts(conn, tran, OrderRepository.OrdersTable.ProductPlan)
                    If (oderTypeCount.count1 <> 0) Then
                        additionalparam = "AND active_flag = 'Y'  AND demand_status = 'F' AND order_type = 1 "
                        errors.Add(repo.DeleteRegisteredOrders(conn, tran, OrderRepository.OrdersTable.ProductPlan, idSelectList, additionalparam))
                    End If
                    If (oderTypeCount.count2 <> 0) Then
                        errors.Add(repo.DeleteMatchingProdPlans(conn, tran, OrderRepository.OrdersTable.ProductPlan))
                    End If
                    If (oderTypeCount.count3 <> 0) Then
                        errors.Add(repo.DeleteValidMatchingProdPlans(conn, tran, OrderRepository.OrdersTable.ProductPlan))
                    End If
                    If (CheckError(errors)) Then
                        ' エラー
                        DBError(tran)
                        Throw New Exception()
                    End If
                End If

                'Dim additionalParam = "AND active_flag = 'Y'  AND demand_status = 'F'  "
                'errors.Add(repo.DeleteRegisteredOrders(conn, tran, OrderRepository.OrdersTable.ProductPlan, idSelectList, additionalParam))
                'If (CheckError(errors)) Then
                '    ' エラー 
                '    DBError(tran)
                '    Throw New Exception()
                'End If

                '#If DEBUG Then
                '            ' #### DEBUG
                '            tran.Commit()
                '            tran = conn.BeginTransaction()
                '            ' #### DEBUG
                '#End If
                '----------------------------
                ' INSERT (生産計画)
                '----------------------------
                'PROD_PLAN_STAGE（生産計画ワークテーブル）の全レコード
                Dim orders = OrdersStageRow.ToOrdersRow(reps.ToClass(reps.GetOrders(conn, tran, OrderStageRepository.OrdersTable.ProductPlan)))
                errors.Add(repo.InsertRange(conn, tran, OrderRepository.OrdersTable.ProductPlan, orders))
                If (CheckError(errors)) Then
                    ' エラー 
                    DBError(tran)
                    Throw New Exception()
                End If
                '#If DEBUG Then
                '            ' #### DEBUG
                '            tran.Commit()
                '            tran = conn.BeginTransaction()
                '            ' #### DEBUG
                '#End If
                '----------------------------
                ' INSERT (生産計画履歴)
                '----------------------------
                ' 履歴を登録する
                errors.Add(reph.InsertRange(conn, tran, OrderHistoryRepository.OrdersTable.ProductPlan, orders))
                If (CheckError(errors)) Then
                    ' エラー 
                    DBError(tran)
                    Throw New Exception()
                End If
                '#If DEBUG Then
                '            ' #### DEBUG
                '            tran.Commit()
                '            tran = conn.BeginTransaction()
                '            ' #### DEBUG
                '#End If

                ' 2026/11/06 仕様変更 --------------------- start
                '' 2026/10/08 仕様変更 --------------------- start
                ''idSelectList 生産計画処理を行った　CustomerSettingId リスト
                ''---------------------------- 
                '' DELETE (受注)
                ''---------------------------- 
                'errors.Add(repo.DeleteOrders(conn, tran, idSelectList))
                'If (CheckError(errors)) Then
                '    ' エラー
                '    DBError(tran)
                'End If
                ''---------------------------- 
                '' INSERT (受注)
                ''---------------------------- 
                'errors.Add(repo.CopyStageToOrders(conn, tran, idSelectList))
                'If (CheckError(errors)) Then
                '    ' エラー
                '    DBError(tran)
                'End If
                ''---------------------------- 
                '' INSERT (受注履歴)
                ''---------------------------- 
                'errors.Add(repo.CopyOrderToHistory(conn, tran, idSelectList))
                'If (CheckError(errors)) Then
                '    ' エラー
                '    DBError(tran)
                'End If
                '' 2026/10/08 仕様変更 --------------------- end

                '----------------------------
                ' Update imp_run
                '----------------------------
                ' 更新条件
                'IMP_RUN_ID(取込実行ID)	処理中の IMP_RUN_ID
                'status(ステータス)		"RUNNING"
                'ENDED_AT(実行終了日時)      DateTIme.Now
                'status(ステータス)          OK:"COMPLETED" NG:"FAILED"
                'FILE_COUNT(ファイル件数)    1
                'ROW_COUNT(データ件数)
                'ERROR_COUNT(エラー件数)

                Dim endedAt = DateTime.Now
                status = If(correctCount = ordersCount, "COMPLETED", "FAILED")
                Dim fileCount = 1
                errors.Add(repir.Update(conn, tran, kImpRunId:=impRunId, kStatus:="RUNNING", endedAt:=endedAt, status:=status, fileCount:=fileCount, rowCount:=importCount, errorCount:=ordersCount - correctCount))
                If (CheckError(errors)) Then
                    ' エラー 
                    DBError(tran)
                    Throw New Exception()
                End If
                '#If DEBUG Then
                '            ' #### DEBUG
                '            tran.Commit()
                '            tran = conn.BeginTransaction()
                '            ' #### DEBUG
                '#End If
            Catch ex As Exception
                Dim m = ex.Message
            Finally
                If (errors.Count > 0) Then
                    lblError.Text = String.Join("<br/>", errors.Select(Function(s) Server.HtmlEncode(s)))
                Else
                    tran.Commit()
                    tran.Dispose()
                    conn.Close()
                    conn.Dispose()

                    If (importCount = 0) Then
                    Else
                        lblResult.Text = $"{fileName}ファイルの取り込みを行いました。[正常取り込み数 {correctCount}/{ordersCount}]"
                    End If
                End If
            End Try

        End Sub
#End Region
        ''' <summary>
        ''' 指定日付の 月曜日 休日の場合は 翌営業日 を取得する
        ''' </summary>
        ''' <param name="calender"></param>
        ''' <param name="startDate">月曜 指定 週先頭日付</param>
        ''' <returns>Error : DateTime.MinValue</returns>
        Public Function GetDateWeekBusinessDay(calender As List(Of CalenderRow), startDate As Date) As Date

            ' その週で営業日のリストを抽出
            Dim thisMonday = GetDateMonday(startDate)
            Dim businessDays = calender.Where(Function(x) x.DefDate >= DateSerial(thisMonday.Year, thisMonday.Month, thisMonday.Day) And x.DefDate <= DateSerial(startDate.Year, startDate.Month, startDate.Day + 7) And x.HolidayFlag = "W").OrderBy(Function(x) x.DefDate).ToList()
            'Dim businessDays = calender.Where(Function(x) x.DefDate <= DateSerial(startDate.Year, startDate.Month, startDate.Day + 7) And x.HolidayFlag = "W").OrderBy(Function(x) x.DefDate).ToList()
                                                                                                                                                           Dim dt As Date = DateTime.MinValue
            If (businessDays.Count <> 0) Then
                ' 最も早い営業日を返す
                dt = businessDays(0).DefDate
            End If
            Return dt
        End Function

        ''' <summary>
        ''' 指定日付の 月曜日 日付を取得する
        ''' </summary>
        ''' <param name="tgDate"></param>
        ''' <returns></returns>
        Public Function GetDateMonday(tgDate As Date) As Date

            ' 月曜日を基準とした差分を計算
            ' today.DayOfWeek: Sunday(0), Monday(1), ..., Saturday(6)
            ' 月曜日(1)を基準にするため、月曜日を起点(0)とした差分を出す
            Dim diff = (7 + tgDate.DayOfWeek - DayOfWeek.Monday) Mod 7

            ' 今日の日付から差分を引く
            Dim thisMonday = tgDate.AddDays(-diff)

            'Console.WriteLine($"今日の曜日: {Today.DayOfWeek}")
            'Console.WriteLine($"今週の月曜日: {thisMonday:yyyy/MM/dd}")
            Return thisMonday

        End Function

        ''' <summary>
        ''' 4週前の日付を取得する
        ''' </summary>
        ''' <param name="tgDate"></param>
        ''' <returns></returns>
        Public Function Get4WeeksBefore(tgDate As Date) As Date
            Return GetDaysBefore(tgDate, 7 * 4) ' + 1)
        End Function

        ''' <summary>
        ''' 3営業日前の日付を取得する
        ''' </summary>
        ''' <param name="tgDate"></param>
        ''' <returns></returns>
        Public Function Get3DaysBefore(tgDate As Date) As Date
            Return GetDaysBefore(tgDate, 3) ' + 1)
        End Function

        ''' <summary>
        ''' 1週前の日付を取得する
        ''' </summary>
        ''' <param name="tgDate"></param>
        ''' <returns></returns>
        Public Function Get1WeeksBefore(tgDate As Date) As Date
            Return GetDaysBefore(tgDate, 7)
        End Function

        ''' <summary>
        ''' 引数の日付（当日）が含まれる週の週末（土曜日）の日付を返します。
        ''' </summary>
        ''' <param name="targetDate">当日（基準となる日付）</param>
        Function GetWeekendSaturday(targetDate As DateTime) As DateTime
            Dim startOfWeek = DayOfWeek.Sunday

            ' 1. 週の始まりの曜日から見て、当日が何日目かを計算
            ' (Mod 7 を使うことで、マイナスにならずに0〜6の範囲に収めます)
            Dim daysFromStart As Integer = (CInt(targetDate.DayOfWeek) - CInt(startOfWeek) + 7) Mod 7

            ' 2. 当日が含まれる週の「週の始まり（日/月曜日）」の日付を特定
            Dim weekStartDate As DateTime = targetDate.AddDays(-daysFromStart)

            ' 3. 週の始まりから、土曜日までの日数を計算
            Dim daysToSaturday As Integer = (CInt(DayOfWeek.Saturday) - CInt(startOfWeek) + 7) Mod 7

            ' 4. 週の始まりに日数を足して、目的の土曜日を返す
            Return weekStartDate.AddDays(daysToSaturday)
        End Function
        ''' <summary>
        ''' 指定日数前の 日付を取得
        ''' </summary>
        ''' <param name="tgDate"></param>
        ''' <param name="bday"></param>
        ''' <returns></returns>
        Public Function GetDaysBefore(tgDate As Date, bday As Integer) As Date

            Dim daysBefore As Date

            daysBefore = tgDate.AddDays(-bday)

            Return daysBefore
        End Function

        ''' <summary>
        ''' 先月 第4週の月曜日を取得する
        ''' </summary>
        ''' <param name="tgDate"></param>
        ''' <returns></returns>
        Public Function Get4WeekOfLastMonth(tgDate As Date) As Date
            Dim firstOfThisMonth As Date
            Dim firstOfLastMonth As Date
            Dim fourthMonday As Date

            ' 1. 今月1日の日付を取得
            firstOfThisMonth = DateSerial(tgDate.Year, tgDate.Month, 1)

            ' 2. 先月1日の日付を取得
            firstOfLastMonth = DateAdd("m", -1, firstOfThisMonth)

            ' 3. 先月1日を基準に、第4月曜日を計算
            ' Weekday(日付, vbMonday) は月曜を1とする数値を返す
            fourthMonday = firstOfLastMonth.AddDays(((8 - Weekday(firstOfLastMonth, vbMonday)) Mod 7) + 21)

            'Debug.Print($"先月の第4月曜日は: {fourthMonday}")

            ' 第4週（月〜日）の日付を表示する場合
            'Dim i As Integer
            'For i = 0 To 6
            'Debug.Print($"第4週の日付 { i + 1 } 日目: {fourthMonday.AddDays(i)}")
            'Next i
            Return fourthMonday
        End Function

        ''' <summary>
        ''' 指定 index の 日付を取得する
        ''' </summary>
        ''' <param name="calender"></param>
        ''' <param name="holidayFlag"></param>
        ''' <param name="index"></param>
        ''' <returns></returns>
        Public Function GetDesignationDay(calender As List(Of CalenderRow), holidayFlag As String, index As Integer) As Date

            Dim calenderList As List(Of CalenderRow) = calender.FindAll(Function(x) x.HolidayFlag = holidayFlag)
            'If (index <= 0) Then
            'index = 1
            'End If
            'If (calenderList.Count < index - 1) Then
            If (calenderList.Count < index + 1) Then
                ' 範囲外エラー
                index = index - 1
            End If
            Return calenderList(index).DefDate

            'Return calenderList(index - 1).DefDate

        End Function

        ''' <summary>
        ''' 当月第3週 週末の日付取得
        ''' </summary>
        ''' <param name="tgDate"></param>
        ''' <returns></returns>
        Public Function Get3WeekOfThisMonth(tgDate As Date) As Date
            'Dim firstOfThisMonth As Date

            '' 当月の1日を取得
            'firstOfThisMonth = DateSerial(tgDate.Year, tgDate.Month, 1)

            '' 第1週の土曜日を求める (DayOfWeek.Saturday = 6)
            'Dim daysUntilSaturday As Integer = (DayOfWeek.Saturday - firstOfThisMonth.DayOfWeek + 7) Mod 7
            'Dim firstSaturday As DateTime = firstOfThisMonth.AddDays(daysUntilSaturday)

            '' 第3週の終わりの日（第1土曜日の2週間後）
            'Dim thirdWeekEnd As DateTime = firstSaturday.AddDays(14)
            ''Console.WriteLine("今月の第3週の終わり（土曜日）は: " & thirdWeekEnd.ToShortDateString())
            'Return thirdWeekEnd

            Dim startOfWeek = DayOfWeek.Sunday

            ' 1. 指定された日付の「月の初日（1日）」を取得
            Dim firstDayOfMonth As New DateTime(tgDate.Year, tgDate.Month, 1)

            ' 2. その月の最初の「週の始まりの曜日」の日付を探す（ここが第1週の始まり）
            Dim firstWeekStart As DateTime = firstDayOfMonth
            While firstWeekStart.DayOfWeek <> startOfWeek
                firstWeekStart = firstWeekStart.AddDays(1)
            End While

            ' 3. 第3週の始まりは、第1週の始まりから2週間後（14日後）
            Dim thirdWeekStart As DateTime = firstWeekStart.AddDays(14)

            ' 4. 週の週末（土曜日）の日付を計算
            ' 週の始まりから土曜日までの日数を足す
            Dim daysToSaturday As Integer = (DayOfWeek.Saturday - startOfWeek + 7) Mod 7
            Dim thirdWeekend As DateTime = thirdWeekStart.AddDays(daysToSaturday)

            Return thirdWeekend

        End Function
        ''' <summary>
        ''' 指定月の週数を取得 
        ''' </summary>
        ''' <param name="tgDate"></param>
        ''' <returns></returns>
        Function GetWeeksInMonth(tgDate As Date) As Integer
            Return GetWeeksInMonth(tgDate.Year, tgDate.Month)
        End Function

        ''' <summary>
        ''' 指定月の週数を取得 
        ''' </summary>
        ''' <param name="year"></param>
        ''' <param name="month"></param>
        ''' <returns></returns>
        Function GetWeeksInMonth(ByVal year As Integer, ByVal month As Integer) As Integer
            Dim firstDay As Date
            Dim lastDay As Date
            Dim firstWeekNum As Integer
            Dim lastWeekNum As Integer

            ' 月の初日
            firstDay = DateSerial(year, month, 1)
            ' 月の最終日（翌月1日から1日引く） [8, 11]
            lastDay = DateSerial(year, month + 1, 0)

            ' 第1週と最終週の週番号を取得（月曜始まり: vbMonday） [2, 5, 10]
            firstWeekNum = DatePart("ww", firstDay, vbMonday)
            lastWeekNum = DatePart("ww", lastDay, vbMonday)

            ' 週数を計算
            Return lastWeekNum - firstWeekNum + 1

        End Function
        ''' <summary>
        ''' 指定期間で 指定数を丸め単位で格納する 計算(3分割)
        ''' </summary>
        ''' <param name="total"></param>
        ''' <param name="tdays"></param>
        ''' <param name="tunit"></param>
        ''' <returns>
        '''  roundedUp 丸め単位
        '''  days 展開日数
        '''  fraction 端数
        ''' </returns>
        Public Function GetRoundCalc3D(total As Integer, tdays As Integer, tunit As Integer, splitRationType As Integer) As (roundedUp As Integer, days As Integer, fraction As Integer)
            Dim totalQuantity As Double = total
            Dim daysValue As Double = If(splitRationType = 1, 3, 4) 'tdays
            Dim unit As Double = tunit

            ' 1日あたりの平均
            Dim dailyAvg As Double = totalQuantity / daysValue

            ' tunit単位で切り上げ計算
            'Dim roundedUpValue As Double = Math.Ceiling(dailyAvg / 3) * 3
            Dim roundedUpValue As Double = Math.Ceiling(dailyAvg / unit) * unit

            ' 割当日数と端数の計算
            Dim dcnt As Integer = total \ CInt(roundedUpValue) ' 「\」は整数除算（余り切り捨て）
            Dim fraction As Integer = total - (CInt(roundedUpValue) * dcnt)

            ' 端数がある場合は日数を加算                            
            If fraction <> 0 Then
                dcnt += 1
            End If
            Return (CInt(roundedUpValue), dcnt, fraction)

        End Function

        ''' <summary>
        ''' 指定期間で 指定数を丸め単位で格納する 計算
        ''' </summary>
        ''' <param name="total">総需要数</param>
        ''' <param name="tdays">分割数</param>
        ''' <param name="tunit">まるめ数</param>
        ''' <param name="splitRationType">分割比 1:全数-分割割合 2:先頭もしくは後端x2</param>
        ''' <returns>
        '''  roundedUp 丸め単位
        '''  days 展開日数
        '''  fraction 端数
        ''' </returns>
        Public Function GetRoundCalc(total As Integer, tdays As Integer, tunit As Integer, splitRationType As Int16, spritMethodType As Int16) As (roundedUp As Integer, days As Integer, fraction As Integer)
            ' splitRationType条件設定 
            'Dim optionDay As Integer = If(spritMethodType = 1, 0, 1)
            'optionDay = If(splitRationType = 1, 0, 1)

            Dim daysValue As Double = tdays '+ optionDay ' + If(splitRationType = 1, 0, 1)

            If (splitRationType = 2) Then

                If (spritMethodType = 2 Or spritMethodType = 3 Or spritMethodType = 4) Then
                    daysValue += 1
                End If
            End If

            Dim totalQuantity As Double = total
            Dim unit As Double = tunit
            Dim modCount = total Mod daysValue
            'If (modCount <> 0) Then
            'daysValue -= 1
            'End If

            ' 1日あたりの平均
            Dim dailyAvg As Double = totalQuantity / daysValue

            ' tunit単位で切り上げ計算
            Dim roundedUpValue As Double = Math.Ceiling(dailyAvg / tunit) * tunit
            ' QTY 0 の場合 0 dev エラーが発生する対策 2026/9/9
            If (roundedUpValue = 0) Then
                Return (roundedUpValue, 0, 0)
            End If

            ' 割当日数と端数の計算
            Dim dcnt As Integer = total \ CInt(roundedUpValue) ' 「\」は整数除算（余り切り捨て）
            Dim fraction As Integer = total - (CInt(roundedUpValue) * dcnt)

            ' 端数がある場合は日数を加算
            If fraction <> 0 Then
                dcnt += 1
            End If

            If (modCount <> 0 And splitRationType = 2) Then
                dcnt -= 1
            End If

            Return (CInt(roundedUpValue), dcnt, fraction)
        End Function

        Protected Sub btnConfirm_Click(sender As Object, e As EventArgs)
            ' HiddenField の値を取得
            'Dim userResponse As String = hfResult.Value

            'If userResponse = "true" Then
            '    ' OK が押された時の処理
            '    'lblStatus.Text = "ユーザーは「OK」を選択しました。処理を実行します。"
            '    'lblStatus.ForeColor = System.Drawing.Color.Blue
            'Else
            '    ' キャンセル が押された時の処理
            '    'lblStatus.Text = "ユーザーは「キャンセル」を選択しました。処理を中断しました。"
            '    'lblStatus.ForeColor = System.Drawing.Color.Red
            'End If

            ' 次回の操作のために値をリセット（必要に応じて）
            'hfResult.Value = ""
        End Sub

        ''' <summary>
        ''' 完了 path 取得 (ない場合は作成する)
        ''' </summary>
        ''' <returns></returns>
        Public Function GetDonePath() As String

            Dim rawWork As String = GetDoneFolderRoot()
            Dim workFolder = rawWork & "FileTempFolder"
            If (Not IO.File.Exists(workFolder)) Then
                EnsureDirectory(workFolder)
            End If
            Return workFolder
        End Function

        ''' <summary>
        ''' SUzuki sprit ダウンロード日付取得
        ''' </summary>
        ''' <returns></returns>
        Private Function GetSuzukiSpritsDownloadDate() As String

            ' ログファイルが格納されているフォルダパスを指定
            Dim appPath = IO.Path.GetDirectoryName(IO.Path.GetDirectoryName(Hosting.HostingEnvironment.ApplicationPhysicalPath))
            Dim sfolder = ConfigurationManager.AppSettings("SuzukiLogFolderRoot")
            If String.IsNullOrWhiteSpace(sfolder) Then
                sfolder = "SUZUKI_SPIRITS_DATA_IMPORT\bin\Release\Logs"
            End If
            Dim targetDirectory As String = IO.Path.Combine(appPath, sfolder)
            Dim resultTime As String = ""
            ' SUZUKI 履歴 Folder あるか
            If (Not IO.Directory.Exists(targetDirectory)) Then
                Return resultTime
            End If

            Try
                ' 1. フォルダ内の「Sz_*.Log」に一致するファイルパスをすべて取得
                Dim files As String() = Directory.GetFiles(targetDirectory, "SuzukiImport_*.Log")

                ' 2. ファイル名から日付部分を抽出し、日付の新しい順（降順）にソート
                Dim sortedFiles = files.Select(Function(f)
                                                   Dim fileName As String = IO.Path.GetFileNameWithoutExtension(f)
                                                   ' "SuzukiImport_20261102" のような末尾の8桁数字を抽出
                                                   Dim match As Match = Regex.Match(fileName, "SuzukiImport_(\d{8})$")
                                                   Dim fileDate As DateTime = DateTime.MinValue
                                                   If match.Success Then
                                                       DateTime.TryParseExact(match.Groups(1).Value, "yyyyMMdd", CultureInfo.InvariantCulture, DateTimeStyles.None, fileDate)
                                                   End If
                                                   Return New With {.Path = f, .Date = fileDate}
                                               End Function).OrderByDescending(Function(x) x.Date).ToList()

                ' 3. 新しい日付のファイルから順番に処理
                For Each fileInfo In sortedFiles
                    ' 日付のパースに失敗したファイル（SuzukiImport_から始まらない等）はスキップ
                    If fileInfo.Date = DateTime.MinValue Then Continue For

                    Using fs As New FileStream(fileInfo.Path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite)
                        Using sr As New StreamReader(fs)
                            Dim allText As String = sr.ReadToEnd()
                            Dim lines As String() = allText.Split(New String() {Environment.NewLine, vbLf}, StringSplitOptions.None)

                            ' 各ファイル内を最後（末尾）から1行ずつ逆順にループ
                            For i As Integer = lines.Length - 1 To 0 Step -1
                                Dim line As String = lines(i).Trim()

                                ' "[INFO] [SUCCESS]" が含まれる行を検索
                                If line.Contains("[INFO] [SUCCESS]") Then
                                    If line.Length >= 19 Then
                                        Dim rawDate As String = line.Substring(0, 19)
                                        Dim parsedDate As DateTime

                                        ' 文字列を日時に変換し、指定フォーマットに変換
                                        If DateTime.TryParseExact(rawDate, "yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture, DateTimeStyles.None, parsedDate) Then
                                            resultTime = parsedDate.ToString("yyyy/M/d HH:mm:ss")
                                            Exit For ' 行ループを抜ける
                                        End If
                                    End If
                                End If
                            Next
                        End Using
                    End Using

                    ' 該当データが見つかれば、古いファイルへの検索（ファイルループ）を終了
                    If Not String.IsNullOrEmpty(resultTime) Then
                        Exit For
                    End If
                Next

                ' 結果の表示
                If Not String.IsNullOrEmpty(resultTime) Then
                    Console.WriteLine("変換後の時間: " & resultTime)
                Else
                    Console.WriteLine("対象のフォルダ内に該当するログが見つかりませんでした。")
                End If

            Catch ex As Exception
                Console.WriteLine("エラーが発生しました: " & ex.Message)
            End Try

            Return resultTime

        End Function

    End Class
End Namespace