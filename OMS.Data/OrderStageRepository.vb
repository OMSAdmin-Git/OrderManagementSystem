
Imports System.ComponentModel
Imports System.Data
Imports System.Data.SqlClient
Imports System.IO
Imports System.Runtime.InteropServices
Imports System.Runtime.Remoting.Metadata.W3cXsd2001
Imports System.Security.Cryptography
Imports System.Text
Imports DocumentFormat.OpenXml.Drawing.Charts
Imports DocumentFormat.OpenXml.Drawing.Spreadsheet
Imports DocumentFormat.OpenXml.Spreadsheet
Imports DocumentFormat.OpenXml.Wordprocessing
Imports Microsoft.VisualBasic.ApplicationServices
Imports OMS.Common
Imports OMS.Data.SectmRepository
Imports Oracle.ManagedDataAccess.Client
Imports DataTable = System.Data.DataTable

Namespace OMS.Data

    Public Class OrderStageRepository
        Public Enum OrdersTable
            Orders = 1
            ProductPlan = 2
        End Enum
        Private ReadOnly _connectionString As String

        Public Sub New(connectionString As String)
            _connectionString = connectionString
        End Sub
        ''' <summary>
        ''' type に 応じたTable 名称を返す
        ''' </summary>
        ''' <param name="type"></param>
        ''' <returns></returns>
        Private Function GetTableName(type As OrdersTable)

            Dim tableNames As New List(Of (id As OrdersTable, name As String)) From {
                (OrdersTable.Orders, "orders_stage"),
                (OrdersTable.ProductPlan, "prod_plan_stage")
            }
            Dim name = tableNames.Find(Function(x) x.id = type).name
            Return name

        End Function
        ''' <summary>
        ''' type に 応じたTableId 名称を返す
        ''' </summary>
        ''' <param name="type"></param>
        ''' <returns></returns>
        Private Function GetIdName(type As OrdersTable)

            Dim tableNames As New List(Of (id As OrdersTable, name As String)) From {
                (OrdersTable.Orders, "order_id"),
                (OrdersTable.ProductPlan, "prod_plan_id")
            }
            Dim name = tableNames.Find(Function(x) x.id = type).name
            Return name

        End Function
        '''' <summary>
        '''' OrderRow class をDBに追加する
        '''' </summary>
        '''' <param name="row"></param>
        'Public Sub Insert(row As OrdersRow)

        '    Insert(OrdersTable.Orders, row)

        'End Sub
        '''' <summary>
        '''' OrderRow class をDBに追加する
        '''' </summary>
        '''' <param name="row"></param>
        'Public Sub Insert(type As OrdersTable, row As OrdersRow)

        '    Dim records As IEnumerable(Of OrdersRow) = {row}
        '    InsertRange(type, records)

        'End Sub
        '''' <summary>
        '''' OrderRow class をDBに追加する
        '''' R.sagisaka Add
        '''' </summary>
        '''' <param name="conn"></param>
        '''' <param name="tran"></param>
        '''' <param name="row"></param>
        '''' <returns>string: Number:xxxx Errormessage</returns>
        'Public Function Insert(conn As OracleConnection, tran As OracleTransaction, row As OrdersRow) As String

        '    Return Insert(conn, tran, OrdersTable.Orders, row)

        'End Function
        ''' <summary>
        ''' OrderRow class をDBに追加する
        ''' R.sagisaka Add
        ''' </summary>
        ''' <param name="conn"></param>
        ''' <param name="tran"></param>
        ''' <param name="row"></param>
        ''' <returns>string: Number:xxxx Errormessage</returns>
        Public Function Insert(conn As OracleConnection, tran As OracleTransaction, type As OrdersTable, row As OrdersRow) As String

            Dim records = New List(Of OrdersRow)()
            records.Add(row)
            Return InsertRange(conn, tran, type, OrdersRow.ToOrdersStageRow(records))

        End Function
        ''' <summary>
        ''' OrderRow class をDBに追加する
        ''' R.sagisaka Add
        ''' </summary>
        ''' <param name="conn"></param>
        ''' <param name="tran"></param>
        ''' <param name="row"></param>
        ''' <returns>string: Number:xxxx Errormessage</returns>
        Public Function Insert(conn As OracleConnection, tran As OracleTransaction, type As OrdersTable, row As OrdersStageRow) As String

            Dim records = New List(Of OrdersStageRow)()
            records.Add(row)
            Return InsertRange(conn, tran, type, records)

        End Function
        '''' <summary>
        '''' OrderRow class リストをDBに追加する
        '''' </summary>
        '''' <param name="records"></param>
        'Public Sub InsertRange(records As IEnumerable(Of OrdersRow))
        '    Using conn As New OracleConnection(_connectionString)
        '        conn.Open()
        '        Using tran As OracleTransaction = conn.BeginTransaction()
        '            InsertRange(conn, tran, OrdersTable.Orders, OrdersRow.ToOrdersStageRow(records.ToList()))
        '            tran.Commit()
        '        End Using
        '    End Using
        'End Sub
        '''' <summary>
        '''' OrderRow class リストをDBに追加する
        '''' </summary>
        '''' <param name="records"></param>
        'Public Sub InsertRange(type As OrdersTable, records As IEnumerable(Of OrdersRow))
        '    Using conn As New OracleConnection(_connectionString)
        '        conn.Open()
        '        Using tran As OracleTransaction = conn.BeginTransaction()
        '            InsertRange(conn, tran, type, OrdersRow.ToOrdersStageRow(records.ToList()))
        '            tran.Commit()
        '        End Using
        '    End Using
        'End Sub
        ''' <summary>
        ''' Order record 追加 (Excel から追加するとき orderRow レコードを stageに変換して)
        ''' </summary>
        ''' <param name="conn"></param>
        ''' <param name="tran"></param>
        ''' <param name="records"></param>
        ''' <returns>string: Number:xxxx Errormessage</returns>
        Public Function InsertRange(conn As OracleConnection, tran As OracleTransaction, records As IEnumerable(Of OrdersRow)) As String

            Return InsertRange(conn, tran, OrdersTable.Orders, records.ToList())

        End Function
        '''' <summary>
        '''' Order record 追加 (Excel から追加するとき orderRow レコード)
        '''' </summary>
        '''' <param name="conn"></param>
        '''' <param name="tran"></param>
        '''' <param name="records"></param>
        '''' <returns>string: Number:xxxx Errormessage</returns>
        'Public Function InsertRange(conn As OracleConnection, tran As OracleTransaction, type As OrdersTable, records As IEnumerable(Of OrdersRow)) As String

        '    Return InsertRange(conn, tran, type, records.ToList())

        'End Function
        ''' <summary>
        ''' Order record 追加 (Excel から追加するとき orderRow レコードを stageに変換して)
        ''' </summary>
        ''' <param name="conn"></param>
        ''' <param name="tran"></param>
        ''' <param name="records"></param>
        ''' <returns>string: Number:xxxx Errormessage</returns>
        Public Function InsertRange(conn As OracleConnection, tran As OracleTransaction, records As List(Of OrdersRow)) As String

            Return InsertRange(conn, tran, OrdersTable.Orders, records)

        End Function
        ''' <summary>
        ''' Order record 追加 (Excel から追加するとき orderRow レコードを stageに変換して)
        ''' </summary>
        ''' <param name="conn"></param>
        ''' <param name="tran"></param>
        ''' <param name="records"></param>
        ''' <returns>string: Number:xxxx Errormessage</returns>
        Public Function InsertRange(conn As OracleConnection, tran As OracleTransaction, type As OrdersTable, records As List(Of OrdersRow)) As String

            Dim ordersRows = OrdersRow.ToOrdersStageRow(records)
            Return InsertRange(conn, tran, type, ordersRows)

        End Function

        ''' <summary>
        ''' Order record 追加
        ''' R.sagisaka create
        ''' </summary>
        ''' <param name="conn"></param>
        ''' <param name="tran"></param>
        ''' <param name="records"></param>
        ''' <returns>string: Number:xxxx Errormessage</returns>
        Public Function InsertRange(conn As OracleConnection, tran As OracleTransaction, records As List(Of OrdersStageRow)) As String

            Return InsertRange(conn, tran, OrdersTable.Orders, records)

        End Function
        ''' <summary>
        ''' Order record 追加
        ''' R.sagisaka create
        ''' </summary>
        ''' <param name="conn"></param>
        ''' <param name="tran"></param>
        ''' <param name="records"></param>
        ''' <returns>string: Number:xxxx Errormessage</returns>
        Public Function InsertRange(conn As OracleConnection, tran As OracleTransaction, type As OrdersTable, records As List(Of OrdersStageRow)) As String

            Dim errorMessage As String = ""
            If records Is Nothing Then Return errorMessage
            Try
#If CalenderType Then
                Dim sb As New StringBuilder()
                sb.AppendLine($"INSERT INTO {GetTableName(type)} (")
                sb.AppendLine($"  {GetIdName(type)}, ")
                sb.AppendLine("  customer_setting_id, customer_code, billing_to, customer_order_no, demand_status, ship_to, ")
                sb.AppendLine("  order_date, due_date, ship_scheduled_date, customer_item_no, item_no, ")
                sb.AppendLine("  demand_qty, demand_unit, currency_code, ship_stock_location, company_id, ")
                sb.AppendLine("  product_code, billing_standard, ship_process_type, delivery_instr_flag, ")
                sb.AppendLine("  order_no, remarks, delivery_code, ")
                sb.AppendLine("  ship_date, ")
                sb.AppendLine("  transport_method, ship_plan_date, customer_order_line_no, ")
                sb.AppendLine("  pre_daily_order_qty, pre_daily_delivery_date, imp_file_id, ")
                sb.AppendLine("  order_type, prorated_type, customer_info_type, info_type, self_fcst_flag, self_fcst_delete_flag, ")
                sb.AppendLine("  reconcile_type, imp_run_id, status, active_flag, ")
                sb.AppendLine("  created_at, created_user_id, created_pg_id, ")
                sb.AppendLine("  updated_at, updated_user_id, updated_pg_id, ")
                sb.AppendLine("  order_time, sales_unit_price, usage_location, production_category, ")
                sb.AppendLine("  container_no, order_reason, customer_lot_no, ")
                sb.AppendLine("  calender_type, expiry_date, effective_date  ")
#Else
                Dim sb As New StringBuilder()
                sb.AppendLine($"INSERT INTO {GetTableName(type)} (")
                sb.AppendLine($"  {GetIdName(type)}, ")
                sb.AppendLine("  customer_setting_id, customer_code, billing_to, customer_order_no, demand_status, ship_to, ")
                sb.AppendLine("  order_date, due_date, ship_scheduled_date, customer_item_no, item_no, ")
                sb.AppendLine("  demand_qty, demand_unit, currency_code, ship_stock_location, company_id, ")
                sb.AppendLine("  product_code, billing_standard, ship_process_type, delivery_instr_flag, ")
                sb.AppendLine("  order_no, remarks, delivery_code, ")
                sb.AppendLine("  ship_date, ")
                sb.AppendLine("  transport_method, ship_plan_date, customer_order_line_no, ")
                sb.AppendLine("  pre_daily_order_qty, pre_daily_delivery_date, imp_file_id, ")
                sb.AppendLine("  order_type, prorated_type, customer_info_type, info_type, self_fcst_flag, self_fcst_delete_flag, ")
                sb.AppendLine("  reconcile_type, imp_run_id, status, active_flag, ")
                sb.AppendLine("  created_at, created_user_id, created_pg_id, ")
                sb.AppendLine("  updated_at, updated_user_id, updated_pg_id, ")
                sb.AppendLine("  order_time, sales_unit_price, usage_location, production_category, ")
                sb.AppendLine("  container_no, order_reason, customer_lot_no ")
#End If
                If (type = OrdersTable.Orders) Then
                    sb.AppendLine(",  stra_order_qty, stra_ship_qty, stra_order_backlog, ")

                    sb.AppendLine(" delivery_time, container_capacity, initial_flag, ")
                    sb.AppendLine(" target_reference_date_type, target_reference_date, info_type_code, ")
                    sb.AppendLine(" delivery_type, production_month_type ")
                End If
#If CalenderType Then
                sb.AppendLine(") VALUES (")
                sb.AppendLine("  :p_order_id, ")
                sb.AppendLine("  :p_customer_setting_id, :p_customer_code, :p_billing_to, :p_customer_order_no, :p_demand_status, :p_ship_to, ")
                sb.AppendLine("  :p_order_date, :p_due_date, :p_ship_scheduled_date, :p_customer_item_no, :p_item_no, ")
                sb.AppendLine("  :p_demand_qty, :p_demand_unit, :p_currency_code, :p_ship_stock_location, :p_company_id, ")
                sb.AppendLine("  :p_product_code, :p_billing_standard, :p_ship_process_type, :p_delivery_instr_flag, ")
                sb.AppendLine("  :p_order_no, :p_remarks, :p_delivery_code, ")
                sb.AppendLine("  :p_ship_date, ")
                sb.AppendLine("  :p_transport_method, :p_ship_plan_date, :p_customer_order_line_no, ")
                sb.AppendLine("  :p_pre_daily_order_qty, :p_pre_daily_delivery_date, :p_imp_file_id, ")
                sb.AppendLine("  :p_order_type, :p_prorated_type, :p_customer_info_type, :p_info_type, :p_self_fcst_flag, :p_self_fcst_delete_flag,")
                sb.AppendLine("  :p_reconcile_type, :p_imp_run_id, :p_status, :p_active_flag, ")
                sb.AppendLine("  :p_created_at, :p_created_user_id, :p_created_pg_id, ")
                sb.AppendLine("  :p_updated_at, :p_updated_user_id, :p_updated_pg_id, ")

                sb.AppendLine("  :p_order_time, :p_sales_unit_price, :p_usage_location, :p_production_category, ")
                sb.AppendLine("  :p_container_no, :p_order_reason, :p_customer_lot_no, ")
                sb.AppendLine("  :p_calender_type, :p_expiry_date, :p_effective_date ")
#Else
                sb.AppendLine(") VALUES (")
                sb.AppendLine("  :p_order_id, ")
                sb.AppendLine("  :p_customer_setting_id, :p_customer_code, :p_billing_to, :p_customer_order_no, :p_demand_status, :p_ship_to, ")
                sb.AppendLine("  :p_order_date, :p_due_date, :p_ship_scheduled_date, :p_customer_item_no, :p_item_no, ")
                sb.AppendLine("  :p_demand_qty, :p_demand_unit, :p_currency_code, :p_ship_stock_location, :p_company_id, ")
                sb.AppendLine("  :p_product_code, :p_billing_standard, :p_ship_process_type, :p_delivery_instr_flag, ")
                sb.AppendLine("  :p_order_no, :p_remarks, :p_delivery_code, ")
                sb.AppendLine("  :p_ship_date, ")
                sb.AppendLine("  :p_transport_method, :p_ship_plan_date, :p_customer_order_line_no, ")
                sb.AppendLine("  :p_pre_daily_order_qty, :p_pre_daily_delivery_date, :p_imp_file_id, ")
                sb.AppendLine("  :p_order_type, :p_prorated_type, :p_customer_info_type, :p_info_type, :p_self_fcst_flag, :p_self_fcst_delete_flag,")
                sb.AppendLine("  :p_reconcile_type, :p_imp_run_id, :p_status, :p_active_flag, ")
                sb.AppendLine("  :p_created_at, :p_created_user_id, :p_created_pg_id, ")
                sb.AppendLine("  :p_updated_at, :p_updated_user_id, :p_updated_pg_id, ")

                sb.AppendLine("  :p_order_time, :p_sales_unit_price, :p_usage_location, :p_production_category, ")
                sb.AppendLine("  :p_container_no, :p_order_reason, :p_customer_lot_no ")
#End If
                If (type = OrdersTable.Orders) Then
                    sb.AppendLine(",  :p_stra_order_qty, :p_stra_ship_qty, :p_stra_order_backlog, ")

                    sb.AppendLine(" :p_delivery_time, :p_container_capacity, :p_initial_flag, ")
                    sb.AppendLine(" :p_target_reference_date_type, :p_target_reference_date, :p_info_type_code, ")
                    sb.AppendLine(" :p_delivery_type, :p_production_month_type ")
                End If
                sb.AppendLine(")")
                Using cmd As New OracleCommand(sb.ToString(), conn)
                    cmd.Transaction = tran
                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text

                    For Each r In records
                        cmd.Parameters.Clear()
                        cmd.Parameters.Add(":p_order_id", OracleDbType.Int64).Value = r.OrderId ' NUMBER(10,0))

                        ' 例：文字列は SafeVarchar で桁超を丸め（定義長に合わせる）
                        cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = r.CustomerSettingId ' NUMBER(10,0))
                        'cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Varchar2, 25).Value = SafeVarchar(r.CustomerSettingId, 25)
                        cmd.Parameters.Add(":p_customer_code", OracleDbType.Varchar2, 25).Value = SafeVarchar(r.CustomerCode, 25)
                        cmd.Parameters.Add(":p_billing_to", OracleDbType.Varchar2, 25).Value = SafeVarchar(r.BillingTo, 25)
                        cmd.Parameters.Add(":p_customer_order_no", OracleDbType.Varchar2, 40).Value = SafeVarchar(r.CustomerOrderNo, 40)
                        'cmd.Parameters.Add(":p_demand_status", OracleDbType.Char, 1).Value = NormalizeYN(r.DemandStatus) ' 1桁記号想定
                        cmd.Parameters.Add(":p_demand_status", OracleDbType.Char, 1).Value = SafeVarchar(r.DemandStatus, 1)
                        cmd.Parameters.Add(":p_ship_to", OracleDbType.Varchar2, 25).Value = SafeVarchar(r.ShipTo, 25)

                        cmd.Parameters.Add(":p_order_date", OracleDbType.Date).Value = r.OrderDate
                        cmd.Parameters.Add(":p_due_date", OracleDbType.Date).Value = r.DueDate
                        cmd.Parameters.Add(":p_ship_scheduled_date", OracleDbType.Date).Value = r.ShipScheduledDate

                        cmd.Parameters.Add(":p_customer_item_no", OracleDbType.Varchar2, 45).Value = SafeVarchar2Length(r.CustomerItemNo, 45)
                        cmd.Parameters.Add(":p_item_no", OracleDbType.Varchar2, 45).Value = SafeVarchar(r.ItemNo, 45)
                        cmd.Parameters.Add(":p_item_no", OracleDbType.Varchar2, 45).Value = r.ItemNo

                        cmd.Parameters.Add(":p_demand_qty", OracleDbType.Int64).Value = r.DemandQty ' NUMBER(10,0)
                        cmd.Parameters.Add(":p_demand_unit", OracleDbType.Varchar2, 4).Value = SafeVarchar(r.DemandUnit, 4)
                        cmd.Parameters.Add(":p_currency_code", OracleDbType.Varchar2, 3).Value = SafeVarchar(r.CurrencyCode, 3)
                        cmd.Parameters.Add(":p_ship_stock_location", OracleDbType.Varchar2, 25).Value = SafeVarchar(r.ShipStockLocation, 25)
                        cmd.Parameters.Add(":p_company_id", OracleDbType.Varchar2, 25).Value = SafeVarchar(r.CompanyId, 25)

                        cmd.Parameters.Add(":p_product_code", OracleDbType.Varchar2, 45).Value = SafeVarchar(r.ProductCode, 45)
                        cmd.Parameters.Add(":p_billing_standard", OracleDbType.Varchar2, 3).Value = SafeVarchar(r.BillingStandard, 3)
                        'cmd.Parameters.Add(":p_ship_process_type", OracleDbType.Char, 1).Value = NormalizeYN(r.ShipProcessType)
                        cmd.Parameters.Add(":p_ship_process_type", OracleDbType.Char, 1).Value = SafeVarchar(r.ShipProcessType, 1)
                        cmd.Parameters.Add(":p_delivery_instr_flag", OracleDbType.Char, 1).Value = NormalizeYN(r.DeliveryInstrFlag)

                        cmd.Parameters.Add(":p_order_no", OracleDbType.Varchar2, 45).Value = SafeVarchar(r.OrderNo, 45)
                        cmd.Parameters.Add(":p_remarks", OracleDbType.Varchar2, 45).Value = SafeVarchar(r.Remarks, 45)
                        cmd.Parameters.Add(":p_delivery_code", OracleDbType.Varchar2, 25).Value = SafeVarchar(r.DeliveryCode, 25)

                        cmd.Parameters.Add(":p_ship_date", OracleDbType.Date).Value = r.ShipDate
                        cmd.Parameters.Add(":p_transport_method", OracleDbType.Varchar2, 3).Value = SafeVarchar(r.TransportMethod, 3)
                        cmd.Parameters.Add(":p_ship_plan_date", OracleDbType.Date).Value = r.ShipPlanDate
                        cmd.Parameters.Add(":p_customer_order_line_no", OracleDbType.Varchar2, 2).Value = SafeVarchar(r.CustomerOrderLineNo, 2)

                        cmd.Parameters.Add(":p_pre_daily_order_qty", OracleDbType.Decimal).Value = r.PreDailyOrderQty
                        cmd.Parameters.Add(":p_pre_daily_delivery_date", OracleDbType.Date).Value = r.PreDailyDeliveryDate
                        cmd.Parameters.Add(":p_imp_file_id", OracleDbType.Int64).Value = r.ImpFileId ' NUMBER(10,0)

                        cmd.Parameters.Add(":p_order_type", OracleDbType.Int16).Value = r.OrderType       ' NUMBER(1,0)
                        cmd.Parameters.Add(":p_prorated_type", OracleDbType.Int16).Value = r.ProratedType    ' NUMBER(1,0)
                        cmd.Parameters.Add(":p_customer_info_type", OracleDbType.Varchar2, 50).Value = SafeVarchar(r.CustomerInfoType, 50)
                        cmd.Parameters.Add(":p_info_type", OracleDbType.Char, 1).Value = SafeVarchar(r.InfoType, 1)
                        cmd.Parameters.Add(":p_self_fcst_flag", OracleDbType.Char, 1).Value = NormalizeYN(r.SelfFcstFlag)
                        cmd.Parameters.Add(":p_self_fcst_delete_flag", OracleDbType.Char, 1).Value = NormalizeYN(r.SelfFcstDeleteFlag)

                        cmd.Parameters.Add(":p_reconcile_type", OracleDbType.Int16).Value = r.ReconcileType   ' NUMBER(1,0)
                        cmd.Parameters.Add(":p_imp_run_id", OracleDbType.Long).Value = r.ImpRunId
                        cmd.Parameters.Add(":p_status", OracleDbType.Varchar2, 20).Value = SafeVarchar(r.Status, 20)
                        cmd.Parameters.Add(":p_active_flag", OracleDbType.Char, 1).Value = NormalizeYN(r.ActiveFlag)

                        cmd.Parameters.Add(":p_created_at", OracleDbType.Date).Value = r.CreatedAt
                        cmd.Parameters.Add(":p_created_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(r.CreatedUserId, 9)
                        cmd.Parameters.Add(":p_created_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(r.CreatedPgId, 150)

                        cmd.Parameters.Add(":p_updated_at", OracleDbType.Date).Value = r.UpdatedAt
                        cmd.Parameters.Add(":p_updated_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(r.UpdatedUserId, 9)
                        cmd.Parameters.Add(":p_updated_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(r.UpdatedPgId, 150)
                        'Phase2
                        cmd.Parameters.Add(":p_order_time", OracleDbType.Decimal).Value = r.OrderTime
                        cmd.Parameters.Add(":p_sales_unit_price", OracleDbType.Decimal).Value = r.SalesUnitPrice
                        cmd.Parameters.Add(":p_usage_location", OracleDbType.Varchar2, 8).Value = SafeVarchar(r.UsageLocation, 45)
                        cmd.Parameters.Add(":p_production_category", OracleDbType.Varchar2, 45).Value = SafeVarchar(r.ProductionCategory, 45)
                        cmd.Parameters.Add(":p_container_no", OracleDbType.Varchar2, 45).Value = SafeVarchar(r.ContainerNo, 45)
                        cmd.Parameters.Add(":p_order_reason", OracleDbType.Varchar2, 45).Value = SafeVarchar(r.OrderReason, 45)
                        cmd.Parameters.Add(":p_customer_lot_no", OracleDbType.Varchar2, 45).Value = SafeVarchar(r.CustomerLotNo, 45)
#If CalenderType Then
                        cmd.Parameters.Add(":p_calender_type", OracleDbType.Varchar2, 9).Value = SafeVarchar(r.CalenderType, 9)
                        cmd.Parameters.Add(":p_expiry_date", OracleDbType.Date).Value = r.ExpiryDate
                        cmd.Parameters.Add(":p_effective_date", OracleDbType.Date).Value = r.EffectiveDate
#End If
                        ' Pharse2
                        If (type = OrdersTable.Orders) Then
                            cmd.Parameters.Add(":p_stra_order_qty", OracleDbType.Decimal).Value = r.StraOrderQty
                            cmd.Parameters.Add(":p_stra_ship_qty", OracleDbType.Decimal).Value = r.StraShipQty
                            cmd.Parameters.Add(":p_stra_order_backlog", OracleDbType.Decimal).Value = r.StraOrderBacklog

                            cmd.Parameters.Add(":p_delivery_time", OracleDbType.Decimal).Value = r.DeliveryTime
                            cmd.Parameters.Add(":p_container_capacity", OracleDbType.Decimal).Value = r.ContainerCapacity
                            cmd.Parameters.Add(":p_initial_flag", OracleDbType.Varchar2, 45).Value = SafeVarchar(r.InitialFlag, 45)
                            cmd.Parameters.Add(":p_target_reference_date_type", OracleDbType.Varchar2, 1).Value = SafeVarchar(r.TargetReferenceDateType, 1)
                            cmd.Parameters.Add(":p_target_reference_date", OracleDbType.Varchar2, 8).Value = SafeVarchar(r.TargetReferenceDate, 8)
                            cmd.Parameters.Add(":p_info_type_code", OracleDbType.Varchar2, 4).Value = SafeVarchar(r.InfoTypeCode, 4)

                            cmd.Parameters.Add(":p_delivery_type", OracleDbType.Varchar2, 5).Value = SafeVarchar(r.DeliveryType, 5)
                            cmd.Parameters.Add(":p_production_month_type", OracleDbType.Varchar2, 1).Value = SafeVarchar(r.ProductionMonthType, 1)
                        End If
                        cmd.ExecuteNonQuery()
                    Next

                End Using
            Catch e As OracleException
                errorMessage = "Number: " & e.Number & vbCrLf & "Message: " & e.Message
            Finally
            End Try
            Return errorMessage
        End Function

        ''' <summary>
        ''' OrdersStage Table から 条件でレコード抽出
        ''' </summary>
        ''' <param name="conn"></param>
        ''' <param name="tran"></param>
        ''' <param name="status"></param>
        ''' <param name="activeFlag"></param>
        ''' <param name="customerSettingId"></param>
        ''' <returns></returns>
        Public Function GetOrders(conn As OracleConnection, tran As OracleTransaction,
            Optional ByVal status As String = Nothing,
            Optional ByVal activeFlag As String = Nothing,
            Optional ByVal customerSettingId As Long? = Nothing,
            Optional ByVal orderId As Long? = Nothing,
            Optional ByVal shipScheduledDate As Date? = Nothing,
            Optional ByVal additionalConditions As String = Nothing
        ) As DataTable
            Return GetOrders(conn, tran, OrdersTable.Orders, status, activeFlag, customerSettingId, orderId, shipScheduledDate, additionalConditions)
        End Function

        ''' <summary>
        ''' OrdersStage Table から 条件でレコード抽出
        ''' </summary>
        ''' <param name="conn"></param>
        ''' <param name="tran"></param>
        ''' <param name="status"></param>
        ''' <param name="activeFlag"></param>
        ''' <param name="customerSettingId"></param>
        ''' <returns></returns>
        Public Function GetOrders(conn As OracleConnection, tran As OracleTransaction, type As OrdersTable,
            Optional ByVal status As String = Nothing,
            Optional ByVal activeFlag As String = Nothing,
            Optional ByVal customerSettingId As Long? = Nothing,
            Optional ByVal orderId As Long? = Nothing,
            Optional ByVal shipScheduledDate As Date? = Nothing,
            Optional ByVal additionalConditions As String = Nothing
        ) As DataTable

            Dim dt As New DataTable()
            Dim sb As New StringBuilder()
            Dim prm As New List(Of OracleParameter)()

            sb.AppendLine("SELECT * ")
            sb.AppendLine($"FROM {GetTableName(type)} ")
            sb.AppendLine("WHERE 1=1 ")

            If customerSettingId IsNot Nothing Then
                sb.AppendLine("AND customer_setting_id = :p_csid ")
                prm.Add(New OracleParameter(":p_csid", OracleDbType.Int64) With {.Value = customerSettingId})
            End If

            If orderId IsNot Nothing Then
                sb.AppendLine($"AND {GetIdName(type)} = :p_orderid ")
                prm.Add(New OracleParameter(":p_orderid", OracleDbType.Int64) With {.Value = orderId})
            End If

            If status IsNot Nothing Then
                'sb.AppendLine("AND UPPER(status) LIKE UPPER(:p_status) ESCAPE '\' ")
                sb.AppendLine(" AND status = :p_status ")
                prm.Add(New OracleParameter(":p_status", OracleDbType.Varchar2) With {.Value = status})
            End If

            If Not String.IsNullOrEmpty(activeFlag) Then
                sb.AppendLine("AND UPPER(active_flag) = :p_active ")
                'sb.AppendLine("active_flag = :p_active ")
                prm.Add(New OracleParameter(":p_active", OracleDbType.Char) With {.Value = activeFlag})
            End If

            If shipScheduledDate IsNot Nothing Then
                sb.AppendLine("AND UPPER(ship_scheduled_date) = :p_shipScheduledDate ")
                prm.Add(New OracleParameter(":p_shipScheduledDate", OracleDbType.Date) With {.Value = shipScheduledDate})
            End If

            If Not String.IsNullOrEmpty(additionalConditions) Then
                sb.AppendLine(additionalConditions)
            End If

            Using cmd As New OracleCommand(sb.ToString(), conn)
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                If prm.Count > 0 Then cmd.Parameters.AddRange(prm.ToArray())
                Using reader As OracleDataReader = cmd.ExecuteReader()
                    dt.Load(reader)
                End Using
            End Using

            Return dt
        End Function
        ''' <summary>
        ''' 指定の customer setting id list のレコードを抽出
        ''' </summary>
        ''' <param name="conn"></param>
        ''' <param name="tran"></param>
        ''' <param name="type"></param>
        ''' <param name="customerSettingIdList"></param>
        ''' <returns></returns>
        Public Function GetRegisteredOrders(conn As OracleConnection, tran As OracleTransaction, type As OrdersTable, customerSettingIdList As List(Of Long), Optional additionalParam As String = "") As DataTable

            Dim indexList = ""
            customerSettingIdList.ForEach(Sub(x) indexList &= $"{x},")
            Dim additionalConditions As String = $"AND customer_setting_id IN ({indexList.TrimEnd(","c)})  " + additionalParam

            Return GetOrders(conn, tran, type, additionalConditions:=additionalConditions)

        End Function
        ''' <summary>
        ''' customerSettingId と status で OrderStage レコードを削除する
        ''' R.sagisaka create
        ''' </summary>
        ''' <param name="conn"></param>
        ''' <param name="tran"></param>
        ''' <param name="customerSettingId"></param>
        ''' <param name="status"></param>
        ''' <returns></returns>
        Public Function Delete(conn As OracleConnection, tran As OracleTransaction,
                                Optional ByVal customerSettingId As Integer? = Nothing,
                                Optional ByVal demandQty As Long? = Nothing,
                                Optional ByVal status As String = Nothing) As String
            Return Delete(conn, tran, OrdersTable.Orders, customerSettingId, demandQty, status)
        End Function

        ''' <summary>
        ''' Table 全レコード削除
        ''' </summary>
        ''' <param name="conn"></param>
        ''' <param name="tran"></param>
        ''' <param name="type"></param>
        ''' <returns></returns>
        Public Function Delete(conn As OracleConnection, tran As OracleTransaction, type As OrdersTable) As String

            Dim errorMessage As String = ""
            Try
                Dim dt As New DataTable()
                Dim sb As New StringBuilder()
                Dim prm As New List(Of OracleParameter)()
                sb.AppendLine($"DELETE FROM {GetTableName(type)} ")
                'sb.AppendLine("TRUNCATE ")
                'sb.AppendLine($"TABLE {GetTableName(type)} ")
                Using cmd As New OracleCommand(sb.ToString(), conn)
                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text
                    If prm.Count > 0 Then cmd.Parameters.AddRange(prm.ToArray())
                    cmd.ExecuteNonQuery()
                End Using
            Catch e As OracleException
                errorMessage = "Number: " & e.Number & vbCrLf & "Message: " & e.Message
            End Try
            Return errorMessage

        End Function

        ''' <summary>
        ''' customerSettingId と status で OrderStage レコードを削除する
        ''' R.sagisaka create
        ''' </summary>
        ''' <param name="conn"></param>
        ''' <param name="tran"></param>
        ''' <param name="customerSettingId"></param>
        ''' <param name="status"></param>
        ''' <returns></returns>
        Public Function Delete(conn As OracleConnection, tran As OracleTransaction, type As OrdersTable,
                                Optional ByVal customerSettingId As Integer? = Nothing,
                                Optional ByVal demandQty As Long? = Nothing,
                                Optional ByVal status As String = Nothing) As String

            Dim errorMessage As String = ""
            Try
                Dim dt As New DataTable()
                Dim sb As New StringBuilder()
                sb.AppendLine("DELETE ")
                sb.AppendLine($"FROM {GetTableName(type)} ")
                sb.AppendLine("WHERE 1=1 ")
                Dim prm As New List(Of OracleParameter)()

                If customerSettingId IsNot Nothing Then
                    sb.AppendLine("AND customer_setting_id = :p_customerSettingId ")
                    prm.Add(New OracleParameter(":p_customerSettingId", OracleDbType.Int64) With {.Value = customerSettingId})
                End If
                If demandQty IsNot Nothing Then
                    sb.AppendLine("AND demand_Qty = :p_demandQty ")
                    prm.Add(New OracleParameter(":p_demandQty", OracleDbType.Int64) With {.Value = demandQty})
                End If
                If status IsNot Nothing Then
                    sb.AppendLine("AND UPPER(status) = :p_status ")
                    prm.Add(New OracleParameter(":p_status", OracleDbType.Varchar2) With {.Value = status})
                End If

                Using cmd As New OracleCommand(sb.ToString(), conn)
                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text
                    If prm.Count > 0 Then cmd.Parameters.AddRange(prm.ToArray())
                    cmd.ExecuteNonQuery()
                End Using

            Catch e As OracleException
                errorMessage = "Number: " & e.Number & vbCrLf & "Message: " & e.Message
            Finally
            End Try
            Return errorMessage

        End Function
        ''' <summary>
        ''' OrderStageRows 配列のUpdate OrderId で
        ''' </summary>
        ''' <param name="conn"></param>
        ''' <param name="tran"></param>
        ''' <param name="orderStageRows"></param>
        ''' <param name="status"></param>
        ''' <param name="impFileStageId"></param>
        ''' <param name="impFileId"></param>
        ''' <param name="impRunId"></param>
        ''' <param name="activeFlag"></param>
        ''' <param name="createdAt"></param>
        ''' <param name="createdUserId"></param>
        ''' <param name="createdPgId"></param>
        ''' <param name="updatedAt"></param>
        ''' <param name="updatedUserId"></param>
        ''' <param name="updatedPgId"></param>
        ''' <returns></returns>
        Public Function UpdateByOrderId(conn As OracleConnection, tran As OracleTransaction, type As OrdersTable, orderStageRows As List(Of OrdersStageRow),
                                Optional ByVal status As String = Nothing,
                                Optional ByVal impFileStageId As Long? = Nothing,
                                Optional ByVal impFileId As Long? = Nothing,
                                Optional ByVal impRunId As Long? = Nothing,
                                Optional ByVal activeFlag As String = Nothing,
                                Optional ByVal createdAt As Date? = Nothing,
                                Optional ByVal createdUserId As String = Nothing,
                                Optional ByVal createdPgId As String = Nothing,
                                Optional ByVal updatedAt As Date? = Nothing,
                                Optional ByVal updatedUserId As String = Nothing,
                                Optional ByVal updatedPgId As String = Nothing
                            ) As String
            Dim errors As String = ""
            For Each row In orderStageRows

                errors &= Update(conn, tran, type, kOrderId:=row.OrderId,
                                status:=status,
                                impFileStageId:=impFileStageId,
                                impFileId:=impFileId,
                                impRunId:=impRunId,
                                activeFlag:=activeFlag,
                                createdAt:=createdAt,
                                createdUserId:=createdUserId,
                                createdPgId:=createdPgId,
                                updatedAt:=updatedAt,
                                updatedUserId:=updatedUserId,
                                updatedPgId:=updatedPgId)
            Next
            Return errors

        End Function
        ''' <summary>
        ''' 一括 Update できる場合
        ''' </summary>
        ''' <param name="conn"></param>
        ''' <param name="tran"></param>
        ''' <param name="type"></param>
        ''' <param name="kOrderStageId"></param>
        ''' <param name="kOrderId"></param>
        ''' <param name="kCustomerSettingId"></param>
        ''' <param name="kDemandQty"></param>
        ''' <param name="kDemandStatus"></param>
        ''' <param name="kImpRunId"></param>
        ''' <param name="kStatus"></param>
        ''' <param name="kActiveFlag"></param>
        ''' <param name="kShipScheduledDate"></param>
        ''' <param name="kUserId"></param>
        ''' <param name="orderId"></param>
        ''' <param name="customerSettingId"></param>
        ''' <param name="demandQty"></param>
        ''' <param name="status"></param>
        ''' <param name="impFileStageId"></param>
        ''' <param name="impFileId"></param>
        ''' <param name="impRunId"></param>
        ''' <param name="activeFlag"></param>
        ''' <param name="shipScheduledDate"></param>
        ''' <param name="orderNo"></param>
        ''' <param name="shipPlanDate"></param>
        ''' <param name="createdAt"></param>
        ''' <param name="createdUserId"></param>
        ''' <param name="createdPgId"></param>
        ''' <param name="updatedAt"></param>
        ''' <param name="updatedUserId"></param>
        ''' <param name="updatedPgId"></param>
        ''' <returns></returns>
        Public Function Update(conn As OracleConnection, tran As OracleTransaction, type As OrdersTable,
                                Optional ByVal kOrderStageId As Long? = Nothing,
                                Optional ByVal kOrderId As Long? = Nothing,
                                Optional ByVal kCustomerSettingId As Integer? = Nothing,
                                Optional ByVal kDemandQty As Long? = Nothing,
                                Optional ByVal kDemandStatus As String = Nothing,
                                Optional ByVal kImpRunId As Long? = Nothing,
                                Optional ByVal kStatus As String = Nothing,
                                Optional ByVal kActiveFlag As String = Nothing,
                                Optional ByVal kShipScheduledDate As Date? = Nothing,
                                Optional ByVal kUserId As String = Nothing,
                                Optional ByVal orderId As Long? = Nothing,
                                Optional ByVal customerSettingId As Integer? = Nothing,
                                Optional ByVal demandQty As Long? = Nothing,
                                Optional ByVal status As String = Nothing,
                                Optional ByVal impFileStageId As Long? = Nothing,
                                Optional ByVal impFileId As Long? = Nothing,
                                Optional ByVal impRunId As Long? = Nothing,
                                Optional ByVal activeFlag As String = Nothing,
                                Optional ByVal shipScheduledDate As Date? = Nothing,
                                Optional ByVal orderNo As String = Nothing,
                                Optional ByVal shipPlanDate As Date? = Nothing,
                                Optional ByVal createdAt As Date? = Nothing,
                                Optional ByVal createdUserId As String = Nothing,
                                Optional ByVal createdPgId As String = Nothing,
                                Optional ByVal updatedAt As Date? = Nothing,
                                Optional ByVal updatedUserId As String = Nothing,
                                Optional ByVal updatedPgId As String = Nothing
                                ) As String
            Dim errorMessage As String = ""
            Try
                Dim dt As New DataTable()
                Dim sb As New StringBuilder()
                Dim prm As New List(Of OracleParameter)()
                sb.AppendLine($"UPDATE {GetTableName(type)} ")
                ' セット
                sb.AppendLine("SET ")
                If orderId IsNot Nothing Then
                    sb.AppendLine($" {GetIdName(type)} = :p_orderId, ")
                    prm.Add(New OracleParameter(":p_orderId", OracleDbType.Int64) With {.Value = orderId})
                End If
                If customerSettingId IsNot Nothing Then
                    sb.AppendLine(" customer_setting_id = :p_customerSettingId, ")
                    prm.Add(New OracleParameter(":p_customerSettingId", OracleDbType.Int64) With {.Value = customerSettingId})
                End If
                If demandQty IsNot Nothing Then
                    sb.AppendLine(" demand_qty = :p_demandQty, ")
                    prm.Add(New OracleParameter(":p_demandQty", OracleDbType.Int64) With {.Value = demandQty})
                End If

                If status IsNot Nothing Then
                    sb.AppendLine(" status = :p_status, ")
                    prm.Add(New OracleParameter(":p_status", OracleDbType.Varchar2) With {.Value = status})
                End If

                If impFileStageId IsNot Nothing Then
                    sb.AppendLine(" imp_file_stage_id = :p_impFileStageId, ")
                    prm.Add(New OracleParameter(":p_impFileStageId", OracleDbType.Int64) With {.Value = impFileStageId})
                End If

                If impFileId IsNot Nothing Then
                    sb.AppendLine(" imp_file_id = :p_impFileId, ")
                    prm.Add(New OracleParameter(":p_impFileId", OracleDbType.Int64) With {.Value = impFileId})
                End If

                If impRunId IsNot Nothing Then
                    sb.AppendLine(" imp_run_id = :p_impRunId, ")
                    prm.Add(New OracleParameter(":p_impRunId", OracleDbType.Long) With {.Value = impRunId})
                End If

                If activeFlag IsNot Nothing Then
                    sb.AppendLine(" active_flag = :p_activeFlag, ")
                    prm.Add(New OracleParameter(":p_activeFlag", OracleDbType.Varchar2) With {.Value = activeFlag})
                End If

                If createdAt IsNot Nothing Then
                    sb.AppendLine(" created_at = :p_createdAt, ")
                    prm.Add(New OracleParameter(":p_createdAt", OracleDbType.Date) With {.Value = createdAt})
                End If

                If createdUserId IsNot Nothing Then
                    sb.AppendLine(" created_user_id = :p_createdUserId, ")
                    prm.Add(New OracleParameter(":p_createdUserId", OracleDbType.Varchar2) With {.Value = createdUserId})
                End If

                If createdPgId IsNot Nothing Then
                    sb.AppendLine(" created_pg_id = :p_createdPgId, ")
                    prm.Add(New OracleParameter(":p_createdPgId", OracleDbType.Varchar2) With {.Value = createdPgId})
                End If

                If updatedAt IsNot Nothing Then
                    sb.AppendLine(" updated_at = :p_updatedAt, ")
                    prm.Add(New OracleParameter(":p_updatedAt", OracleDbType.Date) With {.Value = updatedAt})
                End If

                If updatedUserId IsNot Nothing Then
                    sb.AppendLine(" updated_user_id = :p_updatedUserId, ")
                    prm.Add(New OracleParameter(":p_updatedUserId", OracleDbType.Varchar2) With {.Value = updatedUserId})
                End If

                If updatedPgId IsNot Nothing Then
                    sb.AppendLine(" updated_pg_id = :p_updatedPgId, ")
                    prm.Add(New OracleParameter(":p_updatedPgId", OracleDbType.Varchar2) With {.Value = updatedPgId})
                End If

                If shipScheduledDate IsNot Nothing Then
                    sb.AppendLine(" ship_scheduled_date = :p_shipScheduledDate, ")
                    prm.Add(New OracleParameter(":p_shipScheduledDate", OracleDbType.Date) With {.Value = shipScheduledDate})
                End If

                If shipPlanDate IsNot Nothing Then
                    sb.AppendLine(" ship_plan_date = :p_shipPlanDate, ")
                    prm.Add(New OracleParameter(":p_shipPlanDate", OracleDbType.Date) With {.Value = shipPlanDate})
                End If

                ' 最後のカンマ削除
                If sb.Length > 0 Then
                    Dim startPos As Integer = Math.Max(0, sb.Length - 5)
                    sb.Replace(",", " ", startPos, sb.Length - startPos)
                End If

                sb.AppendLine(" WHERE 1=1 ")

                ' 絞り込み
                If kOrderStageId IsNot Nothing Then
                    sb.AppendLine("AND stage_id = :p_kOrderStageId ")
                    prm.Add(New OracleParameter(":p_kOrderStageId", OracleDbType.Int64) With {.Value = kOrderStageId})
                End If
                If kOrderId IsNot Nothing Then
                    sb.AppendLine($"AND {GetIdName(type)} = :p_kOrderId ")
                    prm.Add(New OracleParameter(":p_kOrderId", OracleDbType.Int64) With {.Value = kOrderId})
                End If

                If kCustomerSettingId IsNot Nothing Then
                    sb.AppendLine("AND customer_setting_id = :p_kCustomerSettingId ")
                    prm.Add(New OracleParameter(":p_kCustomerSettingId", OracleDbType.Int64) With {.Value = kCustomerSettingId})
                End If

                If kDemandQty IsNot Nothing Then
                    sb.AppendLine("AND demand_qty = :p_kDemandQty ")
                    prm.Add(New OracleParameter(":p_kDemandQty", OracleDbType.Int64) With {.Value = kDemandQty})
                End If

                If kDemandStatus IsNot Nothing Then
                    sb.AppendLine("AND demand_status = :p_kDemandStatus ")
                    prm.Add(New OracleParameter(":p_kDemandStatus", OracleDbType.Char, 1) With {.Value = kDemandStatus})
                End If

                If kImpRunId IsNot Nothing Then
                    sb.AppendLine("AND imp_run_id = :p_kImpRunId ")
                    prm.Add(New OracleParameter(":p_kImpRunId", OracleDbType.Int64) With {.Value = kImpRunId})
                End If

                If kStatus IsNot Nothing Then
                    sb.AppendLine("AND UPPER(status) = :p_kStatus ")
                    prm.Add(New OracleParameter(":p_kStatus", OracleDbType.Varchar2) With {.Value = kStatus})
                End If
                If kUserId IsNot Nothing Then
                    sb.AppendLine("AND UPPER(updated_user_Id) = :p_kUserId ")
                    prm.Add(New OracleParameter(":p_kUserId", OracleDbType.Varchar2) With {.Value = kUserId})
                End If
                If kActiveFlag IsNot Nothing Then
                    sb.AppendLine("AND UPPER(active_Flag) = :p_kActiveFlag ")
                    prm.Add(New OracleParameter(":p_kActiveFlag", OracleDbType.Varchar2) With {.Value = kActiveFlag})
                End If
                If kShipScheduledDate IsNot Nothing Then
                    sb.AppendLine("AND ship_scheduled_date = :p_kShipScheduledDate ")
                    prm.Add(New OracleParameter(":p_kShipScheduledDate", OracleDbType.Date) With {.Value = kShipScheduledDate})
                End If

                Using cmd As New OracleCommand(sb.ToString(), conn)
                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text
                    If prm.Count > 0 Then cmd.Parameters.AddRange(prm.ToArray())
                    cmd.ExecuteNonQuery()
                End Using

            Catch e As OracleException
                errorMessage = "Number: " & e.Number & vbCrLf & "Message: " & e.Message
            Finally
            End Try
            Return errorMessage
        End Function

        '''' <summary>
        '''' 一括 Update できる場合
        '''' </summary>
        '''' <param name="conn"></param>
        '''' <param name="tran"></param>
        '''' <param name="type"></param>
        '''' <param name="kOrderStageId"></param>
        '''' <param name="kOrderId"></param>
        '''' <param name="kCustomerSettingId"></param>
        '''' <param name="kDemandQty"></param>
        '''' <param name="kStatus"></param>
        '''' <param name="kActiveFlag"></param>
        '''' <param name="kShipScheduledDate"></param>
        '''' <param name="orderId"></param>
        '''' <param name="customerSettingId"></param>
        '''' <param name="demandQty"></param>
        '''' <param name="status"></param>
        '''' <param name="impFileStageId"></param>
        '''' <param name="impFileId"></param>
        '''' <param name="impRunId"></param>
        '''' <param name="activeFlag"></param>
        '''' <param name="shipScheduledDate"></param>
        '''' <param name="orderNo"></param>
        '''' <param name="ShipPlanDate"></param>
        '''' <param name="createdAt"></param>
        '''' <param name="createdUserId"></param>
        '''' <param name="createdPgId"></param>
        '''' <param name="updatedAt"></param>
        '''' <param name="updatedUserId"></param>
        '''' <param name="updatedPgId"></param>
        '''' <returns></returns>
        'Public Function Update(conn As OracleConnection, tran As OracleTransaction, type As OrdersTable,
        '                        Optional ByVal kOrderStageId As Long? = Nothing,
        '                        Optional ByVal kOrderId As Long? = Nothing,
        '                        Optional ByVal kCustomerSettingId As Integer? = Nothing,
        '                        Optional ByVal kDemandQty As Long? = Nothing,
        '                        Optional ByVal kStatus As String = Nothing,
        '                        Optional ByVal kActiveFlag As String = Nothing,
        '                        Optional ByVal kShipScheduledDate As Date? = Nothing,
        '                        Optional ByVal orderId As Long? = Nothing,
        '                        Optional ByVal customerSettingId As Integer? = Nothing,
        '                        Optional ByVal demandQty As Long? = Nothing,
        '                        Optional ByVal status As String = Nothing,
        '                        Optional ByVal impFileStageId As Long? = Nothing,
        '                        Optional ByVal impFileId As Long? = Nothing,
        '                        Optional ByVal impRunId As Long? = Nothing,
        '                        Optional ByVal activeFlag As String = Nothing,
        '                        Optional ByVal shipScheduledDate As Date? = Nothing,
        '                        Optional ByVal orderNo As String = Nothing,
        '                        Optional ByVal shipPlanDate As Date? = Nothing,
        '                        Optional ByVal createdAt As Date? = Nothing,
        '                        Optional ByVal createdUserId As String = Nothing,
        '                        Optional ByVal createdPgId As String = Nothing,
        '                        Optional ByVal updatedAt As Date? = Nothing,
        '                        Optional ByVal updatedUserId As String = Nothing,
        '                        Optional ByVal updatedPgId As String = Nothing
        '                        ) As String

        '    Dim errorMessage As String = ""
        '    Try
        '        Dim dt As New DataTable()
        '        Dim sb As New StringBuilder()
        '        Dim prm As New List(Of OracleParameter)()
        '        sb.AppendLine($"UPDATE {GetTableName(type)} ")
        '        ' セット
        '        sb.AppendLine($"SET ")

        '        If orderId IsNot Nothing Then
        '            sb.AppendLine($" {GetIdName(type)} = :p_orderId, ")
        '            prm.Add(New OracleParameter(":p_orderId", OracleDbType.Int64) With {.Value = orderId})
        '        End If
        '        If customerSettingId IsNot Nothing Then
        '            sb.AppendLine(" customer_setting_id = :p_customerSettingId, ")
        '            prm.Add(New OracleParameter(":p_customerSettingId", OracleDbType.Int64) With {.Value = customerSettingId})
        '        End If
        '        If demandQty IsNot Nothing Then
        '            sb.AppendLine(" demand_qty = :p_demandQty, ")
        '            prm.Add(New OracleParameter(":p_demandQty", OracleDbType.Int64) With {.Value = demandQty})
        '        End If

        '        If status IsNot Nothing Then
        '            sb.AppendLine(" status = :p_status, ")
        '            prm.Add(New OracleParameter(":p_status", OracleDbType.Varchar2) With {.Value = status})
        '        End If

        '        If impFileStageId IsNot Nothing Then
        '            sb.AppendLine(" imp_file_stage_id = :p_impFileStageId, ")
        '            prm.Add(New OracleParameter(":p_impFileStageId", OracleDbType.Int64) With {.Value = impFileStageId})
        '        End If

        '        If impFileId IsNot Nothing Then
        '            sb.AppendLine(" imp_file_id = :p_impFileId, ")
        '            prm.Add(New OracleParameter(":p_impFileId", OracleDbType.Int64) With {.Value = impFileId})
        '        End If

        '        If impRunId IsNot Nothing Then
        '            sb.AppendLine(" imp_run_id = :p_impRunId, ")
        '            prm.Add(New OracleParameter(":p_impRunId", OracleDbType.Long) With {.Value = impRunId})
        '        End If

        '        If activeFlag IsNot Nothing Then
        '            sb.AppendLine(" active_flag = :p_activeFlag, ")
        '            prm.Add(New OracleParameter(":p_activeFlag", OracleDbType.Varchar2) With {.Value = activeFlag})
        '        End If

        '        If createdAt IsNot Nothing Then
        '            sb.AppendLine(" created_at = :p_createdAt, ")
        '            prm.Add(New OracleParameter(":p_createdAt", OracleDbType.Date) With {.Value = createdAt})
        '        End If

        '        If createdUserId IsNot Nothing Then
        '            sb.AppendLine(" created_user_id = :p_createdUserId, ")
        '            prm.Add(New OracleParameter(":p_createdUserId", OracleDbType.Varchar2) With {.Value = createdUserId})
        '        End If

        '        If createdPgId IsNot Nothing Then
        '            sb.AppendLine(" created_pg_id = :p_createdPgId, ")
        '            prm.Add(New OracleParameter(":p_createdPgId", OracleDbType.Varchar2) With {.Value = createdPgId})
        '        End If

        '        If updatedAt IsNot Nothing Then
        '            sb.AppendLine(" updated_at = :p_updatedAt, ")
        '            prm.Add(New OracleParameter(":p_updatedAt", OracleDbType.Date) With {.Value = updatedAt})
        '        End If

        '        If updatedUserId IsNot Nothing Then
        '            sb.AppendLine(" updated_user_id = :p_updatedUserId, ")
        '            prm.Add(New OracleParameter(":p_updatedUserId", OracleDbType.Varchar2) With {.Value = updatedUserId})
        '        End If

        '        If updatedPgId IsNot Nothing Then
        '            sb.AppendLine(" updated_pg_id = :p_updatedPgId, ")
        '            prm.Add(New OracleParameter(":p_updatedPgId", OracleDbType.Varchar2) With {.Value = updatedPgId})
        '        End If

        '        If shipScheduledDate IsNot Nothing Then
        '            sb.AppendLine(" ship_scheduled_date = :p_shipScheduledDate, ")
        '            prm.Add(New OracleParameter(":p_shipScheduledDate", OracleDbType.Date) With {.Value = shipScheduledDate})
        '        End If

        '        If shipPlanDate IsNot Nothing Then
        '            sb.AppendLine(" ship_plan_date = :p_shipPlanDate, ")
        '            prm.Add(New OracleParameter(":p_shipPlanDate", OracleDbType.Date) With {.Value = shipPlanDate})
        '        End If

        '        ' 最後のカンマ削除
        '        If sb.Length > 0 Then
        '            Dim startPos As Integer = Math.Max(0, sb.Length - 5)
        '            sb.Replace(",", " ", startPos, sb.Length - startPos)
        '        End If

        '        sb.AppendLine(" WHERE 1=1 ")

        '        ' 絞り込み
        '        If kOrderStageId IsNot Nothing Then
        '            sb.AppendLine("AND stage_id = :p_kOrderStageId ")
        '            prm.Add(New OracleParameter(":p_kOrderStageId", OracleDbType.Int64) With {.Value = kOrderStageId})
        '        End If
        '        If kOrderId IsNot Nothing Then
        '            sb.AppendLine($"AND {GetIdName(type)} = :p_kOrderId ")
        '            prm.Add(New OracleParameter(":p_kOrderId", OracleDbType.Int64) With {.Value = kOrderId})
        '        End If

        '        If kCustomerSettingId IsNot Nothing Then
        '            sb.AppendLine("AND customer_setting_id = :p_kCustomerSettingId ")
        '            prm.Add(New OracleParameter(":p_kCustomerSettingId", OracleDbType.Int64) With {.Value = kCustomerSettingId})
        '        End If

        '        If kDemandQty IsNot Nothing Then
        '            sb.AppendLine("AND demand_qty = :p_kDemandQty ")
        '            prm.Add(New OracleParameter(":p_kDemandQty", OracleDbType.Int64) With {.Value = kDemandQty})
        '        End If

        '        If kStatus IsNot Nothing Then
        '            sb.AppendLine("AND UPPER(status) = :p_kStatus ")
        '            prm.Add(New OracleParameter(":p_kStatus", OracleDbType.Varchar2) With {.Value = kStatus})
        '        End If
        '        If kActiveFlag IsNot Nothing Then
        '            sb.AppendLine("AND UPPER(active_Flag) = :p_kActiveFlag ")
        '            prm.Add(New OracleParameter(":p_kActiveFlag", OracleDbType.Varchar2) With {.Value = kActiveFlag})
        '        End If
        '        If kShipScheduledDate IsNot Nothing Then
        '            sb.AppendLine("AND ship_scheduled_date = :p_kShipScheduledDate ")
        '            prm.Add(New OracleParameter(":p_kShipScheduledDate", OracleDbType.Date) With {.Value = kShipScheduledDate})
        '        End If

        '        Using cmd As New OracleCommand(sb.ToString(), conn)
        '            cmd.BindByName = True
        '            cmd.CommandType = CommandType.Text
        '            If prm.Count > 0 Then cmd.Parameters.AddRange(prm.ToArray())
        '            cmd.ExecuteNonQuery()
        '        End Using

        '    Catch e As OracleException
        '        errorMessage = "Number: " & e.Number & vbCrLf & "Message: " & e.Message
        '    Finally
        '    End Try
        '    Return errorMessage

        'End Function

        ''' <summary>
        ''' 納期設定
        ''' Order の id より
        ''' </summary>
        ''' <param name="conn"></param>
        ''' <param name="tran"></param>
        ''' <param name="orderId"></param>
        ''' <param name="shipScheduledDate"></param>
        ''' <param name="shipDate"></param>
        ''' <param name="shipPlanDate"></param>
        ''' <param name="dueDate"></param>
        ''' <param name="status"></param>
        ''' <param name="updatedAt"></param>
        ''' <param name="updatedUserId"></param>
        ''' <param name="updatedPgId"></param>
        ''' <returns></returns>
        Public Function UpdateDeadline(conn As OracleConnection, tran As OracleTransaction,
                                        Optional orderId As Integer? = Nothing,
                                        Optional shipScheduledDate As Date? = Nothing,
                                        Optional shipDate As Date? = Nothing,
                                        Optional shipPlanDate As Date? = Nothing,
                                        Optional dueDate As Date? = Nothing,
                                        Optional status As String = Nothing,
                                        Optional updatedAt As Date? = Nothing,
                                        Optional updatedUserId As String = Nothing,
                                        Optional updatedPgId As String = Nothing,
                                        Optional createdUserID As String = Nothing
                                        ) As String

            Return UpdateDeadline(conn, tran, OrdersTable.Orders, orderId, shipScheduledDate, shipDate, shipPlanDate, dueDate, status, updatedAt, updatedUserId, updatedPgId, createdUserID)

        End Function

        ''' <summary>
        ''' Order の id より
        ''' </summary>
        ''' <param name="conn"></param>
        ''' <param name="tran"></param>
        ''' <param name="type"></param>
        ''' <param name="orderId"></param>
        ''' <param name="shipScheduledDate"></param>
        ''' <param name="shipDate"></param>
        ''' <param name="shipPlanDate"></param>
        ''' <param name="dueDate"></param>
        ''' <param name="status"></param>
        ''' <param name="updatedAt"></param>
        ''' <param name="updatedUserId"></param>
        ''' <param name="updatedPgId"></param>
        ''' <returns></returns>
        Public Function UpdateDeadline(conn As OracleConnection, tran As OracleTransaction, type As OrdersTable,
                                        Optional orderId As Integer? = Nothing,
                                        Optional shipScheduledDate As Date? = Nothing,
                                        Optional shipDate As Date? = Nothing,
                                        Optional shipPlanDate As Date? = Nothing,
                                        Optional dueDate As Date? = Nothing,
                                        Optional status As String = Nothing,
                                        Optional updatedAt As Date? = Nothing,
                                        Optional updatedUserId As String = Nothing,
                                        Optional updatedPgId As String = Nothing,
                                        Optional createdUserID As String = Nothing
                                        ) As String

            ' SHIP_SCHEDULED_DATE(出荷予定日)
            ' SHIP_DATE(出荷日)
            ' STATUS(ステータス)
            ' UPDATED_AT(更新日時)
            ' UPDATED_USER_ID(更新ユーザーID)
            ' UPDATED_PG_ID(更新プログラムID)
            ' CUSTOMER_SETTING_ID(取引先設定ID)
            Dim errorMessage = ""
            Try
                Dim sb As New StringBuilder()
                Dim prm As New List(Of OracleParameter)()

                sb.AppendLine($"UPDATE {GetTableName(type)} ")
                sb.AppendLine("SET ")

                If shipScheduledDate IsNot Nothing Then
                    sb.AppendLine("ship_scheduled_date = :p_ship_scheduled_date, ")
                    prm.Add(New OracleParameter(":p_ship_scheduled_date", OracleDbType.Date) With {.Value = shipScheduledDate})
                End If
                If shipDate IsNot Nothing Then
                    sb.AppendLine("ship_date = :p_ship_date, ")
                    prm.Add(New OracleParameter(":p_ship_date", OracleDbType.Date) With {.Value = shipDate})
                End If
                If shipPlanDate IsNot Nothing Then
                    sb.AppendLine("ship_plan_date = :p_ship_plan_date, ")
                    prm.Add(New OracleParameter(":p_ship_plan_date", OracleDbType.Date) With {.Value = shipPlanDate})
                End If
                If status IsNot Nothing Then
                    sb.AppendLine("status = :p_status, ")
                    prm.Add(New OracleParameter(":p_status", OracleDbType.Varchar2) With {.Value = status})
                End If
                If updatedAt IsNot Nothing Then
                    sb.AppendLine("updated_at = :p_updated_at, ")
                    prm.Add(New OracleParameter(":p_updated_at", OracleDbType.Date) With {.Value = updatedAt})
                End If
                If dueDate IsNot Nothing Then
                    sb.AppendLine("due_date = :p_due_date, ")
                    prm.Add(New OracleParameter(":p_due_date", OracleDbType.Date) With {.Value = dueDate})
                End If
                If updatedUserId IsNot Nothing Then
                    sb.AppendLine("updated_user_id = :p_updated_user_id, ")
                    prm.Add(New OracleParameter(":p_updated_user_id", OracleDbType.Varchar2) With {.Value = updatedUserId})
                End If
                If updatedPgId IsNot Nothing Then
                    sb.AppendLine("updated_pg_id = :p_updated_pg_id, ")
                    prm.Add(New OracleParameter(":p_updated_pg_id", OracleDbType.Varchar2) With {.Value = updatedPgId})
                End If

                If createdUserID IsNot Nothing Then
                    sb.AppendLine("created_user_id = :p_created_user_id, ")
                    prm.Add(New OracleParameter(":p_created_user_id", OracleDbType.Varchar2) With {.Value = createdUserID})
                End If

                ' 最後のカンマ削除
                If sb.Length > 0 Then
                    Dim startPos As Integer = Math.Max(0, sb.Length - 5)
                    sb.Replace(",", " ", startPos, sb.Length - startPos)
                End If

                If orderId IsNot Nothing Then
                    sb.AppendLine($"WHERE {GetIdName(type)} = :p_orderid ")
                    prm.Add(New OracleParameter(":p_orderid", OracleDbType.Int64) With {.Value = orderId})
                End If

                Using cmd As New OracleCommand(sb.ToString(), conn)
                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text
                    If prm.Count > 0 Then cmd.Parameters.AddRange(prm.ToArray())
                    cmd.ExecuteNonQuery()
                End Using

            Catch e As OracleException
                errorMessage = "Number: " & e.Number & vbCrLf & "Message: " & e.Message
            Finally
            End Try
            Return errorMessage
        End Function

        ''' <summary>
        ''' DataRow to class
        ''' R.sagisaka create
        ''' </summary>
        ''' <param name="dt"></param>
        ''' <returns></returns>
        Public Function ToClass(dt As DataRow) As OrdersStageRow

            If dt Is Nothing Then
                Return Nothing
            End If
            Dim osr = New OrdersStageRow

            If (dt.Table.Columns.Contains("order_id")) Then
                osr.OrderId = If(dt.Field(Of Long?)("order_id"), 0)
                'osr.OrderId = dt.Field(Of Long)("order_id")
            ElseIf (dt.Table.Columns.Contains("prod_plan_id")) Then
                osr.OrderId = If(dt.Field(Of Long?)("prod_plan_id"), 0)
                'osr.OrderId = dt.Field(Of Long)("prod_plan_id")
            End If
            osr.CustomerSettingId = If(dt.Field(Of Long?)("customer_setting_id"), 0)
            'osr.CustomerSettingId = dt.Field(Of Long?)("customer_setting_id")
            osr.CustomerCode = dt.Field(Of String)("customer_code")
            osr.BillingTo = dt.Field(Of String)("billing_to")
            osr.CustomerOrderNo = dt.Field(Of String)("customer_order_no")
            osr.DemandStatus = dt.Field(Of String)("demand_status")
            osr.ShipTo = dt.Field(Of String)("ship_to")
            osr.CustomerItemNo = dt.Field(Of String)("customer_item_no")
            osr.ItemNo = dt.Field(Of String)("item_no")
            osr.DemandUnit = dt.Field(Of String)("demand_unit")
            osr.CurrencyCode = dt.Field(Of String)("currency_code")
            osr.ShipStockLocation = dt.Field(Of String)("ship_stock_location")
            osr.CompanyId = dt.Field(Of String)("company_id")
            osr.ProductCode = dt.Field(Of String)("product_code")
            osr.BillingStandard = dt.Field(Of String)("billing_standard")
            osr.ShipProcessType = dt.Field(Of String)("ship_process_type")
            osr.DeliveryInstrFlag = dt.Field(Of String)("delivery_instr_flag")
            osr.OrderNo = dt.Field(Of String)("order_no")
            osr.Remarks = dt.Field(Of String)("remarks")
            osr.DeliveryCode = dt.Field(Of String)("delivery_code")
            osr.TransportMethod = dt.Field(Of String)("transport_method")
            osr.CustomerOrderLineNo = dt.Field(Of String)("customer_order_line_no")
            If (osr.CustomerOrderLineNo Is Nothing) Then
                osr.CustomerOrderLineNo = "0"
            End If
            osr.CustomerInfoType = dt.Field(Of String)("customer_info_type")
            osr.InfoType = dt.Field(Of String)("info_type")
            osr.SelfFcstFlag = dt.Field(Of String)("self_fcst_flag")
            osr.SelfFcstDeleteFlag = dt.Field(Of String)("self_fcst_delete_flag")
            osr.ImpRunId = If(dt.Field(Of Long?)("imp_run_id"), 0)
            'osr.ImpRunId = dt.Field(Of Long)("imp_run_id")
            osr.Status = dt.Field(Of String)("status")
            osr.ActiveFlag = dt.Field(Of String)("active_flag")
#If CalenderType Then
            osr.CalenderType = dt.Field(Of String)("calender_type")
#End If
            ' ====== 数値系 ======
            osr.DemandQty = If(dt.Field(Of Long?)("demand_qty"), 0)
            'osr.DemandQty = dt.Field(Of Long?)("demand_qty")
            osr.TotalShipQty = If(dt.Field(Of Decimal?)("total_ship_qty"), 0)
            'osr.TotalShipQty = dt.Field(Of Decimal?)("total_ship_qty")
            osr.PreDailyOrderQty = If(dt.Field(Of Decimal?)("pre_daily_order_qty"), 0)
            'osr.PreDailyOrderQty = dt.Field(Of Decimal?)("pre_daily_order_qty")
            osr.ImpFileId = If(dt.Field(Of Long?)("imp_file_id"), 0)
            'osr.ImpFileId = dt.Field(Of Long?)("imp_file_id")
            osr.OrderType = If(dt.Field(Of Int16?)("order_type"), 0)
            'osr.OrderType = dt.Field(Of Int16?)("order_type")
            osr.ProratedType = If(dt.Field(Of Int16?)("prorated_type"), 0)
            'osr.ProratedType = dt.Field(Of Int16?)("prorated_type")
            osr.ReconcileType = If(dt.Field(Of Int16?)("reconcile_type"), 0)
            'osr.ReconcileType = dt.Field(Of Int16?)("reconcile_type")
            ' Pharse2 
            If (dt.Table.Columns.Contains("order_id")) Then
                osr.StraOrderQty = If(dt.Field(Of Decimal?)("stra_order_qty"), 0)
                'osr.StraOrderQty = dt.Field(Of Decimal?)("stra_order_qty")
                osr.StraShipQty = If(dt.Field(Of Decimal?)("stra_ship_qty"), 0)
                'osr.StraShipQty = dt.Field(Of Decimal?)("stra_ship_qty")
                osr.StraOrderBacklog = If(dt.Field(Of Decimal?)("stra_order_backlog"), 0)
                'osr.StraOrderBacklog = dt.Field(Of Decimal?)("stra_order_backlog")

                'Pharse2 Suzuki
                osr.TargetReferenceDateType = dt.Field(Of String)("target_reference_date_type")
                osr.TargetReferenceDate = dt.Field(Of String)("target_reference_date")
                osr.InfoTypeCode = dt.Field(Of String)("info_type_code")

                osr.DeliveryType = dt.Field(Of String)("delivery_type")
                osr.ProductionMonthType = dt.Field(Of String)("production_month_type")
            End If
            'Pharse2 Suzuki
            osr.DeliveryTime = If(dt.Field(Of Decimal?)("delivery_time"), 0)
            osr.ContainerCapacity = If(dt.Field(Of Decimal?)("container_capacity"), 0)
            osr.InitialFlag = dt.Field(Of String)("initial_flag")

            'Phase2
            osr.OrderTime = If(dt.Field(Of Decimal?)("order_time"), 0)
            osr.SalesUnitPrice = If(dt.Field(Of Decimal?)("sales_unit_price"), 0)
            osr.UsageLocation = dt.Field(Of String)("usage_location")
            osr.ProductionCategory = dt.Field(Of String)("production_category")
            osr.ContainerNo = dt.Field(Of String)("container_no")
            osr.OrderReason = dt.Field(Of String)("order_reason")
            osr.CustomerLotNo = dt.Field(Of String)("customer_lot_no")
            ' ====== 日付系 ======
            osr.OrderDate = dt.Field(Of Date?)("order_date")
            osr.DueDate = dt.Field(Of Date?)("due_date")
            osr.ShipScheduledDate = dt.Field(Of Date?)("ship_scheduled_date")
            osr.ShipDate = dt.Field(Of Date?)("ship_date")
            osr.ShipPlanDate = dt.Field(Of Date?)("ship_plan_date")
            osr.PreDailyDeliveryDate = dt.Field(Of Date?)("pre_daily_delivery_date")
#If CalenderType Then
            osr.ExpiryDate = dt.Field(Of Date?)("expiry_date")
            osr.EffectiveDate = dt.Field(Of Date?)("effective_date")
#End If
            ' 監査系
            osr.CreatedAt = dt.Field(Of DateTime?)("created_at")
            osr.CreatedUserId = dt.Field(Of String)("created_user_id")
            osr.CreatedPgId = dt.Field(Of String)("created_pg_id")
            osr.UpdatedAt = dt.Field(Of DateTime?)("updated_at")
            osr.UpdatedUserId = dt.Field(Of String)("updated_user_id")
            osr.UpdatedPgId = dt.Field(Of String)("updated_pg_id")
            ' Stage 固有
            osr.StageId = If(dt.Field(Of Long?)("stage_id"), 0)
            'osr.StageId = dt.Field(Of Long?)("stage_id")
            osr.ImpFilesStageId = If(dt.Field(Of Long?)("imp_file_stage_id"), 0)
            'osr.ImpFilesStageId = dt.Field(Of Long?)("imp_file_stage_id")

            Return osr

        End Function
        ''' <summary>
        ''' Order_stage の order_type の件数を取得する
        ''' </summary>
        ''' <param name="conn"></param>
        ''' <param name="tran"></param>
        ''' <returns></returns>
        Public Function GetOrderTypeCounts(conn As OracleConnection, tran As OracleTransaction, type As OrdersTable) As (count1 As Integer, count2 As Integer, count3 As Integer, count4 As Integer)
            '' 接続文字列（環境に合わせて変更してください）
            'Dim connString As String = "User Id=ユーザー名;Password=パスワード;Data Source=ホスト名:1521/サービス名;"

            ' 実行するSQL
            Dim sql As String = $"
            SELECT
                COUNT(CASE WHEN order_type = 1 THEN 1 END) AS cnt_type1,
                COUNT(CASE WHEN order_type = 2 THEN 1 END) AS cnt_type2,
                COUNT(CASE WHEN order_type = 3 THEN 1 END) AS cnt_type3,
                COUNT(CASE WHEN SELF_FCST_FLAG = 'Y' THEN 1 END) AS cnt_type4
            FROM
                {GetTableName(type)} "

            Dim count1 As Integer = 0
            Dim count2 As Integer = 0
            Dim count3 As Integer = 0
            Dim count4 As Integer = 0

            'Using conn As New OracleConnection(connString)
            Using cmd As New OracleCommand(sql, conn)
                Try
                    'conn.Open()

                    Using reader As OracleDataReader = cmd.ExecuteReader()
                        If reader.Read() Then
                            ' それぞれの件数を取得
                            count1 = Convert.ToInt32(reader("cnt_type1"))
                            count2 = Convert.ToInt32(reader("cnt_type2"))
                            count3 = Convert.ToInt32(reader("cnt_type3"))
                            count4 = Convert.ToInt32(reader("cnt_type4"))

                            ' 結果の確認（例：コンソール出力）
                            'Console.WriteLine($"order_type 1: {count1} 件")
                            'Console.WriteLine($"order_type 2: {count2} 件")
                            'Console.WriteLine($"order_type 3: {count3} 件")
                        End If
                    End Using

                Catch ex As Exception
                    ' エラー処理
                    Console.WriteLine("エラーが発生しました: " & ex.Message)
                End Try
            End Using
            'End Using
            Return (count1, count2, count3, count4)
        End Function
        ''' <summary>
        ''' DataTable to class
        ''' R.sagisaka create
        ''' </summary>
        ''' <param name="dt"></param>
        ''' <returns></returns>
        Public Function ToClass(dt As DataTable) As List(Of OrdersStageRow)

            Dim osrs = New List(Of OrdersStageRow)()

            For Each dtRow In dt.Rows
                osrs.Add(ToClass(dtRow))
            Next

            Return osrs
        End Function

        ''' <summary>
        ''' DataTable to class
        ''' R.sagisaka create
        ''' </summary>
        ''' <param name="dt"></param>
        ''' <returns></returns>
        Public Function ToClass(dt As IEnumerable(Of DataRow)) As List(Of OrdersStageRow)

            Dim osrs = New List(Of OrdersStageRow)()

            For Each dtRow In dt
                osrs.Add(ToClass(dtRow))
            Next

            Return osrs
        End Function

        '2026/03/26 酒井 st


        ''' <summary>
        ''' 受注ワークを削除する
        ''' </summary>
        ''' <param name="tran">トランザクション</param>
        ''' <param name="CustomerSettingId">処理中の取引先設定ID</param>
        ''' <param name="FolderType">処理中のフォルダ区分 1:内示2:確定3:納入指示4:混在</param>
        Public Sub DeleteRange(ByVal tran As OracleTransaction, ByVal CustomerSettingId As Long, ByVal FolderType As Long)

            'Dim pCustomerSettingId As String = If(String.IsNullOrWhiteSpace(CustomerSettingId), Nothing, CustomerSettingId.Trim())
            'If CustomerSettingId <= 0 Then
            '    Return
            'End If
            Dim Where As String = ""

            Select Case FolderType
                Case 1
                    Where = "AND order_type = 1"
                Case 2
                    Where = "AND order_type = 2"
                Case 3
                    Where = "AND order_type = 3"
                Case 4
                    Where = ""
            End Select

            Dim sql As String = $"
                         DELETE FROM orders_stage 
                         WHERE 1=1 
                         {Where}
                         AND customer_setting_id = :p_customer_setting_id"



            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text

                cmd.Parameters.Clear()
                cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = CustomerSettingId
                'cmd.Parameters.Add(":p_folder_type", OracleDbType.Int32).Value = FolderType
                cmd.ExecuteNonQuery()

            End Using

        End Sub

        ''' <summary>
        ''' 分割区分を取得する
        ''' </summary>
        ''' <param name="customerSettingId">処理中の取引先設定ID</param>
        ''' <param name="FolderType">処理中のフォルダタイプ</param>
        ''' <param name="Code">取得内容</param>
        ''' <param name="errorMessage">エラーメッセージ</param>
        Public Function GetProratedType(ByVal CustomerSettingId As Long, ByVal FolderType As Long, ByRef Code As Integer, ByRef errorMessage As String) As Boolean

            Code = 1
            errorMessage = String.Empty

            Const sql As String =
                            " SELECT prorated_type FROM imp_rule_mst " &
                            " WHERE 1=1 " &
                            " AND customer_setting_id = :p_customer_setting_id " &
                            " AND folder_type = :p_folder_type "

            Using conn As New OracleConnection(_connectionString)
                conn.Open()
                Using cmd As New OracleCommand(sql, conn)

                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text

                    cmd.Parameters.Clear()
                    cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = CustomerSettingId
                    cmd.Parameters.Add(":p_folder_type", OracleDbType.Int64).Value = FolderType

                    Dim hitCount As Integer = 0
                    Dim tempCode As Integer = 0

                    Using reader As OracleDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            hitCount += 1
                            If hitCount = 1 Then
                                tempCode = Convert.ToInt16(reader("prorated_type"))
                            End If
                            If hitCount > 1 Then Exit While
                        End While
                    End Using

                    ' 件数判定
                    If hitCount = 0 Then
                        errorMessage = "分割区分が取得できません。"
                        Return False
                    ElseIf hitCount > 1 Then
                        errorMessage = "分割区分が複数件取得されました。"
                        Return False
                    End If


                    ' 正常終了
                    Code = tempCode
                    Return True

                End Using
            End Using

        End Function

        ''' <summary>
        ''' 通貨コードを取得する
        ''' </summary>
        ''' <param name="CustomerCode">処理中の取引先コード</param>
        ''' <param name="Code">取得内容</param>
        ''' <param name="errorMessage">エラーメッセージ</param>
        Public Function GetCurrencyCode(ByVal CustomerCode As String, ByRef Code As String, ByRef errorMessage As String) As Boolean

            Dim pCustomerCode As String = If(String.IsNullOrWhiteSpace(CustomerCode), Nothing, CustomerCode.Trim())
            'Code = Nothing
            Code = ""
            errorMessage = String.Empty

            Const sql As String =
                        " SELECT fcurr FROM sectm " &
                        " WHERE fsectcd = :p_customer_code "

            Using conn As New OracleConnection(_connectionString)
                conn.Open()
                Using cmd As New OracleCommand(sql, conn)

                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text

                    cmd.Parameters.Clear()
                    cmd.Parameters.Add(":p_customer_code", OracleDbType.Varchar2, 25).Value = SafeVarchar(pCustomerCode, 25)

                    Dim hitCount As Integer = 0
                    Dim tempCode As String = Nothing

                    Using reader As OracleDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            hitCount += 1
                            If hitCount = 1 Then
                                tempCode = Convert.ToString(reader("fcurr"))
                            End If
                            If hitCount > 1 Then Exit While
                        End While
                    End Using

                    ' 件数判定
                    If hitCount = 0 Then
                        errorMessage = "通貨コードが取得できません。"
                        Return False
                    ElseIf hitCount > 1 Then
                        errorMessage = "通貨コードが複数件取得されました。"
                        Return False
                    End If


                    ' 正常終了
                    Code = tempCode
                    Return True

                End Using
            End Using

        End Function

        ''' <summary>
        ''' 製品コード(品目No)を取得する
        ''' </summary>
        ''' <param name="CustomerCode">処理中の取引先コード</param>
        ''' <param name="CustomerItemNo">処理中の客先品目No</param>
        ''' <param name="ProductCode">処理中の製品コード</param>
        ''' <param name="itemNo">取得内容</param>
        ''' <param name="errorMessage">エラーメッセージ</param>
        Public Function GetProductCode(ByVal CustomerCode As String, ByRef CustomerItemNo As String, ByRef ProductCode As String, ByRef itemNo As String, ByRef errorMessage As String) As Boolean

            Dim pCustomerCode As String = If(String.IsNullOrWhiteSpace(CustomerCode), Nothing, CustomerCode.Trim())
            Dim pCustomerItemNo As String = If(String.IsNullOrWhiteSpace(CustomerItemNo), Nothing, CustomerItemNo.Trim())
            Dim pProductCode As String = If(String.IsNullOrWhiteSpace(ProductCode), Nothing, ProductCode.Trim())

            'Code = Nothing
            itemNo = ""
            errorMessage = String.Empty

            Dim curSelect As String = ""
            Dim curWhere As String = ""
            Dim type As Integer = 0

            If pCustomerItemNo <> "" AndAlso pProductCode <> "" Then
                '1.客先品目No有り、製品コード有りの場合
                type = 1

                curWhere = " AND fcustcd = :p_customer_code " &
                           " AND fcustitemno = :p_customer_item_no" &
                           " AND fprdcd = :pProductCode"

            ElseIf pCustomerItemNo <> "" AndAlso pProductCode = "" Then
                '2.客先品目No有り、製品コード無しの場合
                type = 2

                curWhere = " AND fcustcd = :p_customer_code " &
                           " AND fcustitemno = :p_customer_item_no"

            ElseIf pCustomerItemNo = "" AndAlso pProductCode <> "" Then
                '3.客先品目No無し、製品コード有りの場合
                type = 3

                curWhere = " AND fcustcd = :p_customer_code " &
                           " AND fprdcd = :pProductCode"

            Else
                '4.客先品目Noも製品コードも無しの場合
                errorMessage = "品目No及び製品コードが取得できません。"
                Return False
            End If

            Dim cursql As String = $"
                         SELECT
                              fprdcd,fcustitemno
                         FROM prdslsodrm
                        WHERE 1=1
                            {curWhere}
                            "

            Using conn As New OracleConnection(_connectionString)
                conn.Open()
                Using cmd As New OracleCommand(cursql, conn)

                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text

                    cmd.Parameters.Clear()
                    cmd.Parameters.Add(":p_customer_code", OracleDbType.Varchar2, 25).Value = SafeVarchar(pCustomerCode, 25)
                    cmd.Parameters.Add(":p_customer_item_no", OracleDbType.Varchar2, 45).Value = SafeVarchar2Length(pCustomerItemNo, 45)
                    cmd.Parameters.Add(":pProductCode", OracleDbType.Varchar2, 25).Value = SafeVarchar(pProductCode, 45)

                    Dim hitCount As Integer = 0
                    Dim fprdcd As String = Nothing
                    Dim fcustitemno As String = Nothing

                    Using reader As OracleDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            hitCount += 1
                            If hitCount = 1 Then
                                fprdcd = Convert.ToString(reader("fprdcd"))
                                fcustitemno = Convert.ToString(reader("fcustitemno"))
                            End If
                            If hitCount > 1 Then Exit While
                        End While
                    End Using

                    ' 件数判定
                    If hitCount = 0 Then
                        '結果が0件
                        If type <> 3 Then
                            errorMessage = "品目No及び製品コードが取得できません。"
                            Return False
                        Else
                            errorMessage = "客先品目No及び品目Noが取得できません。"
                            Return False
                        End If
                    ElseIf hitCount = 1 Then
                        '結果が1件
                        If type = 1 Then
                            '1.客先品目No有り、製品コード有りの場合
                            itemNo = fprdcd
                            Return True
                        ElseIf type = 2 Then
                            '2.客先品目No有り、製品コード無しの場合
                            itemNo = fprdcd
                            ProductCode = fprdcd
                            Return True
                        ElseIf type = 3 Then
                            '3.客先品目No無し、製品コード有りの場合
                            If fcustitemno <> "" Then
                                ' 客先品目Noが取得できれば正常終了
                                itemNo = fprdcd
                                CustomerItemNo = fcustitemno
                                Return True
                            Else
                                errorMessage = "客先品目No及び品目Noが取得できません。"
                                Return False
                            End If
                        End If
                    ElseIf hitCount > 1 Then
                        '結果が複数件
                        If type = 1 Then
                            '1.客先品目No有り、製品コード有りの場合
                            ' 正常終了
                            itemNo = ProductCode    '製品コードを品目コードへセット
                            Return True
                        ElseIf type = 2 Then
                            '2.客先品目No有り、製品コード無しの場合
                            errorMessage = "製品受注基準マスタが複数件取得されました。"
                            Return False
                        ElseIf type = 3 Then
                            '3.客先品目No無し、製品コード有りの場合
                            errorMessage = "製品受注基準マスタが複数件取得されました。"
                            Return False
                        End If
                    End If

                    Return False

                End Using
            End Using

        End Function

        ''' <summary>
        ''' PC(プロフィットセンター)マスタを一括取得し、メモリキャッシュを作成する
        ''' </summary>
        ''' <returns>Key: 品目No, Value: PCコード の辞書</returns>
        Public Function CreateProfitCenterCache() As Dictionary(Of String, String)
            Dim cache As New Dictionary(Of String, String)()

            Const sql As String =
                        " SELECT fvreckey, fusrstr1 FROM usrdeffldf WHERE ftableid = 'ITEMM' "

            Using conn As New OracleConnection(_connectionString)
                conn.Open()
                Using cmd As New OracleCommand(sql, conn)
                    Using reader As OracleDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            Dim fvreckey As String = Convert.ToString(reader("fvreckey"))
                            Dim fusrstr1 As String = Convert.ToString(reader("fusrstr1"))

                            Dim key As String = If(fvreckey Is Nothing, "", fvreckey.Trim())

                            If Not cache.ContainsKey(key) Then
                                cache(key) = fusrstr1
                            End If
                        End While
                    End Using
                End Using
            End Using
            Return cache
        End Function

        ''' <summary>
        ''' 品目NoからPC(プロフィットセンター)を取得する
        ''' </summary>
        ''' <param name="itemNo">処理中の品目No</param>
        ''' <param name="Code">取得内容</param>
        ''' <param name="errorMessage">エラーメッセージ</param>
        Public Function GetProfitCenter(ByVal itemNo As String, ByRef Code As String, ByRef errorMessage As String) As Boolean

            Dim pItemNo As String = If(String.IsNullOrWhiteSpace(itemNo), Nothing, itemNo.Trim())
            'Code = Nothing
            Code = ""
            errorMessage = String.Empty

            Const sql As String =
                        " SELECT fusrstr1 FROM usrdeffldf " &
                        " WHERE ftableid = 'ITEMM' AND fvreckey = :p_item_no "

            Using conn As New OracleConnection(_connectionString)
                conn.Open()
                Using cmd As New OracleCommand(sql, conn)

                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text

                    cmd.Parameters.Clear()
                    cmd.Parameters.Add(":p_item_no", OracleDbType.Varchar2, 45).Value = SafeVarchar(pItemNo, 45)

                    Dim hitCount As Integer = 0
                    Dim tempCode As String = Nothing

                    Using reader As OracleDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            hitCount += 1
                            If hitCount = 1 Then
                                tempCode = Convert.ToString(reader("fusrstr1"))
                            End If
                            If hitCount > 1 Then Exit While
                        End While
                    End Using

                    ' 件数判定
                    If hitCount = 0 Then
                        errorMessage = "PCが取得できません。"
                        Return False
                    ElseIf hitCount > 1 Then
                        errorMessage = "PCが複数件取得されました。"
                        Return False
                    End If


                    ' 正常終了
                    Code = tempCode
                    Return True

                End Using
            End Using

        End Function

        ''' <summary>
        ''' 品目NoからPC(プロフィットセンター)を取得する (メモリキャッシュ利用版)
        ''' </summary>
        ''' <param name="pcCache">事前に作成したPCマスタのキャッシュ</param>
        ''' <param name="itemNo">処理中の品目No</param>
        ''' <param name="Code">取得内容</param>
        ''' <param name="errorMessage">エラーメッセージ</param>
        Public Function GetProfitCenter3(ByVal pcCache As Dictionary(Of String, String), ByVal itemNo As String, ByRef Code As String, ByRef errorMessage As String) As Boolean

            Dim pItemNo As String = If(String.IsNullOrWhiteSpace(itemNo), "", itemNo.Trim())
            Code = ""
            errorMessage = String.Empty

            ' キャッシュから該当の品目Noを検索
            If pcCache.ContainsKey(pItemNo) Then
                Code = pcCache(pItemNo)

                ' コードが空の場合のエラーハンドリングが必要なら適宜追加
                If String.IsNullOrWhiteSpace(Code) Then
                    errorMessage = "PCが設定されていません。"
                    Return False
                End If

                Return True
            Else
                errorMessage = "PCが取得できません。"
                Return False
            End If

        End Function

        ''' <summary>
        ''' 取引先設定IDからPC(プロフィットセンター)を取得する
        ''' </summary>
        ''' <param name="customerSettingId">処理中の取引先設定ID</param>
        ''' <param name="Code">取得内容</param>
        ''' <param name="errorMessage">エラーメッセージ</param>
        Public Function GetProfitCenterFromCSM(ByVal CustomerSettingId As String, ByRef Code As String, ByRef errorMessage As String) As Boolean

            Code = ""
            errorMessage = String.Empty

            Const sql As String =
                        " SELECT profit_center FROM customer_setting_mst " &
                        " WHERE 1=1 " &
                        " AND customer_setting_id = :p_customer_setting_id " &
                        " AND active_flag = 'Y' "

            Using conn As New OracleConnection(_connectionString)
                conn.Open()
                Using cmd As New OracleCommand(sql, conn)

                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text

                    cmd.Parameters.Clear()
                    cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = CustomerSettingId

                    Dim hitCount As Integer = 0
                    Dim tempCode As String = Nothing

                    Using reader As OracleDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            hitCount += 1
                            If hitCount = 1 Then
                                tempCode = Convert.ToString(reader("profit_center"))
                            End If
                            If hitCount > 1 Then Exit While
                        End While
                    End Using

                    ' 件数判定
                    If hitCount = 0 Then
                        errorMessage = "PCが取得できません。"
                        Return False
                    ElseIf hitCount > 1 Then
                        errorMessage = "PCが複数件取得されました。"
                        Return False
                    End If


                    ' 正常終了
                    Code = tempCode
                    Return True

                End Using
            End Using

        End Function

        ''' <summary>
        ''' 製品コード(品目No)を取得する スズキ特殊処理用
        ''' </summary>
        ''' <param name="CustomerCode">処理中の取引先コード</param>
        ''' <param name="CustomerItemNo">処理中の客先品目No</param>
        ''' <param name="infoCode">スズキ情報区分コード</param>
        ''' <param name="itemNo">取得内容</param>
        ''' <param name="errorMessage">エラーメッセージ</param>
        Public Function GetProductCode1(ByVal CustomerCode As String, ByRef CustomerItemNo As String, ByVal infoCode As String, ByRef itemNo As String, ByRef errorMessage As String) As Boolean

            Dim pCustomerCode As String = If(String.IsNullOrWhiteSpace(CustomerCode), Nothing, CustomerCode.Trim())
            Dim pCustomerItemNo As String = If(String.IsNullOrWhiteSpace(CustomerItemNo), Nothing, CustomerItemNo.Trim())

            Dim isZSuffix As Boolean = {"6604", "6624", "6634", "663N", "663S", "664T"}.Contains(infoCode)

            'Code = Nothing
            itemNo = ""
            errorMessage = String.Empty

            Dim sql As String =
                " SELECT fprdcd,fcustitemno FROM prdslsodrm " &
                " WHERE 1=1 " &
                " AND fcustcd = :p_customer_code " &
                " AND TRIM(fcustitemno) = :p_customer_item_no "

            If isZSuffix Then
                sql &= " AND UPPER(TRIM(fprdcd)) LIKE '%Z' "
            Else
                sql &= " AND UPPER(TRIM(fprdcd)) NOT LIKE '%Z' "
            End If

            Using conn As New OracleConnection(_connectionString)
                conn.Open()
                Using cmd As New OracleCommand(sql, conn)

                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text

                    cmd.Parameters.Clear()
                    cmd.Parameters.Add(":p_customer_code", OracleDbType.Varchar2, 25).Value = SafeVarchar(pCustomerCode, 25)
                    cmd.Parameters.Add(":p_customer_item_no", OracleDbType.Varchar2, 45).Value = SafeVarchar2Length(pCustomerItemNo, 45)

                    Dim hitCount As Integer = 0
                    Dim fprdcd As String = Nothing
                    Dim fcustitemno As String = Nothing

                    Using reader As OracleDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            hitCount += 1
                            If hitCount = 1 Then
                                fprdcd = Convert.ToString(reader("fprdcd"))
                                fcustitemno = Convert.ToString(reader("fcustitemno"))
                            End If
                            If hitCount > 1 Then Exit While
                        End While
                    End Using

                    ' 件数判定
                    If hitCount = 0 Then
                        '結果が0件
                        errorMessage = "品目No及び製品コードが取得できません。"
                        ''Debug用
                        'errorMessage = "品目No及び製品コードが取得できません。" & "品目No:" & pCustomerItemNo & " (Debug用)"

                        'Return False
                    ElseIf hitCount = 1 Then
                        '結果が1件
                        itemNo = fprdcd
                        CustomerItemNo = fcustitemno
                        Return True
                    ElseIf hitCount > 1 Then
                        '結果が複数件
                        errorMessage = "製品受注基準マスタが複数件取得されました。"
                        'Return False
                    End If

                End Using
            End Using

            Return False

        End Function

        ''' <summary>
        ''' 製品コード(品目No)を取得する    ヤマハ特殊処理用
        ''' </summary>
        ''' <param name="CustomerCode">処理中の取引先コード</param>
        ''' <param name="CustomerItemNo">処理中の客先品目No</param>
        ''' <param name="Status">ステータス 2=試作品</param>
        ''' <param name="itemNo">取得内容</param>
        ''' <param name="errorMessage">エラーメッセージ</param>
        Public Function GetProductCode2(ByVal CustomerCode As String, ByRef CustomerItemNo As String, ByVal Status As String, ByRef itemNo As String, ByRef errorMessage As String) As Boolean

            Dim pCustomerCode As String = If(String.IsNullOrWhiteSpace(CustomerCode), Nothing, CustomerCode.Trim())
            Dim pCustomerItemNo As String = If(String.IsNullOrWhiteSpace(CustomerItemNo), Nothing, CustomerItemNo.Trim())

            Dim PatternList As New List(Of String)()

            Select Case CustomerCode
                Case "5384"
                    ' YMPC(ヤマハモーターパワープロダクツ)
                    PatternList.AddRange({"3-5-2", "5-5"})
                Case "5952"
                    ' YEJP(ヤマハ発動機 遠州森町工場)
                    PatternList.AddRange({"3-5-2", "5-5-2-2", "4-5-2", "3-5-5", "3-11", "5-5"})
                Case "5977"
                    ' YMC(ヤマハ発動機)
                    PatternList.AddRange({"3-5-2", "5-5"})
            End Select

            'Code = Nothing
            itemNo = ""
            errorMessage = String.Empty

            ' 引数のパターンリストが空、または件数が0の場合はエラー
            If PatternList Is Nothing OrElse PatternList.Count = 0 Then
                errorMessage = "変換パターンリストが指定されていません。"
                Return False
            End If

            Dim orgCustomerItemNo As String = pCustomerItemNo

            'パターンの数だけループ処理
            For Each currentPattern As String In PatternList

                pCustomerItemNo = orgCustomerItemNo
                '客先品目Noにハイフォンをつける
                pCustomerItemNo = FormatByCostmerItemNo(pCustomerItemNo, currentPattern)

                'Dim sql As String =
                '        " SELECT fprdcd,fcustitemno FROM prdslsodrm " &
                '        " WHERE 1=1 " &
                '        " AND fcustcd = :p_customer_code " &
                '        " AND fcustitemno = :p_customer_item_no "
                Dim sql As String =
                        " SELECT fprdcd,fcustitemno FROM prdslsodrm " &
                        " WHERE 1=1 " &
                        " AND fcustcd = :p_customer_code " &
                        " AND TRIM(fcustitemno) = :p_customer_item_no "

                'ステータスが2の場合は、試作品なので品目Noの末尾がSのレコードが対象
                If Status IsNot Nothing AndAlso Status = "2" Then
                    sql &= " AND fprdcd LIKE '%S' "
                Else
                    sql &= " AND fprdcd NOT LIKE '%S' "
                End If

                Using conn As New OracleConnection(_connectionString)
                    conn.Open()
                    Using cmd As New OracleCommand(sql, conn)

                        cmd.BindByName = True
                        cmd.CommandType = CommandType.Text

                        cmd.Parameters.Clear()
                        cmd.Parameters.Add(":p_customer_code", OracleDbType.Varchar2, 25).Value = SafeVarchar(pCustomerCode, 25)
                        cmd.Parameters.Add(":p_customer_item_no", OracleDbType.Varchar2, 45).Value = SafeVarchar2Length(pCustomerItemNo, 45)

                        Dim hitCount As Integer = 0
                        Dim fprdcd As String = Nothing
                        Dim fcustitemno As String = Nothing

                        Using reader As OracleDataReader = cmd.ExecuteReader()
                            While reader.Read()
                                hitCount += 1
                                If hitCount = 1 Then
                                    fprdcd = Convert.ToString(reader("fprdcd"))
                                    fcustitemno = Convert.ToString(reader("fcustitemno"))
                                End If
                                If hitCount > 1 Then Exit While
                            End While
                        End Using

                        ' 件数判定
                        If hitCount = 0 Then
                            '結果が0件
                            errorMessage = "品目No及び製品コードが取得できません。"
                            ''Debug用
                            'errorMessage = "品目No及び製品コードが取得できません。" & "品目No:" & orgCustomerItemNo & " (Debug用)"

                            'Return False
                        ElseIf hitCount = 1 Then
                            '結果が1件
                            itemNo = fprdcd
                            CustomerItemNo = fcustitemno
                            Return True
                        ElseIf hitCount > 1 Then
                            '結果が複数件
                            errorMessage = "製品受注基準マスタが複数件取得されました。"
                            'Return False
                        End If

                    End Using
                End Using

            Next

            Return False

        End Function

        ''' <summary>
        ''' 指定した取引先の製品受注基準マスタを一括取得し、メモリキャッシュ（辞書）を作成
        ''' </summary>
        ''' <param name="customerCode">対象の取引先コード</param>
        ''' <returns>Key: 客先品目No(Trim済), Value: Tuple(製品コード, 客先品目No生の文字列)のリスト</returns>
        Public Function CreateProductMasterCache(ByVal customerCode As String) As Dictionary(Of String, List(Of ProductCacheData))
            Dim cache As New Dictionary(Of String, List(Of ProductCacheData))()

            Dim sql As String =
                    " SELECT fprdcd, fcustitemno FROM prdslsodrm " &
                    " WHERE fcustcd = :p_customer_code "

            Using conn As New OracleConnection(_connectionString)
                conn.Open()
                Using cmd As New OracleCommand(sql, conn)
                    cmd.BindByName = True
                    cmd.Parameters.Add(":p_customer_code", OracleDbType.Varchar2, 25).Value = customerCode

                    Using reader As OracleDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            Dim fprdcd As String = Convert.ToString(reader("fprdcd"))
                            Dim fcustitemno As String = Convert.ToString(reader("fcustitemno"))

                            ' 検索キーはTrimした客先品目Noにする
                            Dim key As String = If(fcustitemno Is Nothing, "", fcustitemno.Trim())

                            If Not cache.ContainsKey(key) Then
                                cache(key) = New List(Of ProductCacheData)()
                            End If

                            ' Tupleの代わりに専用クラスを使用
                            cache(key).Add(New ProductCacheData With {
                        .ProductCode = fprdcd,
                        .CustomerItemNo = fcustitemno
                    })
                        End While
                    End Using
                End Using
            End Using

            Return cache

        End Function

        ''' <summary>
        ''' 製品コード(品目No)およびPC(プロフィットセンター)を一括取得する
        ''' </summary>
        ''' <param name="productCache">製品コードのキャッシュ</param>
        ''' <param name="CustomerCode">処理中の取引先コード</param>
        ''' <param name="CustomerItemNo">処理中の客先品目No</param>
        ''' <param name="Status">ステータス 2=試作品</param>
        ''' <param name="itemNo">取得した製品コード(品目No)</param>
        ''' <param name="errorMessage">エラーメッセージ</param>
        Public Function GetProductCode3(ByVal productCache As Dictionary(Of String, List(Of ProductCacheData)),
                                ByVal CustomerCode As String,
                                ByRef CustomerItemNo As String,
                                ByVal Status As String,
                                ByRef itemNo As String,
                                ByRef errorMessage As String) As Boolean

            Dim pCustomerCode As String = If(String.IsNullOrWhiteSpace(CustomerCode), Nothing, CustomerCode.Trim())
            Dim pCustomerItemNo As String = If(String.IsNullOrWhiteSpace(CustomerItemNo), Nothing, CustomerItemNo.Trim())

            itemNo = ""
            errorMessage = String.Empty

            If String.IsNullOrEmpty(pCustomerItemNo) Then
                errorMessage = "客先品目Noが指定されていません。"
                Return False
            End If

            ' 検索候補のリスト作成
            Dim searchCandidates As New List(Of String)()

            '先頭に加工前の客先品目Noをセット(既にハイフン付与済みの客先品目Noも検索候補に入れる)
            'searchCandidates.Add(pCustomerItemNo)

            Dim PatternList As New List(Of String)()

            Select Case CustomerCode
                Case "5384"
                    PatternList.AddRange({"3-5-2", "5-5"})
                Case "5952"
                    PatternList.AddRange({"3-5-2", "5-5-2-2", "4-5-2", "3-5-5", "3-11", "5-5"})
                Case "5977"
                    PatternList.AddRange({"3-5-2", "5-5"})
            End Select

            If PatternList Is Nothing OrElse PatternList.Count = 0 Then
                errorMessage = "変換パターンリストが指定されていません。"
                Return False
            End If

            For Each currentPattern As String In PatternList
                ' 客先品目Noにハイフォンをつける
                Dim formatted As String = FormatByCostmerItemNo(pCustomerItemNo, currentPattern)
                If Not searchCandidates.Contains(formatted) Then
                    searchCandidates.Add(formatted)
                End If
            Next

            'Dim orgCustomerItemNo As String = pCustomerItemNo

            ' パターンの数だけループ処理
            'For Each currentPattern As String In PatternList
            For Each candidateItemNo As String In searchCandidates
                'pCustomerItemNo = orgCustomerItemNo
                '' 客先品目Noにハイフォンをつける
                'pCustomerItemNo = FormatByCostmerItemNo(pCustomerItemNo, currentPattern)

                ' キャッシュ内に該当の客先品目Noが存在するか確認
                If productCache.ContainsKey(candidateItemNo) Then
                    Dim matchedRecords = productCache(candidateItemNo)

                    ' ステータス判定 (2: 試作品は末尾'S'、それ以外は'S'以外)
                    Dim targetRecords As IEnumerable(Of ProductCacheData)
                    If Status IsNot Nothing AndAlso Status = "2" Then
                        targetRecords = matchedRecords.Where(Function(r) r.ProductCode IsNot Nothing AndAlso r.ProductCode.EndsWith("S"))
                    Else
                        targetRecords = matchedRecords.Where(Function(r) r.ProductCode IsNot Nothing AndAlso Not r.ProductCode.EndsWith("S"))
                    End If

                    Dim hitCount As Integer = targetRecords.Count()

                    ' 件数判定
                    If hitCount = 1 Then
                        ' 結果が1件
                        Dim hitData = targetRecords.First()
                        itemNo = hitData.ProductCode           ' 専用クラスのプロパティを指定
                        CustomerItemNo = hitData.CustomerItemNo
                        Return True
                    ElseIf hitCount > 1 Then
                        ' 結果が複数件
                        errorMessage = "製品受注基準マスタが複数件取得されました。"
                        Return False
                    End If
                End If
            Next

            ' すべてのパターンを試しても取得できなかった場合
            errorMessage = "品目No及び製品コードが取得できません。"
            Return False

        End Function

        ''' <summary>
        ''' 需要単位を取得する
        ''' </summary>
        ''' <param name="ProductCode">処理中の製品コード</param>
        ''' <param name="Code">取得内容</param>
        ''' <param name="errorMessage">エラーメッセージ</param>
        Public Function GetDemandUnit(ByVal ProductCode As String, ByRef Code As String, ByRef errorMessage As String) As Boolean

            Dim pProductCode As String = If(String.IsNullOrWhiteSpace(ProductCode), Nothing, ProductCode.Trim())
            'Code = Nothing
            Code = ""
            errorMessage = String.Empty

            Const sql As String =
                        " SELECT funit FROM itemm " &
                        " WHERE fitemno = :p_product_code "

            Using conn As New OracleConnection(_connectionString)
                conn.Open()
                Using cmd As New OracleCommand(sql, conn)

                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text

                    cmd.Parameters.Clear()
                    cmd.Parameters.Add(":p_product_code", OracleDbType.Varchar2, 45).Value = SafeVarchar(pProductCode, 45)

                    Dim hitCount As Integer = 0
                    Dim tempCode As String = Nothing

                    Using reader As OracleDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            hitCount += 1
                            If hitCount = 1 Then
                                tempCode = Convert.ToString(reader("funit"))
                            End If
                            If hitCount > 1 Then Exit While
                        End While
                    End Using

                    ' 件数判定
                    If hitCount = 0 Then
                        errorMessage = "需要単位が取得できません。"
                        Return False
                    ElseIf hitCount > 1 Then
                        errorMessage = "需要単位が複数件取得されました。"
                        Return False
                    End If


                    ' 正常終了
                    Code = tempCode
                    Return True

                End Using
            End Using

        End Function

        ''' <summary>
        ''' 出荷在庫場所を取得する
        ''' </summary>
        ''' <param name="ProductCode">処理中の製品コード</param>
        ''' <param name="Code">取得内容</param>
        ''' <param name="errorMessage">エラーメッセージ</param>
        Public Function GetShipStockLocation(ByVal ProductCode As String, ByRef Code As String, ByRef errorMessage As String) As Boolean

            Dim pProductCode As String = If(String.IsNullOrWhiteSpace(ProductCode), Nothing, ProductCode.Trim())

            'Code = Nothing
            Code = ""
            errorMessage = String.Empty

            Const sql As String =
                        " SELECT fprmwhcd FROM itemm " &
                        " WHERE fitemno = :p_product_code "

            Using conn As New OracleConnection(_connectionString)
                conn.Open()
                Using cmd As New OracleCommand(sql, conn)

                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text

                    cmd.Parameters.Clear()
                    cmd.Parameters.Add(":p_product_code", OracleDbType.Varchar2, 45).Value = SafeVarchar(pProductCode, 45)

                    Dim hitCount As Integer = 0
                    Dim tempCode As String = Nothing

                    Using reader As OracleDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            hitCount += 1
                            If hitCount = 1 Then
                                tempCode = Convert.ToString(reader("fprmwhcd"))
                            End If
                            If hitCount > 1 Then Exit While
                        End While
                    End Using

                    ' 件数判定
                    If hitCount = 0 Then
                        errorMessage = "出荷在庫場所が取得できません。"
                        Return False
                    ElseIf hitCount > 1 Then
                        errorMessage = "出荷在庫場所が複数件取得されました。"
                        Return False
                    End If


                    ' 正常終了
                    Code = tempCode
                    Return True

                End Using
            End Using

        End Function

        ''' <summary>
        ''' 需要単位と出荷在庫場所を取得する
        ''' </summary>
        ''' <param name="ProductCode">処理中の製品コード</param>
        ''' <param name="Code">取得内容</param>
        ''' ''' <param name="Code2">取得内容2</param>
        ''' <param name="errorMessage">エラーメッセージ</param>
        Public Function GetDemandUnitAndShipStockLocation(ByVal ProductCode As String, ByRef Code As String, ByRef Code2 As String, ByRef errorMessage As String) As Boolean

            Dim pProductCode As String = If(String.IsNullOrWhiteSpace(ProductCode), Nothing, ProductCode.Trim())

            'Code = Nothing
            Code = ""
            Code2 = ""
            errorMessage = String.Empty

            Const sql As String =
                        " SELECT funit,fprmwhcd FROM itemm " &
                        " WHERE fitemno = :p_product_code "

            Using conn As New OracleConnection(_connectionString)
                conn.Open()
                Using cmd As New OracleCommand(sql, conn)

                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text

                    cmd.Parameters.Clear()
                    cmd.Parameters.Add(":p_product_code", OracleDbType.Varchar2, 45).Value = SafeVarchar(pProductCode, 45)

                    Dim hitCount As Integer = 0
                    Dim tempCode As String = Nothing
                    Dim tempCode2 As String = Nothing

                    Using reader As OracleDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            hitCount += 1
                            If hitCount = 1 Then
                                tempCode = Convert.ToString(reader("funit"))
                                tempCode2 = Convert.ToString(reader("fprmwhcd"))
                            End If
                            If hitCount > 1 Then Exit While
                        End While
                    End Using

                    ' 件数判定
                    If hitCount = 0 Then
                        errorMessage = "需要単位または出荷在庫場所が取得できません。"
                        Return False
                    ElseIf hitCount > 1 Then
                        errorMessage = "需要単位または出荷在庫場所が複数件取得されました。"
                        Return False
                    End If

                    ' 正常終了
                    Code = tempCode
                    Return True

                End Using
            End Using

        End Function
        ''' <summary>
        ''' 有効日と失効日を取得する
        ''' </summary>
        ''' <param name="ProductCode"></param>
        ''' <param name="ExpiryDate"></param>
        ''' <param name="EffectiveDate"></param>
        ''' <param name="errorMessage"></param>
        ''' <returns></returns>
        Public Function GetExpiryEffectiveDate(ByVal ProductCode As String, ByRef ExpiryDate As Date?, ByRef EffectiveDate As Date?, ByRef errorMessage As String) As Boolean

            Dim pProductCode As String = If(String.IsNullOrWhiteSpace(ProductCode), Nothing, ProductCode.Trim())

            ExpiryDate = Nothing
            EffectiveDate = Nothing
            errorMessage = String.Empty

            Const sql As String =
                        " SELECT fvaliddte,finvaliddte FROM itemm " &
                        " WHERE fitemno = :p_product_code "

            Using conn As New OracleConnection(_connectionString)
                conn.Open()
                Using cmd As New OracleCommand(sql, conn)

                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text

                    cmd.Parameters.Clear()
                    cmd.Parameters.Add(":p_product_code", OracleDbType.Varchar2, 45).Value = SafeVarchar(pProductCode, 45)

                    Dim hitCount As Integer = 0
                    Dim tempDate As Date = Nothing
                    Dim tempDate2 As Date = Nothing

                    Using reader As OracleDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            hitCount += 1
                            If hitCount = 1 Then
                                tempDate = reader("fvaliddte")
                                tempDate2 = reader("finvaliddte")
                            End If
                            If hitCount > 1 Then Exit While
                        End While
                    End Using
                    ' 件数判定
                    If hitCount = 0 Then
                        errorMessage = "有効日または失効日が取得できません。"
                        Return False
                    ElseIf hitCount > 1 Then
                        errorMessage = "有効日または失効日が複数件取得されました。"
                        Return False
                    End If
                    ' 正常終了
                    ExpiryDate = tempDate
                    EffectiveDate = tempDate2

                    Return True

                End Using
            End Using

        End Function

        ''' ''' <summary>
        ''' 情報区分を取得する
        ''' </summary>
        ''' <param name="customerSettingId">処理中の取引先設定ID</param>
        ''' <param name="CustomerInfoType">処理中の取引先情報区分</param>
        ''' <param name="Code">取得内容</param>
        ''' <param name="errorMessage">エラーメッセージ</param>
        Public Function GetInfoType(ByVal CustomerSettingId As Long, ByVal CustomerInfoType As String, ByRef Code As String, ByRef errorMessage As String) As Boolean

            Dim pCustomerInfoType As String = If(String.IsNullOrWhiteSpace(CustomerInfoType), Nothing, CustomerInfoType.Trim())
            ''Code = Nothing
            Code = ""
            Code = ""
            errorMessage = String.Empty

            Const sql As String =
                            " SELECT info_type FROM info_type_mst " &
                            " WHERE 1=1 " &
                            " AND customer_setting_id = :p_customer_setting_id " &
                            " AND customer_info_type = :p_customer_info_type "

            Using conn As New OracleConnection(_connectionString)
                conn.Open()
                Using cmd As New OracleCommand(sql, conn)

                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text

                    cmd.Parameters.Clear()
                    cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = CustomerSettingId
                    cmd.Parameters.Add(":p_customer_info_type", OracleDbType.Varchar2, 50).Value = SafeVarchar(pCustomerInfoType, 50)

                    Dim hitCount As Integer = 0
                    Dim tempCode As String = Nothing

                    Using reader As OracleDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            hitCount += 1
                            If hitCount = 1 Then
                                tempCode = Convert.ToString(reader("info_type"))
                            End If
                            If hitCount > 1 Then Exit While
                        End While
                    End Using

                    ' 件数判定
                    If hitCount = 0 Then
                        errorMessage = "情報区分が取得できません。"
                        Return False
                    ElseIf hitCount > 1 Then
                        errorMessage = "情報区分が複数件取得されました。"
                        Return False
                    End If


                    ' 正常終了
                    Code = tempCode
                    Return True

                End Using
            End Using

        End Function

        ''' ''' <summary>
        ''' 消込条件区分を取得する
        ''' </summary>
        ''' <param name="customerSettingId">処理中の取引先設定ID</param>
        ''' <param name="FolderType">処理中のフォルダタイプ</param>
        ''' <param name="Code">取得内容</param>
        ''' <param name="errorMessage">エラーメッセージ</param>
        Public Function GetReconcileType(ByVal CustomerSettingId As Long, ByVal FolderType As Long, ByRef Code As Integer, ByRef errorMessage As String) As Boolean

            Code = 1
            errorMessage = String.Empty

            Const sql As String =
                            " SELECT reconcile_type FROM imp_rule_mst " &
                            " WHERE 1=1 " &
                            " AND customer_setting_id = :p_customer_setting_id " &
                            " AND folder_type = :p_folder_type "

            Using conn As New OracleConnection(_connectionString)
                conn.Open()
                Using cmd As New OracleCommand(sql, conn)

                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text

                    cmd.Parameters.Clear()
                    cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = CustomerSettingId
                    cmd.Parameters.Add(":p_folder_type", OracleDbType.Int64).Value = FolderType

                    Dim hitCount As Integer = 0
                    Dim tempCode As Integer = 0

                    Using reader As OracleDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            hitCount += 1
                            If hitCount = 1 Then
                                tempCode = Convert.ToInt16(reader("reconcile_type"))
                            End If
                            If hitCount > 1 Then Exit While
                        End While
                    End Using

                    ' 件数判定
                    If hitCount = 0 Then
                        errorMessage = "消込条件区分が取得できません。"
                        Return False
                    ElseIf hitCount > 1 Then
                        errorMessage = "消込条件区分が複数件取得されました。"
                        Return False
                    End If


                    ' 正常終了
                    Code = tempCode
                    Return True

                End Using
            End Using

        End Function

        ''' <summary>
        ''' 出荷先を取得する
        ''' </summary>
        ''' <param name="CustomerCode">処理中の取引先コード</param>
        ''' <param name="DeliveryCode">処理中の納入先コード</param>
        ''' <param name="Code">取得内容</param>
        ''' <param name="errorMessage">エラーメッセージ</param>
        Public Function GetShipTo(ByVal CustomerCode As String, ByVal DeliveryCode As String, ByRef Code As String, ByRef errorMessage As String) As Boolean

            Dim pCustomerCode As String = If(String.IsNullOrWhiteSpace(CustomerCode), Nothing, CustomerCode.Trim())
            Dim pDeliveryCode As String = If(String.IsNullOrWhiteSpace(DeliveryCode), Nothing, DeliveryCode.Trim())
            'Code = Nothing
            Code = ""
            errorMessage = String.Empty

            Const sql As String =
                        " SELECT sectm.fsectcd FROM sectm " &
                        " INNER JOIN sectd ON sectm.fsectcd = sectd.fsectcd " &
                        " AND sectd.fsecttyp = 'ST' " &
                        " WHERE 1=1 " &
                        " AND sectm.fsectcd = :p_customer_code "

            Using conn As New OracleConnection(_connectionString)
                conn.Open()
                Using cmd As New OracleCommand(sql, conn)

                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text

                    cmd.Parameters.Clear()
                    cmd.Parameters.Add(":p_customer_code", OracleDbType.Varchar2, 25).Value = SafeVarchar(pCustomerCode & pDeliveryCode, 25)

                    Dim hitCount As Integer = 0
                    Dim tempCode As String = Nothing

                    Using reader As OracleDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            hitCount += 1
                            If hitCount = 1 Then
                                tempCode = Convert.ToString(reader("fsectcd"))
                            End If
                            If hitCount > 1 Then Exit While
                        End While
                    End Using

                    ' 件数判定
                    If hitCount = 0 Then
                        errorMessage = "出荷先が存在しません。"
                        Return False
                    ElseIf hitCount > 1 Then
                        errorMessage = "出荷先が複数件取得されました。"
                        Return False
                    End If


                    ' 正常終了
                    Code = tempCode
                    Return True

                End Using
            End Using

        End Function

        '2026/06/01 酒井 st
        ''' <summary>
        ''' 請求先を取得する
        ''' </summary>
        ''' <param name="CustomerCode">処理中の取引先コード</param>
        ''' <param name="Code">取得内容</param>
        ''' <param name="errorMessage">エラーメッセージ</param>
        Public Function GetBillingTo(ByVal CustomerCode As String, ByRef Code As String, ByRef errorMessage As String) As Boolean

            Dim pCustomerCode As String = If(String.IsNullOrWhiteSpace(CustomerCode), Nothing, CustomerCode.Trim())
            'Code = Nothing
            Code = ""
            errorMessage = String.Empty

            Const sql As String =
                        " SELECT sectm.fbilltocd FROM sectm " &
                        " INNER JOIN sectd ON sectm.fsectcd = sectd.fsectcd " &
                        " AND sectd.fsecttyp = 'CU' " &
                        " WHERE 1=1 " &
                        " AND sectm.fsectcd = :p_customer_code "

            Using conn As New OracleConnection(_connectionString)
                conn.Open()
                Using cmd As New OracleCommand(sql, conn)

                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text

                    cmd.Parameters.Clear()
                    cmd.Parameters.Add(":p_customer_code", OracleDbType.Varchar2, 25).Value = SafeVarchar(pCustomerCode, 25)

                    Dim hitCount As Integer = 0
                    Dim tempCode As String = Nothing

                    Using reader As OracleDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            hitCount += 1
                            If hitCount = 1 Then
                                tempCode = Convert.ToString(reader("fbilltocd"))
                            End If
                            If hitCount > 1 Then Exit While
                        End While
                    End Using

                    ' 件数判定
                    If hitCount = 0 Then
                        errorMessage = "請求先が存在しません。"
                        Return False
                    ElseIf hitCount > 1 Then
                        errorMessage = "請求先が複数件取得されました。"
                        Return False
                    End If


                    ' 正常終了
                    Code = tempCode
                    Return True


                End Using
            End Using

        End Function
        '2026/06/01 酒井 ed
        ''' <summary>
        ''' customeritemno に対して先頭の productCode を取得する
        ''' </summary>
        ''' <param name="customeritemno"></param>
        ''' <returns></returns>
        Public Function GetProductCode(customeritemno As String) As String

            Dim sql As String = ""
            Dim productCode As String = ""
            sql &= "SELECT * FROM ("
            sql &= "    SELECT * FROM PRDSLSODRM"
            sql &= "    WHERE FCUSTITEMNO = :customerItemNo"
            sql &= ") WHERE ROWNUM = 1"

            Using conn As New OracleConnection(Utils.GetConnectionString())
                Using cmd As New OracleCommand(sql, conn)
                    ' 外部から与えられた string customerItemNo をパラメータにセット
                    cmd.Parameters.Add(New OracleParameter("customerItemNo", customeritemno))

                    conn.Open()
                    Using reader As OracleDataReader = cmd.ExecuteReader()
                        If reader.Read() Then
                            ' レコードが存在した場合の処理（例：注文番号などを取得）
                            productCode = reader("FPRDCD").ToString()
                        Else
                            ' 一致するレコードがなかった場合の処理
                        End If
                    End Using
                End Using
            End Using
            Return productCode

        End Function

        Public Function InsertRange(ByVal tran As OracleTransaction, records As IEnumerable(Of OrdersStageRow)) As Integer
            'If records Is Nothing Then Return

            ' 実行
            Dim insertCount As Integer = 0

#If CalenderType Then
            Const sql As String =
                        "INSERT INTO orders_stage (" &
                        "  order_id, customer_setting_id, customer_code, billing_to, customer_order_no, demand_status, ship_to, " &
                        "  order_date, due_date, ship_scheduled_date, customer_item_no, item_no, " &
                        "  demand_qty, demand_unit, currency_code, ship_stock_location, company_id, " &
                        "  product_code, billing_standard, ship_process_type, delivery_instr_flag, " &
                        "  order_no, remarks, delivery_code, " &
                        "  total_ship_qty, " &
                        "  ship_date, " &
                        "  transport_method, ship_plan_date, customer_order_line_no, " &
                        "  pre_daily_order_qty, pre_daily_delivery_date, imp_file_stage_id, imp_file_id, " &
                        "  order_type, prorated_type, customer_info_type, info_type, self_fcst_flag, self_fcst_delete_flag, " &
                        "  reconcile_type, imp_run_id, status, active_flag, " &
                        "  created_at, created_user_id, created_pg_id, " &
                        "  updated_at, updated_user_id, updated_pg_id, " &
                        "  stra_order_qty, stra_ship_qty, stra_order_backlog, " &
                        "  delivery_time, container_capacity, initial_flag, " &
                        "  target_reference_date_type, target_reference_date, info_type_code, " &
                        "  order_time, sales_unit_price, usage_location, production_category, " &
                        "  container_no, order_reason, customer_lot_no, " &
                        "  delivery_type, production_month_type, " &
                        "  calender_type, expiry_date, effective_date " &
                        ") VALUES (" &
                        "  :p_order_id, :p_customer_setting_id, :p_customer_code, :p_billing_to, :p_customer_order_no, :p_demand_status, :p_ship_to, " &
                        "  :p_order_date, :p_due_date, :p_ship_scheduled_date, :p_customer_item_no, :p_item_no, " &
                        "  :p_demand_qty, :p_demand_unit, :p_currency_code, :p_ship_stock_location, :p_company_id, " &
                        "  :p_product_code, :p_billing_standard, :p_ship_process_type, :p_delivery_instr_flag, " &
                        "  :p_order_no, :p_remarks, :p_delivery_code, " &
                        "  :p_total_ship_qty, " &
                        "  :p_ship_date, " &
                        "  :p_transport_method, :p_ship_plan_date, :p_customer_order_line_no, " &
                        "  :p_pre_daily_order_qty, :p_pre_daily_delivery_date, :p_imp_file_stage_id, :p_imp_file_id, " &
                        "  :p_order_type, :p_prorated_type, :p_customer_info_type, :p_info_type, :p_self_fcst_flag, :p_self_fcst_delete_flag, " &
                        "  :p_reconcile_type, :p_imp_run_id, :p_status, :p_active_flag, " &
                        "  :p_created_at, :p_created_user_id, :p_created_pg_id, " &
                        "  :p_updated_at, :p_updated_user_id, :p_updated_pg_id, " &
                        "  :p_stra_order_qty, :p_stra_ship_qty, :p_stra_order_backlog, " &
                        "  :p_delivery_time, :p_container_capacity, :p_initial_flag, " &
                        "  :p_target_reference_date_type, :p_target_reference_date, :p_info_type_code, " &
                        "  :p_order_time, :p_sales_unit_price, :p_usage_location, :p_production_category, " &
                        "  :p_container_no, :p_order_reason, :p_customer_lot_no, " &
                        "  :p_delivery_type, :p_production_month_type, " &
                        "  :p_calender_type, :p_expiry_date, :p_effective_date " &
                        ")"
#Else
            Const sql As String =
                        "INSERT INTO orders_stage (" &
                        "  order_id, customer_setting_id, customer_code, billing_to, customer_order_no, demand_status, ship_to, " &
                        "  order_date, due_date, ship_scheduled_date, customer_item_no, item_no, " &
                        "  demand_qty, demand_unit, currency_code, ship_stock_location, company_id, " &
                        "  product_code, billing_standard, ship_process_type, delivery_instr_flag, " &
                        "  order_no, remarks, delivery_code, " &
                        "  total_ship_qty, " &
                        "  ship_date, " &
                        "  transport_method, ship_plan_date, customer_order_line_no, " &
                        "  pre_daily_order_qty, pre_daily_delivery_date, imp_file_stage_id, imp_file_id, " &
                        "  order_type, prorated_type, customer_info_type, info_type, self_fcst_flag, self_fcst_delete_flag, " &
                        "  reconcile_type, imp_run_id, status, active_flag, " &
                        "  created_at, created_user_id, created_pg_id, " &
                        "  updated_at, updated_user_id, updated_pg_id, " &
                        "  stra_order_qty, stra_ship_qty, stra_order_backlog, " &
                        "  delivery_time, container_capacity, initial_flag, " &
                        "  target_reference_date_type, target_reference_date, info_type_code, " &
                        "  order_time, sales_unit_price, usage_location, production_category, " &
                        "  container_no, order_reason, customer_lot_no, " &
                        "  delivery_type, production_month_type " &
                        ") VALUES (" &
                        "  :p_order_id, :p_customer_setting_id, :p_customer_code, :p_billing_to, :p_customer_order_no, :p_demand_status, :p_ship_to, " &
                        "  :p_order_date, :p_due_date, :p_ship_scheduled_date, :p_customer_item_no, :p_item_no, " &
                        "  :p_demand_qty, :p_demand_unit, :p_currency_code, :p_ship_stock_location, :p_company_id, " &
                        "  :p_product_code, :p_billing_standard, :p_ship_process_type, :p_delivery_instr_flag, " &
                        "  :p_order_no, :p_remarks, :p_delivery_code, " &
                        "  :p_total_ship_qty, " &
                        "  :p_ship_date, " &
                        "  :p_transport_method, :p_ship_plan_date, :p_customer_order_line_no, " &
                        "  :p_pre_daily_order_qty, :p_pre_daily_delivery_date, :p_imp_file_stage_id, :p_imp_file_id, " &
                        "  :p_order_type, :p_prorated_type, :p_customer_info_type, :p_info_type, :p_self_fcst_flag, :p_self_fcst_delete_flag, " &
                        "  :p_reconcile_type, :p_imp_run_id, :p_status, :p_active_flag, " &
                        "  :p_created_at, :p_created_user_id, :p_created_pg_id, " &
                        "  :p_updated_at, :p_updated_user_id, :p_updated_pg_id, " &
                        "  :p_stra_order_qty, :p_stra_ship_qty, :p_stra_order_backlog, " &
                        "  :p_delivery_time, :p_container_capacity, :p_initial_flag, " &
                        "  :p_target_reference_date_type, :p_target_reference_date, :p_info_type_code, " &
                        "  :p_order_time, :p_sales_unit_price, :p_usage_location, :p_production_category, " &
                        "  :p_container_no, :p_order_reason, :p_customer_lot_no, " &
                        "  :p_delivery_type, :p_production_month_type " &
                        ")"
#End If
            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text

                For Each r In records
                    cmd.Parameters.Clear()

                    cmd.Parameters.Add(":p_order_id", OracleDbType.Int64).Value = If(r.OrderId.HasValue, CObj(r.OrderId.Value), DBNull.Value)

                    ' 例：文字列は SafeVarchar で桁超を丸め（定義長に合わせる）
                    cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = r.CustomerSettingId ' NUMBER(10,0)
                    cmd.Parameters.Add(":p_customer_code", OracleDbType.Varchar2, 25).Value = SafeVarcharLength(r.CustomerCode, 25)
                    cmd.Parameters.Add(":p_billing_to", OracleDbType.Varchar2, 25).Value = SafeVarcharLength(r.BillingTo, 25)
                    cmd.Parameters.Add(":p_customer_order_no", OracleDbType.Varchar2, 40).Value = SafeVarcharLength(r.CustomerOrderNo, 40)
                    cmd.Parameters.Add(":p_demand_status", OracleDbType.Char, 1).Value = SafeVarchar(r.DemandStatus, 1)
                    cmd.Parameters.Add(":p_ship_to", OracleDbType.Varchar2, 25).Value = SafeVarcharLength(r.ShipTo, 25)
                    cmd.Parameters.Add(":p_order_date", OracleDbType.Date).Value = r.OrderDate
                    cmd.Parameters.Add(":p_due_date", OracleDbType.Date).Value = r.DueDate
                    cmd.Parameters.Add(":p_ship_scheduled_date", OracleDbType.Date).Value = r.ShipScheduledDate
                    cmd.Parameters.Add(":p_customer_item_no", OracleDbType.Varchar2, 45).Value = SafeVarcharLength(r.CustomerItemNo, 45)
                    cmd.Parameters.Add(":p_item_no", OracleDbType.Varchar2, 45).Value = SafeVarcharLength(r.ItemNo, 45)
                    cmd.Parameters.Add(":p_demand_qty", OracleDbType.Int64).Value = r.DemandQty ' NUMBER(10,0)
                    cmd.Parameters.Add(":p_demand_unit", OracleDbType.Varchar2, 4).Value = SafeVarcharLength(r.DemandUnit, 4)
                    cmd.Parameters.Add(":p_currency_code", OracleDbType.Varchar2, 3).Value = SafeVarcharLength(r.CurrencyCode, 3)
                    cmd.Parameters.Add(":p_ship_stock_location", OracleDbType.Varchar2, 25).Value = SafeVarcharLength(r.ShipStockLocation, 25)
                    cmd.Parameters.Add(":p_company_id", OracleDbType.Varchar2, 25).Value = SafeVarcharLength(r.CompanyId, 25)
                    cmd.Parameters.Add(":p_product_code", OracleDbType.Varchar2, 45).Value = SafeVarcharLength(r.ProductCode, 45)
                    cmd.Parameters.Add(":p_billing_standard", OracleDbType.Varchar2, 3).Value = SafeVarchar(r.BillingStandard, 3)
                    cmd.Parameters.Add(":p_ship_process_type", OracleDbType.Char, 1).Value = SafeVarchar(r.ShipProcessType, 1)
                    cmd.Parameters.Add(":p_delivery_instr_flag", OracleDbType.Char, 1).Value = NormalizeYN(r.DeliveryInstrFlag)
                    cmd.Parameters.Add(":p_order_no", OracleDbType.Varchar2, 45).Value = SafeVarchar(r.OrderNo, 45)
                    cmd.Parameters.Add(":p_remarks", OracleDbType.Varchar2, 45).Value = SafeVarchar(r.Remarks, 45)
                    cmd.Parameters.Add(":p_delivery_code", OracleDbType.Varchar2, 25).Value = SafeVarcharLength(r.DeliveryCode, 25)
                    'md.Parameters.Add(":p_order_time", OracleDbType.Decimal).Value = r.OrderTime       ' NUMBER(18,6)
                    cmd.Parameters.Add(":p_sales_unit_price", OracleDbType.Decimal).Value = r.SalesUnitPrice  ' NUMBER(18,6)
                    cmd.Parameters.Add(":p_delivery_time", OracleDbType.Decimal).Value = r.DeliveryTime    ' NUMBER(18,6)
                    cmd.Parameters.Add(":p_usage_location", OracleDbType.Varchar2, 45).Value = SafeVarcharLength(r.UsageLocation, 45)
                    cmd.Parameters.Add(":p_total_ship_qty", OracleDbType.Decimal).Value = r.TotalShipQty
                    cmd.Parameters.Add(":p_production_category", OracleDbType.Varchar2, 45).Value = SafeVarcharLength(r.ProductionCategory, 45)
                    'cmd.Parameters.Add(":p_char_2", OracleDbType.Varchar2, 45).Value = SafeVarchar(r.Char2, 45)
                    cmd.Parameters.Add(":p_container_no", OracleDbType.Varchar2, 45).Value = SafeVarcharLength(r.ContainerNo, 45)
                    'cmd.Parameters.Add(":p_char_3", OracleDbType.Varchar2, 45).Value = SafeVarchar(r.Char3, 45)
                    'cmd.Parameters.Add(":p_char_4", OracleDbType.Varchar2, 45).Value = SafeVarchar(r.Char4, 45)
                    'cmd.Parameters.Add(":p_char_4_2", OracleDbType.Varchar2, 45).Value = SafeVarchar(r.Char4_2, 45)
                    'cmd.Parameters.Add(":p_char_5", OracleDbType.Varchar2, 45).Value = SafeVarchar(r.Char5, 45)
                    'cmd.Parameters.Add(":p_char_5_2", OracleDbType.Varchar2, 45).Value = SafeVarchar(r.Char5_2, 45)
                    'cmd.Parameters.Add(":p_char_6", OracleDbType.Varchar2, 45).Value = SafeVarchar(r.Char6, 45)
                    cmd.Parameters.Add(":p_order_reason", OracleDbType.Varchar2, 45).Value = SafeVarcharLength(r.OrderReason, 45)
                    cmd.Parameters.Add(":p_container_capacity", OracleDbType.Decimal).Value = r.ContainerCapacity   ' NUMBER(18,6)
                    cmd.Parameters.Add(":p_customer_lot_no", OracleDbType.Varchar2, 45).Value = SafeVarcharLength(r.CustomerLotNo, 45)
                    cmd.Parameters.Add(":p_initial_flag", OracleDbType.Varchar2, 45).Value = SafeVarcharLength(r.InitialFlag, 45)
                    cmd.Parameters.Add(":p_ship_date", OracleDbType.Date).Value = r.ShipDate
                    'cmd.Parameters.Add(":p_char_50", OracleDbType.Varchar2, 60).Value = SafeVarchar(r.Char50, 60)
                    cmd.Parameters.Add(":p_transport_method", OracleDbType.Varchar2, 3).Value = SafeVarchar(r.TransportMethod, 3)
                    cmd.Parameters.Add(":p_ship_plan_date", OracleDbType.Date).Value = r.ShipPlanDate
                    cmd.Parameters.Add(":p_customer_order_line_no", OracleDbType.Varchar2, 2).Value = SafeVarchar(r.CustomerOrderLineNo, 2)
                    cmd.Parameters.Add(":p_pre_daily_order_qty", OracleDbType.Decimal).Value = r.PreDailyOrderQty
                    cmd.Parameters.Add(":p_pre_daily_delivery_date", OracleDbType.Date).Value = r.PreDailyDeliveryDate
                    cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = r.ImpFileStageId ' NUMBER(10,0)
                    cmd.Parameters.Add(":p_imp_file_id", OracleDbType.Int64).Value = r.ImpFileId ' NUMBER(10,0)
                    cmd.Parameters.Add(":p_order_type", OracleDbType.Int16).Value = r.OrderType       ' NUMBER(1,0)
                    cmd.Parameters.Add(":p_prorated_type", OracleDbType.Int16).Value = r.ProratedType    ' NUMBER(1,0)
                    cmd.Parameters.Add(":p_customer_info_type", OracleDbType.Varchar2, 50).Value = SafeVarchar(r.CustomerInfoType, 50)
                    cmd.Parameters.Add(":p_info_type", OracleDbType.Char, 1).Value = SafeVarchar(r.InfoType, 1)
                    cmd.Parameters.Add(":p_self_fcst_flag", OracleDbType.Char, 1).Value = NormalizeYN(r.SelfFcstFlag)
                    cmd.Parameters.Add(":p_self_fcst_delete_flag", OracleDbType.Char, 1).Value = NormalizeYN(r.SelfFcstDeleteFlag)
                    cmd.Parameters.Add(":p_reconcile_type", OracleDbType.Int16).Value = r.ReconcileType   ' NUMBER(1,0)
                    cmd.Parameters.Add(":p_imp_run_id", OracleDbType.Long).Value = r.ImpRunId
                    cmd.Parameters.Add(":p_status", OracleDbType.Varchar2, 20).Value = SafeVarchar(r.Status, 20)
                    cmd.Parameters.Add(":p_active_flag", OracleDbType.Char, 1).Value = NormalizeYN(r.ActiveFlag)
                    ' 監査
                    cmd.Parameters.Add(":p_created_at", OracleDbType.Date).Value = r.CreatedAt
                    cmd.Parameters.Add(":p_created_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(r.CreatedUserId, 9)
                    cmd.Parameters.Add(":p_created_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(r.CreatedPgId, 150)
                    cmd.Parameters.Add(":p_updated_at", OracleDbType.Date).Value = r.UpdatedAt
                    cmd.Parameters.Add(":p_updated_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(r.UpdatedUserId, 9)
                    cmd.Parameters.Add(":p_updated_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(r.UpdatedPgId, 150)
                    ' Pharse2
                    cmd.Parameters.Add(":p_stra_order_qty", OracleDbType.Decimal).Value = r.StraOrderQty
                    cmd.Parameters.Add(":p_stra_ship_qty", OracleDbType.Decimal).Value = r.StraShipQty
                    cmd.Parameters.Add(":p_stra_order_backlog", OracleDbType.Decimal).Value = r.StraOrderBacklog
                    'Pharse2 Suzuki
                    cmd.Parameters.Add(":p_delivery_time", OracleDbType.Decimal).Value = r.DeliveryTime
                    cmd.Parameters.Add(":p_container_capacity", OracleDbType.Decimal).Value = r.ContainerCapacity
                    cmd.Parameters.Add(":p_initial_flag", OracleDbType.Varchar2, 45).Value = SafeVarchar(r.InitialFlag, 45)
                    cmd.Parameters.Add(":p_target_reference_date_type", OracleDbType.Varchar2, 1).Value = SafeVarchar(r.TargetReferenceDateType, 1)
                    cmd.Parameters.Add(":p_target_reference_date", OracleDbType.Varchar2, 8).Value = SafeVarchar(r.TargetReferenceDate, 8)
                    cmd.Parameters.Add(":p_info_type_code", OracleDbType.Varchar2, 4).Value = SafeVarchar(r.InfoTypeCode, 4)

                    'Phase2
                    cmd.Parameters.Add(":p_order_time", OracleDbType.Decimal).Value = r.OrderTime
                    cmd.Parameters.Add(":p_sales_unit_price", OracleDbType.Decimal).Value = r.SalesUnitPrice
                    cmd.Parameters.Add(":p_usage_location", OracleDbType.Varchar2, 8).Value = SafeVarchar(r.UsageLocation, 45)
                    cmd.Parameters.Add(":p_production_category", OracleDbType.Varchar2, 45).Value = SafeVarchar(r.ProductionCategory, 45)
                    cmd.Parameters.Add(":p_container_no", OracleDbType.Varchar2, 45).Value = SafeVarchar(r.ContainerNo, 45)
                    cmd.Parameters.Add(":p_order_reason", OracleDbType.Varchar2, 45).Value = SafeVarchar(r.OrderReason, 45)
                    cmd.Parameters.Add(":p_customer_lot_no", OracleDbType.Varchar2, 45).Value = SafeVarchar(r.CustomerLotNo, 45)

                    cmd.Parameters.Add(":p_delivery_type", OracleDbType.Varchar2, 5).Value = SafeVarchar(r.DeliveryType, 5)
                    cmd.Parameters.Add(":p_production_month_type", OracleDbType.Varchar2, 1).Value = SafeVarchar(r.ProductionMonthType, 1)
#If CalenderType Then
                    cmd.Parameters.Add(":p_calender_type", OracleDbType.Varchar2, 9).Value = SafeVarchar(r.CalenderType, 9)
                    cmd.Parameters.Add(":p_expiry_datet", OracleDbType.Date).Value = r.ExpiryDate
                    cmd.Parameters.Add(":p_effective_date", OracleDbType.Date).Value = r.EffectiveDate
#End If
                    cmd.ExecuteNonQuery()
                Next

                insertCount = records.Count

            End Using

            Return insertCount

        End Function

        ''' <summary>
        ''' 受注ワーク(orders_stage)に正規(orders)のレコードを追加する
        ''' </summary>
        ''' <param name="tran">トランザクション</param>
        ''' <param name="CustomerSettingId">処理中の取引先設定ID</param>
        Public Sub InsertStageFromOrders(ByVal tran As OracleTransaction, ByVal CustomerSettingId As Long)

            If CustomerSettingId <= 0 Then
                Return
            End If
#If CalenderType Then
            Const sql As String =
                "INSERT INTO orders_stage (" &
                "  order_id, customer_setting_id, customer_code, billing_to, customer_order_no, demand_status, ship_to, " &
                "  order_date, due_date, ship_scheduled_date, customer_item_no, item_no, " &
                "  demand_qty, demand_unit, currency_code, ship_stock_location, company_id, " &
                "  product_code, billing_standard, ship_process_type, delivery_instr_flag, " &
                "  order_no, remarks, delivery_code, total_ship_qty, ship_date, transport_method, " &
                "  ship_plan_date, customer_order_line_no, " &
                "  pre_daily_order_qty, pre_daily_delivery_date, imp_file_id, " &
                "  order_type, prorated_type, customer_info_type, info_type, self_fcst_flag, self_fcst_delete_flag, " &
                "  reconcile_type, imp_run_id, status, active_flag, " &
                "  created_at, created_user_id, created_pg_id, " &
                "  updated_at, updated_user_id, updated_pg_id, " &
                "  stra_order_qty, stra_ship_qty, stra_order_backlog, " &
                "  delivery_time, container_capacity, initial_flag, " &
                "  target_reference_date_type, target_reference_date, info_type_code, " &
                "  order_time, sales_unit_price, usage_location, " &
                "  production_category, container_no, order_reason,customer_lot_no, " &
                "  delivery_type, production_month_type, " &
                "  calender_type, expiry_date, effective_date " &
                ") SELECT " &
                "  o.order_id, o.customer_setting_id, o.customer_code, o.billing_to, o.customer_order_no, o.demand_status, o.ship_to, " &
                "  o.order_date, o.due_date, o.ship_scheduled_date, o.customer_item_no, o.item_no, " &
                "  o.demand_qty, o.demand_unit, o.currency_code, o.ship_stock_location, o.company_id, " &
                "  o.product_code, o.billing_standard, o.ship_process_type, o.delivery_instr_flag, " &
                "  o.order_no, o.remarks, o.delivery_code, o.total_ship_qty, o.ship_date, o.transport_method, " &
                "  o.ship_plan_date, o.customer_order_line_no, " &
                "  o.pre_daily_order_qty, o.pre_daily_delivery_date, o.imp_file_id, " &
                "  o.order_type, o.prorated_type, o.customer_info_type, o.info_type, o.self_fcst_flag, o.self_fcst_delete_flag, " &
                "  o.reconcile_type, o.imp_run_id, o.status, o.active_flag, " &
                "  o.created_at, o.created_user_id, o.created_pg_id, " &
                "  o.updated_at, o.updated_user_id, o.updated_pg_id, " &
                "  o.stra_order_qty, o.stra_ship_qty, o.stra_order_backlog, " &
                "  o.delivery_time, o.container_capacity, o.initial_flag, " &
                "  o.target_reference_date_type, o.target_reference_date, o.info_type_code, " &
                "  o.order_time, o.sales_unit_price, o.usage_location, " &
                "  o.production_category, o.container_no, o.order_reason,o.customer_lot_no, " &
                "  o.delivery_type, o.production_month_type, " &
                "  o.calender_type, o.expiry_date, o.effective_date " &
                "  FROM orders o " &
                "  WHERE o.customer_setting_id = :p_customer_setting_id " &
                "  AND o.order_type IN (1,2) " &
                "  AND o.active_flag = 'Y' " &
                "  AND NOT EXISTS ( " &
                "    SELECT 1 FROM orders_stage os " &
                "    WHERE os.order_id = o.order_id " &
                "  ) "
#Else
            Const sql As String =
                "INSERT INTO orders_stage (" &
                "  order_id, customer_setting_id, customer_code, billing_to, customer_order_no, demand_status, ship_to, " &
                "  order_date, due_date, ship_scheduled_date, customer_item_no, item_no, " &
                "  demand_qty, demand_unit, currency_code, ship_stock_location, company_id, " &
                "  product_code, billing_standard, ship_process_type, delivery_instr_flag, " &
                "  order_no, remarks, delivery_code, total_ship_qty, ship_date, transport_method, " &
                "  ship_plan_date, customer_order_line_no, " &
                "  pre_daily_order_qty, pre_daily_delivery_date, imp_file_id, " &
                "  order_type, prorated_type, customer_info_type, info_type, self_fcst_flag, self_fcst_delete_flag, " &
                "  reconcile_type, imp_run_id, status, active_flag, " &
                "  created_at, created_user_id, created_pg_id, " &
                "  updated_at, updated_user_id, updated_pg_id, " &
                "  stra_order_qty, stra_ship_qty, stra_order_backlog, " &
                "  delivery_time, container_capacity, initial_flag, " &
                "  target_reference_date_type, target_reference_date, info_type_code, " &
                "  order_time, sales_unit_price, usage_location, " &
                "  production_category, container_no, order_reason,customer_lot_no, " &
                "  delivery_type, production_month_type " &
                ") SELECT " &
                "  o.order_id, o.customer_setting_id, o.customer_code, o.billing_to, o.customer_order_no, o.demand_status, o.ship_to, " &
                "  o.order_date, o.due_date, o.ship_scheduled_date, o.customer_item_no, o.item_no, " &
                "  o.demand_qty, o.demand_unit, o.currency_code, o.ship_stock_location, o.company_id, " &
                "  o.product_code, o.billing_standard, o.ship_process_type, o.delivery_instr_flag, " &
                "  o.order_no, o.remarks, o.delivery_code, o.total_ship_qty, o.ship_date, o.transport_method, " &
                "  o.ship_plan_date, o.customer_order_line_no, " &
                "  o.pre_daily_order_qty, o.pre_daily_delivery_date, o.imp_file_id, " &
                "  o.order_type, o.prorated_type, o.customer_info_type, o.info_type, o.self_fcst_flag, o.self_fcst_delete_flag, " &
                "  o.reconcile_type, o.imp_run_id, o.status, o.active_flag, " &
                "  o.created_at, o.created_user_id, o.created_pg_id, " &
                "  o.updated_at, o.updated_user_id, o.updated_pg_id, " &
                "  o.stra_order_qty, o.stra_ship_qty, o.stra_order_backlog, " &
                "  o.delivery_time, o.container_capacity, o.initial_flag, " &
                "  o.target_reference_date_type, o.target_reference_date, o.info_type_code, " &
                "  o.order_time, o.sales_unit_price, o.usage_location, " &
                "  o.production_category, o.container_no, o.order_reason,o.customer_lot_no, " &
                "  o.delivery_type, o.production_month_type " &
                "  FROM orders o " &
                "  WHERE o.customer_setting_id = :p_customer_setting_id " &
                "  AND o.order_type IN (1,2) " &
                "  AND o.active_flag = 'Y' " &
                "  AND NOT EXISTS ( " &
                "    SELECT 1 FROM orders_stage os " &
                "    WHERE os.order_id = o.order_id " &
                "  ) "
#End If
            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text

                cmd.Parameters.Clear()
                cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = CustomerSettingId

                'cmd.ExecuteNonQuery()
                ' 実行
                Dim updatedCount As Integer = cmd.ExecuteNonQuery()

            End Using

        End Sub

        ''' <summary>
        ''' 今回取込した内示データ取得
        ''' </summary>
        ''' <param name="tran">トランザクション</param>
        ''' <param name="ImpFileStageId">処理中の取込ワークファイルID</param>
        Public Function GetNaijiData(ByVal tran As OracleTransaction, ByVal ImpFileStageId As Long) As DataTable

            Dim dt As New DataTable()

            Const sql As String =
                        "  SELECT * FROM orders_stage " &
                        "  WHERE imp_file_stage_id = :p_imp_file_stage_id " &
                        "  AND order_type = 1 " &
                        "  AND active_flag = 'Y' " &
                        "  ORDER BY due_date ASC "

            Using cmd As New OracleCommand(sql, tran.Connection)

                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = ImpFileStageId

                Using reader As OracleDataReader = cmd.ExecuteReader()
                    dt.Load(reader)
                End Using
            End Using

            Return dt
        End Function

        ''' <summary>
        ''' 今回取込（impFileStageId）を起点に、同一取引先の過去の内示データをすべて洗い替え（無効化）する
        ''' </summary>
        ''' <param name="tran">トランザクション</param>
        ''' <param name="impFileStageId">処理対象の一時取込ファイルID</param>
        ''' <param name="updatedAt">更新日時</param>
        ''' <param name="updateUserId">更新ユーザーID</param>
        ''' <param name="updatepgId">更新プログラムID</param>
        Public Sub ReplaceNaijiRelation(ByVal tran As OracleTransaction,
                                        ByVal impFileStageId As Long,
                                        ByVal customerSettingId As Long,
                                        ByVal updatedAt As DateTime,
                                        ByVal updateUserId As String,
                                        ByVal updatepgId As String)

            Dim NCount As Integer = 0
            Dim YCount As Integer = 0

            Dim sqlCount As String = "
                    SELECT COUNT(*) 
                    FROM orders_stage 
                    WHERE imp_file_stage_id = :p_imp_file_stage_id 
                    AND order_type = 1 
                    AND self_fcst_flag = 'N' 
                    AND active_flag = 'Y'"

            Using cmd As New OracleCommand(sqlCount, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                ' パラメータ設定
                cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId

                '実行 (取引先内示件数を取得)
                NCount = Convert.ToInt32(cmd.ExecuteScalar())
            End Using

            sqlCount = "
                    SELECT COUNT(*) 
                    FROM orders_stage 
                    WHERE imp_file_stage_id = :p_imp_file_stage_id 
                    AND order_type = 1 
                    AND self_fcst_flag = 'Y' 
                    AND active_flag = 'Y'"

            Using cmd As New OracleCommand(sqlCount, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                ' パラメータ設定
                cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId

                '実行 (ASTI追加内示件数を取得)
                YCount = Convert.ToInt32(cmd.ExecuteScalar())
            End Using


            Dim selfFcstFlag As String = Nothing
            Dim selfFcstDeleteFlag As String = Nothing

            If NCount >= 1 AndAlso YCount = 0 Then

                '取引先内示の削除処理
                selfFcstFlag = "N"
                UpdateNaijiStatusReplaced(tran, impFileStageId, customerSettingId, updatedAt, updateUserId, updatepgId, selfFcstFlag, selfFcstDeleteFlag)

                'ASTI追加内示の自動削除処理
                selfFcstFlag = "Y"
                selfFcstDeleteFlag = "Y"
                UpdateNaijiStatusReplaced(tran, impFileStageId, customerSettingId, updatedAt, updateUserId, updatepgId, selfFcstFlag, selfFcstDeleteFlag)

            ElseIf NCount = 0 AndAlso YCount >= 1 Then

                'ASTI追加内示の削除処理
                selfFcstFlag = "Y"
                UpdateNaijiStatusReplaced(tran, impFileStageId, customerSettingId, updatedAt, updateUserId, updatepgId, selfFcstFlag, selfFcstDeleteFlag)

            ElseIf NCount >= 1 AndAlso YCount >= 1 Then

                '全件(取引先内示とASTI追加内示)の削除処理
                UpdateNaijiStatusReplaced(tran, impFileStageId, customerSettingId, updatedAt, updateUserId, updatepgId, selfFcstFlag, selfFcstDeleteFlag)

            End If

            ' 2026/12/03 ASTI 追加内示を取り込んだ時に Prod_plan のCustomerSettingID(取引先コード/PC/工場担当者) 一致レコードのstatus をPOST_PLAN_DUE_SETに
            ' 内示はすべてファイル出力

            If (YCount >= 1) Then
                Dim repo = New OrderRepository(Utils.GetConnectionString())
                repo.Update(tran, OrderRepository.OrdersTable.ProductPlan, kCustomerSettingId:=customerSettingId, kDemandStatus:="F", kStatus:="EXPORTED", status:="POST_PLAN_DUE_SET")
            End If

        End Sub

        ''' <summary> 
        ''' 今回取込（impFileStageId）を起点に、同一取引先の過去の内示データをすべて洗い替え（無効化）する
        ''' Yamaha robotex 用
        ''' </summary>
        ''' <param name="tran">トランザクション</param>
        ''' <param name="impFileStageId">処理対象の一時取込ファイルID</param>
        ''' <param name="updatedAt">更新日時</param>
        ''' <param name="updateUserId">更新ユーザーID</param>
        ''' <param name="updatepgId">更新プログラムID</param>
        Public Sub ReplaceNaijiRelationYamahaRobotex(ByVal tran As OracleTransaction,
                                        ByVal impFileStageId As Long,
                                        ByVal customerSettingId As Long,
                                        ByVal updatedAt As DateTime,
                                        ByVal updateUserId As String,
                                        ByVal updatepgId As String)

            Dim NCount As Integer = 0
            Dim YCount As Integer = 0

            Dim sqlCount As String = "
                    SELECT COUNT(*) 
                    FROM orders_stage 
                    WHERE imp_file_stage_id = :p_imp_file_stage_id 
                    AND order_type = 1 
                    AND self_fcst_flag = 'N' 
                    AND active_flag = 'Y'
                    AND (customer_order_no NOT LIKE 'R%' OR customer_order_no IS NULL)
                    AND (total_ship_qty <> 0 OR total_ship_qty IS NULL)"
            ' Yamaharobotex 客先発注No の先頭 'R' 以外,累計出荷数が 0 以外 を除く

            Using cmd As New OracleCommand(sqlCount, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                ' パラメータ設定
                cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId

                '実行 (取引先内示件数を取得)
                NCount = Convert.ToInt32(cmd.ExecuteScalar())
            End Using

            sqlCount = "
                    SELECT COUNT(*) 
                    FROM orders_stage 
                    WHERE imp_file_stage_id = :p_imp_file_stage_id 
                    AND order_type = 1 
                    AND self_fcst_flag = 'Y' 
                    AND active_flag = 'Y'
                    AND (customer_order_no NOT LIKE 'R%' OR customer_order_no IS NULL)
                    AND (total_ship_qty <> 0 OR total_ship_qty IS NULL)"
            ' Yamaharobotex 客先発注No の先頭 'R' 以外,累計出荷数が 0 以外 を除く

            Using cmd As New OracleCommand(sqlCount, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                ' パラメータ設定
                cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId

                '実行 (ASTI追加内示件数を取得)
                YCount = Convert.ToInt32(cmd.ExecuteScalar())
            End Using


            Dim selfFcstFlag As String = Nothing
            Dim selfFcstDeleteFlag As String = Nothing

            If NCount >= 1 AndAlso YCount = 0 Then

                '取引先内示の削除処理
                selfFcstFlag = "N"
                UpdateNaijiStatusReplacedYamahaRobotex(tran, impFileStageId, customerSettingId, updatedAt, updateUserId, updatepgId, selfFcstFlag, selfFcstDeleteFlag)

                'ASTI追加内示の自動削除処理
                selfFcstFlag = "Y"
                selfFcstDeleteFlag = "Y"
                UpdateNaijiStatusReplacedYamahaRobotex(tran, impFileStageId, customerSettingId, updatedAt, updateUserId, updatepgId, selfFcstFlag, selfFcstDeleteFlag)

            ElseIf NCount = 0 AndAlso YCount >= 1 Then

                'ASTI追加内示の削除処理
                selfFcstFlag = "Y"
                UpdateNaijiStatusReplacedYamahaRobotex(tran, impFileStageId, customerSettingId, updatedAt, updateUserId, updatepgId, selfFcstFlag, selfFcstDeleteFlag)

            ElseIf NCount >= 1 AndAlso YCount >= 1 Then

                '全件(取引先内示とASTI追加内示)の削除処理
                UpdateNaijiStatusReplacedYamahaRobotex(tran, impFileStageId, customerSettingId, updatedAt, updateUserId, updatepgId, selfFcstFlag, selfFcstDeleteFlag)

            End If

            ' 2026/12/03 ASTI 追加内示を取り込んだ時に Prod_plan のCustomerSettingID(取引先コード/PC/工場担当者) 一致レコードのstatus をPOST_PLAN_DUE_SETに
            If (YCount >= 1) Then
                Dim repo = New OrderRepository(Utils.GetConnectionString())
                repo.Update(tran, OrderRepository.OrdersTable.ProductPlan, kCustomerSettingId:=customerSettingId, kStatus:="EXPORTED", status:="POST_PLAN_DUE_SET")
            End If

        End Sub
        ''' <summary>
        ''' 一致するデータの STATUS を 'REPLACED'洗替済データ に更新する
        ''' </summary>
        '''  ''' <param name="tran">トランザクション</param>
        ''' <param name="impFileStageId">処理対象の一時取込ファイルID</param>
        Public Sub UpdateNaijiStatusReplaced(ByVal tran As OracleTransaction,
                                        ByVal impFileStageId As Long,
                                        ByVal customerSettingId As Long,
                                        ByVal updatedAt As DateTime,
                                        ByVal updateUserId As String,
                                        ByVal updatepgId As String,
                                        Optional ByVal selfFcstFlag As String = Nothing,
                                        Optional ByVal selfFcstDeleteFlag As String = Nothing)



            '2026/05/22 st 酒井
            ' 一致するデータの STATUS を 'REPLACED'洗替済データ に更新
            'Dim sql As String =
            '            " UPDATE orders_stage SET" &
            '            " status = 'REPLACED', " &
            '            " active_flag = 'N', " &
            '            " updated_at = :p_updated_at, " &
            '            " updated_user_id = :p_user_id, " &
            '            " updated_pg_id = :p_updated_pg_id " &
            '            " WHERE 1=1 " &
            '            " AND order_type = 1 " &
            '            " AND active_flag = 'Y' " &
            '            " AND customer_setting_id = :p_customer_setting_id " &
            '            " AND imp_file_stage_id <> :p_imp_file_stage_id "
            Dim sql As String =
                        " UPDATE orders_stage SET" &
                        " status = 'REPLACED', " &
                        " active_flag = 'N', " &
                        " updated_at = :p_updated_at, " &
                        " updated_user_id = :p_user_id, " &
                        " updated_pg_id = :p_updated_pg_id " &
                        " WHERE 1=1 " &
                        " AND order_type = 1 " &
                        " AND active_flag = 'Y' " &
                        " AND customer_setting_id = :p_customer_setting_id " &
                        " AND imp_file_stage_id IS NULL "
            '2026/05/22 ed 酒井

            If selfFcstFlag IsNot Nothing Then
                sql &= " AND self_fcst_flag = :p_self_fcst_flag "
            End If

            If selfFcstDeleteFlag IsNot Nothing Then
                sql &= " AND self_fcst_delete_flag = :p_self_fcst_delete_flag "
            End If

            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId
                cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId
                cmd.Parameters.Add(":p_updated_at", OracleDbType.Date).Value = updatedAt
                cmd.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(updateUserId, 9)
                cmd.Parameters.Add(":p_updated_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(updatepgId, 150)

                If selfFcstFlag IsNot Nothing Then
                    cmd.Parameters.Add(New OracleParameter(":p_self_fcst_flag", OracleDbType.Varchar2) With {.Value = selfFcstFlag})
                End If

                If selfFcstDeleteFlag IsNot Nothing Then
                    cmd.Parameters.Add(New OracleParameter(":p_self_fcst_delete_flag", OracleDbType.Varchar2) With {.Value = selfFcstDeleteFlag})
                End If

                cmd.ExecuteNonQuery()
            End Using

        End Sub
        ''' <summary>
        ''' 一致するデータの STATUS を 'REPLACED'洗替済データ に更新する
        ''' YamahaRobotex用
        ''' customer_order_no 先頭文字が 'R' 以外、total_ship_qty が 0 以外
        ''' </summary>
        '''  ''' <param name="tran">トランザクション</param>
        ''' <param name="impFileStageId">処理対象の一時取込ファイルID</param>
        Public Sub UpdateNaijiStatusReplacedYamahaRobotex(ByVal tran As OracleTransaction,
                                        ByVal impFileStageId As Long,
                                        ByVal customerSettingId As Long,
                                        ByVal updatedAt As DateTime,
                                        ByVal updateUserId As String,
                                        ByVal updatepgId As String,
                                        Optional ByVal selfFcstFlag As String = Nothing,
                                        Optional ByVal selfFcstDeleteFlag As String = Nothing)
            Dim sql As String =
                        " UPDATE orders_stage SET" &
                        " status = 'REPLACED', " &
                        " active_flag = 'N', " &
                        " updated_at = :p_updated_at, " &
                        " updated_user_id = :p_user_id, " &
                        " updated_pg_id = :p_updated_pg_id " &
                        " WHERE 1=1 " &
                        " AND order_type = 1 " &
                        " AND active_flag = 'Y' " &
                        " AND customer_setting_id = :p_customer_setting_id " &
                        " AND imp_file_stage_id IS NULL " &
                        " AND (customer_order_no Not Like 'R%' OR customer_order_no IS NULL) " &
                        " AND (total_ship_qty <> 0 OR total_ship_qty IS NULL)"

            If selfFcstFlag IsNot Nothing Then
                sql &= " AND self_fcst_flag = :p_self_fcst_flag "
            End If

            If selfFcstDeleteFlag IsNot Nothing Then
                sql &= " AND self_fcst_delete_flag = :p_self_fcst_delete_flag "
            End If

            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId
                cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId
                cmd.Parameters.Add(":p_updated_at", OracleDbType.Date).Value = updatedAt
                cmd.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(updateUserId, 9)
                cmd.Parameters.Add(":p_updated_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(updatepgId, 150)

                If selfFcstFlag IsNot Nothing Then
                    cmd.Parameters.Add(New OracleParameter(":p_self_fcst_flag", OracleDbType.Varchar2) With {.Value = selfFcstFlag})
                End If

                If selfFcstDeleteFlag IsNot Nothing Then
                    cmd.Parameters.Add(New OracleParameter(":p_self_fcst_delete_flag", OracleDbType.Varchar2) With {.Value = selfFcstDeleteFlag})
                End If

                cmd.ExecuteNonQuery()
            End Using

        End Sub
        ''' <summary>
        ''' 一致するデータの STATUS を 'REPLACED'洗替済データ に更新する
        ''' Yamaha robotex
        ''' </summary>
        '''  ''' <param name="tran">トランザクション</param>
        ''' <param name="impFileStageId">処理対象の一時取込ファイルID</param>
        Public Sub UpdateNaijiStatusProcessedYamahaRobotex(ByVal tran As OracleTransaction,
                                        ByVal impFileStageId As Long,
                                        ByVal customerSettingId As Long,
                                        ByVal updatedAt As DateTime,
                                        ByVal updateUserId As String,
                                        ByVal updatepgId As String,
                                        Optional ByVal selfFcstFlag As String = Nothing,
                                        Optional ByVal selfFcstDeleteFlag As String = Nothing)
            Dim sql As String =
                        " UPDATE orders_stage SET" &
                        " status = 'REPLACED', " &
                        " active_flag = 'N', " &
                        " updated_at = :p_updated_at, " &
                        " updated_user_id = :p_user_id, " &
                        " updated_pg_id = :p_updated_pg_id " &
                        " WHERE 1=1 " &
                        " AND order_type = 1 " &
                        " AND active_flag = 'Y' " &
                        " AND customer_setting_id = :p_customer_setting_id " &
                        " AND imp_file_stage_id IS NULL "

            If selfFcstFlag IsNot Nothing Then
                sql &= " AND self_fcst_flag = :p_self_fcst_flag "
            End If

            If selfFcstDeleteFlag IsNot Nothing Then
                sql &= " AND self_fcst_delete_flag = :p_self_fcst_delete_flag "
            End If

            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId
                cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId
                cmd.Parameters.Add(":p_updated_at", OracleDbType.Date).Value = updatedAt
                cmd.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(updateUserId, 9)
                cmd.Parameters.Add(":p_updated_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(updatepgId, 150)

                If selfFcstFlag IsNot Nothing Then
                    cmd.Parameters.Add(New OracleParameter(":p_self_fcst_flag", OracleDbType.Varchar2) With {.Value = selfFcstFlag})
                End If

                If selfFcstDeleteFlag IsNot Nothing Then
                    cmd.Parameters.Add(New OracleParameter(":p_self_fcst_delete_flag", OracleDbType.Varchar2) With {.Value = selfFcstDeleteFlag})
                End If

                cmd.ExecuteNonQuery()
            End Using

        End Sub

        ''' <summary>
        ''' 今回取り込んだ内示データのステータスを 'PROCESSED'加工済データ に更新する
        ''' </summary>
        '''  ''' <param name="tran">トランザクション</param>
        ''' <param name="impFileStageId">処理対象の一時取込ファイルID</param>
        Public Sub UpdateNaijiStatusProcessed(ByVal tran As OracleTransaction, ByVal impFileStageId As Long)

            ' 今回のimp_file_stage_idに一致するデータの STATUS を 'PROCESSED'加工済データ に更新
            Const sql As String =
                        " UPDATE orders_stage " &
                        " SET status = 'PROCESSED' " &
                        " WHERE 1=1 " &
                        " AND imp_file_stage_id = :p_imp_file_stage_id " &
                        " AND order_type = 1"

            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId

                cmd.ExecuteNonQuery()
            End Using

        End Sub
        '''' <summary>
        '''' 今回取り込んだ内示データのステータスを 'PROCESSED'加工済データ に更新する
        '''' YamahaRobotex 用
        '''' </summary>
        ''''  ''' <param name="tran">トランザクション</param>
        '''' <param name="impFileStageId">処理対象の一時取込ファイルID</param>
        'Public Sub UpdateNaijiStatusProcessedYamahaRobotex(ByVal tran As OracleTransaction, ByVal impFileStageId As Long)

        '    ' 今回のimp_file_stage_idに一致するデータの STATUS を 'PROCESSED'加工済データ に更新
        '    Const sql As String =
        '                " UPDATE orders_stage " &
        '                " SET status = 'PROCESSED' " &
        '                " WHERE 1=1 " &
        '                " AND imp_file_stage_id = :p_imp_file_stage_id " &
        '                " AND order_type = 1"

        '    Using cmd As New OracleCommand(sql, tran.Connection)
        '        cmd.Transaction = tran
        '        cmd.BindByName = True
        '        cmd.CommandType = CommandType.Text
        '        cmd.Parameters.Clear()

        '        cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId

        '        cmd.ExecuteNonQuery()
        '    End Using

        'End Sub

        ''' <summary>
        ''' 打切処理    今回取込データのINFO_TYPE='N'打切 を'PROCESSED'加工済データにし、ACTIVE_FLAG='N'に更新する
        ''' </summary>
        ''' <param name="tran">実行中のトランザクション</param>
        ''' <param name="impFileStageId">処理中の一時取込ファイルID</param>
        ''' <param name="OrderType">処理中の受注区分</param>
        Public Sub UpdateClese(ByVal tran As OracleTransaction, ByVal ImpFileStageId As Long, ByVal OrderType As Integer)

            Const sql As String =
                        "UPDATE orders_stage SET " &
                        "  status = 'PROCESSED', " &
                        "  active_flag = 'N' " &
                        "  WHERE 1=1 " &
                        "  AND imp_file_stage_id = :p_imp_file_stage_id " &
                        "  AND order_type = :p_order_type " &
                        "  AND info_type = 'N' "

            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text

                cmd.Parameters.Clear()
                cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = ImpFileStageId
                cmd.Parameters.Add(":p_order_type", OracleDbType.Int16).Value = OrderType

                cmd.ExecuteNonQuery()

            End Using

        End Sub
        '''' <summary>
        '''' 12/14 現状 必要ない
        '''' Orders_stage テーブルの InfoType を更新する (Orders テーブルに存在する CustomerOrderNumber に基づいて "U" または "I" に設定)
        '''' </summary>
        '''' <param name="tran"></param>
        '''' <param name="rowsForTemp2"></param>
        'Public Sub UpdateOrderStageInfoType(ByVal tran As OracleTransaction, rowsForTemp2 As List(Of OrdersStageRow))
        '    ' 1. InfoType が Null (Nothing または 空文字) の対象レコードを抽出
        '    Dim targetRows = rowsForTemp2.Where(Function(r) String.IsNullOrEmpty(r.InfoType)).ToList()

        '    ' 対象が0件なら処理を終了
        '    If targetRows.Count = 0 Then
        '        Return
        '    End If

        '    'Using conn As New OracleConnection(connectionString)
        '    'conn.Open()
        '    'Using tran As OracleTransaction = conn.BeginTransaction()
        '    Try
        '        ' 2. Orders テーブルに存在する CustomerOrderNumber を一括取得
        '        ' (空文字やNothingを除外して重複をなくす)
        '        Dim orderNumbers = targetRows _
        '            .Select(Function(r) r.CustomerOrderNo) _
        '            .Where(Function(num) Not String.IsNullOrEmpty(num)) _
        '            .Distinct() _
        '            .ToList()

        '        Dim existingOrderNumbers As New HashSet(Of String)()

        '        If orderNumbers.Count > 0 Then
        '            ' IN句用のバインド変数名を動的に生成 (:p0, :p1, ...)
        '            Dim paramNames = orderNumbers.Select(Function(val, idx) $":p{idx}").ToList()
        '            Dim selectSql As String = $"SELECT DISTINCT CUSTOMER_ORDER_NO FROM ORDERS WHERE CUSTOMER_ORDER_NO IN ({String.Join(",", paramNames)})"
        '            Using selectCmd As New OracleCommand(selectSql, tran.Connection) With {.BindByName = True}
        '                For i As Integer = 0 To orderNumbers.Count - 1
        '                    selectCmd.Parameters.Add(paramNames(i), OracleDbType.Varchar2).Value = orderNumbers(i)
        '                Next

        '                Using reader As OracleDataReader = selectCmd.ExecuteReader()
        '                    While reader.Read()
        '                        If Not reader.IsDBNull(0) Then
        '                            existingOrderNumbers.Add(reader.GetString(0))
        '                        End If
        '                    End While
        '                End Using
        '            End Using
        '        End If

        '        ' 3. Orders_stage テーブルの info_type を更新
        '        Dim updateSql As String = "UPDATE ORDERS_STAGE SET INFO_TYPE = :p_info_type WHERE STAGE_ID = :p_stage_id"

        '        Using updateCmd As New OracleCommand(updateSql, tran.Connection) With {.BindByName = True}
        '            Dim pInfoType = updateCmd.Parameters.Add(":p_info_type", OracleDbType.Varchar2, 1)
        '            Dim pStageId = updateCmd.Parameters.Add(":p_stage_id", OracleDbType.Int64) ' ※STAGE_IDの型に合わせて調整してください

        '            For Each row In targetRows
        '                ' Ordersテーブルに一致する番号があれば "U"、なければ "I"
        '                Dim newInfoType As String = If(Not String.IsNullOrEmpty(row.CustomerOrderNo) AndAlso existingOrderNumbers.Contains(row.CustomerOrderNo), "U", "I")

        '                pInfoType.Value = newInfoType
        '                pStageId.Value = row.OrderId
        '                updateCmd.ExecuteNonQuery()

        '                ' メモリ上のリスト(rowsForTemp2)の値も同期させておく場合
        '                row.InfoType = newInfoType
        '            Next
        '        End Using

        '        'tran.Commit()
        '    Catch ex As Exception
        '        'tran.Rollback()
        '        Throw
        '    End Try
        '    'End Using
        '    'End Using
        'End Sub

        ''' <summary>
        ''' 取消処理    今回取込データのINFO_TYPE='D'取消 を'PROCESSED'加工済データに更新する※ACTIVE_FLAGはそのまま
        ''' </summary>
        ''' <param name="tran">実行中のトランザクション</param>
        ''' <param name="impFileStageId">処理中の一時取込ファイルID</param>
        ''' <param name="OrderType">処理中の受注区分</param>
        Public Sub UpdateCancel(ByVal tran As OracleTransaction, ByVal ImpFileStageId As Long, ByVal OrderType As Integer)

            Const sql As String =
                        "UPDATE orders_stage SET " &
                        "  status = 'PROCESSED', " &
                        "  demand_qty = 0 " &
                        "  WHERE 1=1 " &
                        "  AND imp_file_stage_id = :p_imp_file_stage_id " &
                        "  AND order_type = :p_order_type " &
                        "  AND info_type = 'D' "

            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text

                cmd.Parameters.Clear()
                cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = ImpFileStageId
                cmd.Parameters.Add(":p_order_type", OracleDbType.Int16).Value = OrderType

                cmd.ExecuteNonQuery()

            End Using

        End Sub

        ''' <summary>
        ''' 除外処理    今回取込データの需要数がゼロでかつ客先発注Noと客先品目Noが一致する過去データがない場合は取込対象外とする処理
        ''' </summary>
        ''' <param name="tran">実行中のトランザクション</param>
        ''' <param name="customerSettingId">処理中の取引先設定ID</param>
        ''' <param name="impFileStageId">処理中の一時取込ファイルID</param>
        ''' <param name="OrderType">処理中の受注区分</param>
        Public Sub UpdateForExclusion(ByVal tran As OracleTransaction, ByVal customerSettingId As Long, ByVal ImpFileStageId As Long, ByVal OrderType As Integer)

            Dim sql As String = ""

            If OrderType = 2 Then

                '確定用
                ' 今回取込データの需要数がゼロでかつ過去の取込データに客先発注Noと客先品目Noが一致するデータがない場合
                ' 今回取込データを'PROCESSED'加工済データ ACTIVE_FLAG='N'に更新
                ' tgt=今回データ cur=過去データ
                sql =
                            " UPDATE orders_stage tgt" &
                            " SET " &
                            " tgt.status = 'PROCESSED', " &
                            " tgt.active_flag = 'N' " &
                            " WHERE tgt.order_type = :p_order_type " &
                            " AND tgt.active_flag = 'Y' " &
                            " AND tgt.imp_file_stage_id = :p_imp_file_stage_id " &
                            " AND demand_qty = 0 " &
                            " AND NOT EXISTS ( " &
                            " SELECT 1 " &
                            " FROM orders_stage cur " &
                            " WHERE cur.imp_file_stage_id IS NULL " &
                            " AND cur.customer_setting_id = :p_customer_setting_id " &
                            " AND cur.order_type = :p_order_type " &
                            " AND cur.active_flag = 'Y' " &
                            " AND cur.customer_setting_id = tgt.customer_setting_id " &
                            " AND cur.order_type = tgt.order_type " &
                            " AND cur.customer_order_no = tgt.customer_order_no " &
                            " AND cur.customer_item_no = tgt.customer_item_no) "

            ElseIf OrderType = 3 Then

                ''納入指示用
                '' 今回取込データの需要数がゼロでかつ過去(ORDERS)の取込データに客先発注Noと客先品目Noが一致するデータがない場合
                '' 今回取込データを'PROCESSED'加工済データ ACTIVE_FLAG='N'に更新
                '' tgt=今回データ cur=過去データ
                'sql =
                '            " UPDATE orders_stage tgt" &
                '            " SET " &
                '            " tgt.status = 'PROCESSED', " &
                '            " tgt.active_flag = 'N' " &
                '            " WHERE tgt.order_type = :p_order_type " &
                '            " AND tgt.active_flag = 'Y' " &
                '            " AND tgt.imp_file_stage_id = :p_imp_file_stage_id " &
                '            " AND demand_qty = 0 " &
                '            " AND NOT EXISTS ( " &
                '            " SELECT 1 " &
                '            " FROM orders cur " &
                '            " WHERE cur.customer_setting_id = :p_customer_setting_id " &
                '            " AND cur.order_type = :p_order_type " &
                '            " AND cur.active_flag = 'Y' " &
                '            " AND cur.customer_setting_id = tgt.customer_setting_id " &
                '            " AND cur.order_type = tgt.order_type " &
                '            " AND cur.customer_order_no = tgt.customer_order_no " &
                '            " AND cur.customer_item_no = tgt.customer_item_no) "

            End If

            Using cmd As New OracleCommand(sql, tran.Connection)

                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId
                cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = ImpFileStageId
                cmd.Parameters.Add(":p_order_type", OracleDbType.Int16).Value = OrderType

                cmd.ExecuteNonQuery()

            End Using

        End Sub

        ''' <summary>
        ''' 過去の確定データを無効化して、今回の取込データを更新する(客先発注Noおよび客先品目Noで無効化)
        ''' </summary>
        ''' <param name="tran">トランザクション</param>
        ''' <param name="customerSettingId">処理中の取引先設定ID</param>
        ''' <param name="impFileStageId">処理中の取込ワークファイルID</param>
        ''' <param name="updatedAt">更新日時</param>
        ''' <param name="updateUserId">更新ユーザーID</param>
        ''' <param name="updatepgId">更新プログラムID</param>
        Public Sub ReplaceKakuteiRelation(ByVal tran As OracleTransaction,
                                        ByVal customerSettingId As Long,
                                        ByVal impFileStageId As Long,
                                        ByVal updatedAt As DateTime,
                                        ByVal updateUserId As String,
                                        ByVal updatepgId As String)

            '2026/11/11 以前は過去データを無効化してから今回データを更新していたが順番を入れ替え

            Dim sql As String = ""
            ' 今回の取込データ INFO_TYPE='U'(更新)or NULL(更新扱い) を'PROCESSED'加工済データ INFO_TYPE=U(更新)に更新
            ' tgt=今回データ cur=過去データ
            sql =
                        " UPDATE orders_stage tgt" &
                        " SET " &
                        " tgt.info_type = 'U', " &
                        " tgt.status = 'PROCESSED', " &
                        " tgt.updated_at = :p_updated_at, " &
                        " tgt.updated_user_id = :p_user_id, " &
                        " tgt.updated_pg_id = :p_updated_pg_id " &
                        " WHERE tgt.order_type = 2 " &
                        " AND tgt.active_flag = 'Y' " &
                        " AND NVL(tgt.info_type,'U') = 'U' " &
                        " AND tgt.imp_file_stage_id = :p_imp_file_stage_id " &
                        " AND EXISTS ( " &
                        " SELECT 1 " &
                        " FROM orders_stage cur " &
                        " WHERE cur.imp_file_stage_id IS NULL " &
                        " AND cur.customer_setting_id = :p_customer_setting_id " &
                        " AND cur.order_type = 2 " &
                        " AND cur.active_flag = 'Y' " &
                        " AND cur.customer_setting_id = tgt.customer_setting_id " &
                        " AND cur.customer_order_no = tgt.customer_order_no " &
                        " AND cur.customer_item_no = tgt.customer_item_no) "

            Using cmd As New OracleCommand(sql, tran.Connection)

                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId
                cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId
                cmd.Parameters.Add(":p_updated_at", OracleDbType.Date).Value = updatedAt
                cmd.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(updateUserId, 9)
                cmd.Parameters.Add(":p_updated_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(updatepgId, 150)

                cmd.ExecuteNonQuery()

            End Using


            ' 過去データ（今回取込データ以外）で、キーが一致するものを無効化(REPLACED:洗替済データ ACTIVE_FLAG = N)
            ' INFO_TYPE=U(更新)D(取消)NULL(更新扱い)のデータが対象
            ' tgt=過去データ cur=今回データ
            sql =
                        " UPDATE orders_stage tgt" &
                        " SET " &
                        " tgt.status = 'REPLACED', " &
                        " tgt.active_flag = 'N', " &
                        " tgt.updated_at = :p_updated_at, " &
                        " tgt.updated_user_id = :p_user_id, " &
                        " tgt.updated_pg_id = :p_updated_pg_id " &
                        " WHERE tgt.order_type = 2 " &
                        " AND tgt.active_flag = 'Y' " &
                        " AND tgt.imp_file_stage_id IS NULL " &
                        " AND EXISTS ( " &
                        " SELECT 1 " &
                        " FROM orders_stage cur " &
                        " WHERE cur.imp_file_stage_id = :p_imp_file_stage_id " &
                        " AND cur.customer_setting_id = :p_customer_setting_id " &
                        " AND cur.order_type = 2 " &
                        " AND cur.active_flag = 'Y' " &
                        " AND (cur.info_type IN ('U', 'D') OR cur.info_type IS NULL) " &
                        " AND cur.customer_setting_id = tgt.customer_setting_id " &
                        " AND cur.customer_order_no = tgt.customer_order_no " &
                        " AND cur.customer_item_no = tgt.customer_item_no) "

            Using cmd As New OracleCommand(sql, tran.Connection)

                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId
                cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId
                cmd.Parameters.Add(":p_updated_at", OracleDbType.Date).Value = updatedAt
                cmd.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(updateUserId, 9)
                cmd.Parameters.Add(":p_updated_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(updatepgId, 150)

                cmd.ExecuteNonQuery()

            End Using

        End Sub

        ''' <summary>
        ''' 今回取込した確定データ取得
        ''' </summary>
        ''' <param name="tran">トランザクション</param>
        ''' <param name="ImpFileStageId">処理中の取込ワークファイルID</param>
        Public Function GetKakuteiData(ByVal tran As OracleTransaction, ByVal ImpFileStageId As Long) As DataTable

            Dim dt As New DataTable()

            'Const sql As String =
            '            "  SELECT * FROM orders_stage " &
            '            "  WHERE imp_file_stage_id = :p_imp_file_stage_id " &
            '            "  AND order_type = 2 " &
            '            "  AND active_flag = 'Y' " &
            '            "  AND (info_type IS NULL OR info_type = 'I') " &
            '            "  ORDER BY imp_file_stage_id ASC, item_no ASC, due_date ASC "
            Const sql As String =
                        "  SELECT * FROM orders_stage " &
                        "  WHERE imp_file_stage_id = :p_imp_file_stage_id " &
                        "  AND order_type = 2 " &
                        "  AND active_flag = 'Y' " &
                        "  AND (info_type IS NULL OR info_type = 'I') " &
                        "  ORDER BY imp_file_stage_id ASC, item_no ASC, due_date ASC "


            Using cmd As New OracleCommand(sql, tran.Connection)

                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = ImpFileStageId

                Using reader As OracleDataReader = cmd.ExecuteReader()
                    dt.Load(reader)
                End Using
            End Using

            Return dt
        End Function

        ''' <summary>
        ''' 内示消込処理を実行する(確定データの内示消込用)
        ''' </summary>
        ''' <param name="tran">トランザクション</param>
        ''' <param name="customerSettingId">処理中の取引先設定ID</param>
        ''' <param name="impFileStageId">処理中の取込ワークファイルID</param>
        ''' <param name="orderType">受注区分（2:確定 or 3:納入指示）</param>
        ''' <param name="reconcileType">消込条件（1:順次, 2:同月まで, 3:同月のみ）</param>
        ''' <param name="updatedAt">更新日時</param>
        ''' <param name="updateUserId">更新ユーザーID</param>
        ''' <param name="updatepgId">更新プログラムID</param>
        Public Sub ReconcileForecast(ByVal tran As OracleTransaction,
                                        ByVal customerSettingId As Long,
                                        ByVal impFileStageId As Long,
                                        ByVal orderType As Integer,
                                        ByVal reconcileType As Integer,
                                        ByVal updatedAt As DateTime,
                                        ByVal updateUserId As String,
                                        ByVal updatepgId As String)

            ' 前工程での消費数がない（減算不要な）場合は Nothing を渡して本体を呼び出す
            ReconcileForecast(tran, customerSettingId, impFileStageId, orderType, reconcileType, updatedAt, updateUserId, updatepgId, Nothing, Nothing)

        End Sub

        ''' <summary>
        ''' 内示消込処理を実行する(納入指示データの内示消込用)
        ''' </summary>
        ''' <param name="tran">トランザクション</param>
        ''' <param name="customerSettingId">処理中の取引先設定ID</param>
        ''' <param name="impFileStageId">処理中の取込ワークファイルID</param>
        ''' <param name="orderType">受注区分（2:確定 or 3:納入指示）</param>
        ''' <param name="reconcileType">消込条件（1:順次, 2:同月まで, 3:同月のみ）</param>
        ''' <param name="updatedAt">更新日時</param>
        ''' <param name="updateUserId">更新ユーザーID</param>
        ''' <param name="updatepgId">更新プログラムID</param>
        ''' <param name="stageconsumedDict">ORDERS_STAGEテーブル用 確定データの品目No毎消込数</param>
        ''' <param name="prodPlanconsumedDict">PROD_PLANテーブル用 確定データの品目No毎消込数</param>
        Public Sub ReconcileForecast(ByVal tran As OracleTransaction,
                                        ByVal customerSettingId As Long,
                                        ByVal impFileStageId As Long,
                                        ByVal orderType As Integer,
                                        ByVal reconcileType As Integer,
                                        ByVal updatedAt As DateTime,
                                        ByVal updateUserId As String,
                                        ByVal updatepgId As String,
                                        ByVal stageconsumedDict As Dictionary(Of String, Decimal),
                                        ByVal prodPlanconsumedDict As Dictionary(Of String, Decimal))


            ' --- 1. 今回取込データの集計（品目ごとの需要数の合計を取得、納期は最も古いものを採用） ---
            Dim stageList As New Dictionary(Of String, OrderSummaryRow)
            Dim prodplanList As New Dictionary(Of String, OrderSummaryRow)

            Dim curSelect As String = ""
            Dim curWhere As String = ""
            Dim curGroupBy As String = ""
            Select Case reconcileType
                Case 1
                    curSelect = " MIN(due_date) AS earliest_due_date,"
                    'curWhere = ""
                    If orderType = 2 Then
                        curWhere = " AND (info_type IS NULL OR info_type = 'I')"
                    End If
                    curGroupBy = ""
                Case 2
                    curSelect = " MAX(due_date) AS earliest_due_date,"
                    'curWhere = " AND (info_type IS NULL OR info_type = 'I')"
                    If orderType = 2 Then
                        curWhere = " AND (info_type IS NULL OR info_type = 'I')"
                    End If
                    curGroupBy = ""
                Case 3
                    curSelect = " TRUNC(due_date, 'MM') AS earliest_due_date,"
                    'curWhere = ""
                    If orderType = 2 Then
                        curWhere = " AND (info_type IS NULL OR info_type = 'I')"
                    End If
                    curGroupBy = " ,TRUNC(due_date, 'MM')"
                Case Else
                    curSelect = " MIN(due_date) AS earliest_due_date,"
                    'curWhere = ""
                    If orderType = 2 Then
                        curWhere = " AND (info_type IS NULL OR info_type = 'I')"
                    End If
                    curGroupBy = ""
            End Select


            Dim cursql As String = $"
                SELECT
                    item_no,
                    {curSelect}
                    SUM(demand_qty) AS total_demand_qty
                FROM orders_stage
                WHERE imp_file_stage_id = :p_imp_file_stage_id
                    AND order_type = :p_order_type
                    AND status = 'IMPORTED'
                    AND active_flag = 'Y'
                    {curWhere}
                GROUP BY order_type,item_no
                    {curGroupBy}
                ORDER BY item_no ASC"

            Using cmdCur As New OracleCommand(cursql, tran.Connection)
                cmdCur.Transaction = tran
                cmdCur.BindByName = True
                cmdCur.CommandType = CommandType.Text
                cmdCur.Parameters.Clear()

                cmdCur.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Long).Value = impFileStageId
                cmdCur.Parameters.Add(":p_order_type", OracleDbType.Int32).Value = orderType

                Using dr As OracleDataReader = cmdCur.ExecuteReader()
                    While dr.Read()

                        Dim itemNo As String = dr("item_no").ToString()
                        Dim dueDate As DateTime = Convert.ToDateTime(dr("earliest_due_date"))
                        Dim baseDemandQty As Decimal = Convert.ToDecimal(dr("total_demand_qty"))

                        Dim dictKey As String = itemNo
                        If reconcileType = 3 Then
                            ' 品目No_202310 のような形式で月ごとに枠を管理する
                            dictKey = $"{itemNo}_{dueDate:yyyyMM}"
                        End If


                        'ORDERS_STAGEテーブル用
                        '確定消込で消込された数量がある場合は差し引く
                        Dim stageDemandQty As Decimal = baseDemandQty
                        If stageconsumedDict IsNot Nothing AndAlso stageconsumedDict.ContainsKey(itemNo) Then
                            stageDemandQty -= stageconsumedDict(itemNo)
                        End If
                        If stageDemandQty > 0 Then
                            stageList.Add(dictKey, New OrderSummaryRow With {
                                .ItemNo = itemNo,
                                .EarliestDueDate = dueDate,
                                .TotalDemandQty = stageDemandQty
                            })
                        End If

                        'PROD_PLANテーブル用
                        '確定消込で消込された数量がある場合は差し引く
                        Dim prodPlanDemandQty As Decimal = baseDemandQty
                        If prodPlanconsumedDict IsNot Nothing AndAlso prodPlanconsumedDict.ContainsKey(itemNo) Then
                            prodPlanDemandQty -= prodPlanconsumedDict(itemNo)
                        End If
                        If prodPlanDemandQty > 0 Then
                            prodplanList.Add(dictKey, New OrderSummaryRow With {
                                .ItemNo = itemNo,
                                .EarliestDueDate = dueDate,
                                .TotalDemandQty = prodPlanDemandQty
                            })
                        End If


                    End While
                End Using
            End Using

            ' --- 2. 今回取込データの内示データを古い順に取得
            Dim pastSql As String = $"
                    SELECT p.rowid, p.item_no, p.demand_qty, p.due_date
                    FROM orders_stage p
                    WHERE p.order_type = 1 
                      AND p.active_flag = 'Y' 
                      AND p.self_fcst_flag = 'N' 
                    ORDER BY p.item_no, p.due_date, p.rowid"

            Using cmdPast As New OracleCommand(pastSql, tran.Connection)
                cmdPast.Transaction = tran
                cmdPast.BindByName = True
                cmdPast.CommandType = CommandType.Text
                cmdPast.Parameters.Clear()

                Using drPast As OracleDataReader = cmdPast.ExecuteReader()
                    While drPast.Read()
                        Dim itemNo As String = drPast("item_no").ToString()
                        Dim forecastDate As DateTime = Convert.ToDateTime(drPast("due_date"))

                        Dim dictKey As String = itemNo
                        If reconcileType = 3 Then
                            dictKey = $"{itemNo}_{forecastDate:yyyyMM}"
                        End If

                        ' Dictionaryに該当品目（かつ該当月）の消込枠があるか確認
                        If stageList.ContainsKey(dictKey) Then
                            Dim summary = stageList(dictKey)

                            ' --- 消込対象かどうかの判定 (reconcileTypeによる比較) ---
                            Dim isTarget As Boolean = False
                            ' 年月のみで比較するための変数作成
                            Dim fcstMonth As DateTime = New DateTime(forecastDate.Year, forecastDate.Month, 1)
                            Dim curMonth As DateTime = New DateTime(summary.EarliestDueDate.Year, summary.EarliestDueDate.Month, 1)

                            Select Case reconcileType
                                Case 1 : isTarget = True ' 1:順次（全対象）
                                Case 2 : isTarget = (fcstMonth <= curMonth) ' 2:同月まで
                                Case 3 : isTarget = (fcstMonth = curMonth)  ' 3:同月のみ
                            End Select

                            ' 対象であり、かつまだ消込枠(注文合計)が残っている場合のみ処理
                            If isTarget AndAlso summary.TotalDemandQty > 0 Then
                                Dim rid As String = drPast("rowid").ToString()
                                Dim pastQty As Decimal = Convert.ToDecimal(drPast("demand_qty"))
                                Dim remainLimit As Decimal = summary.TotalDemandQty ' 現在の消込可能残数

                                Dim newDemandQty As Decimal = 0

                                ' --- 消込計算ロジック ---
                                If pastQty > remainLimit Then
                                    ' 内示残数の方が大きい場合：内示を一部減らし、消込枠を使い切る
                                    newDemandQty = pastQty - remainLimit
                                    summary.TotalDemandQty = 0
                                Else
                                    ' 消込枠の方が多い場合：この内示レコードを0にし、残った枠を次の納期分へ
                                    newDemandQty = 0
                                    summary.TotalDemandQty -= pastQty
                                End If

                                ' --- データベース更新 (rowid指定でピンポイント更新) ---
                                UpdateOrderRow(tran, rid, newDemandQty, updatedAt, updateUserId, updatepgId)
                            End If
                        End If
                    End While
                End Using

            End Using

            '2026/11/19 酒井  PLOD_PLANでも内示消込をする
            ' --- 3. 生産計画データ(PLOD_PLAN)の内示データを出荷予定日の古い順に取得
            Dim prodPlanSql As String = $"
                    SELECT p.rowid, p.item_no, p.demand_qty, p.ship_scheduled_date
                    FROM prod_plan p
                    WHERE p.order_type = 1 
                      AND p.active_flag = 'Y' 
                      AND p.self_fcst_flag = 'N' 
                      AND p.ship_scheduled_date IS NOT NULL
                    ORDER BY p.item_no, p.ship_scheduled_date, p.rowid"

            Using cmdProdPlan As New OracleCommand(prodPlanSql, tran.Connection)
                cmdProdPlan.Transaction = tran
                cmdProdPlan.BindByName = True
                cmdProdPlan.CommandType = CommandType.Text
                cmdProdPlan.Parameters.Clear()

                Using drProd As OracleDataReader = cmdProdPlan.ExecuteReader()
                    'Dim ridList As List(Of String) = New List(Of String)
                    Dim OrderType1UpdateFlag = False
                    While drProd.Read()
                        Dim itemNo As String = drProd("item_no").ToString()
                        Dim shipScheduledDate As DateTime = Convert.ToDateTime(drProd("ship_scheduled_date"))

                        Dim dictKey As String = itemNo
                        If reconcileType = 3 Then
                            dictKey = $"{itemNo}_{shipScheduledDate:yyyyMM}"
                        End If

                        ' Dictionaryに該当品目（かつ該当月）の消込枠があるか確認
                        If prodplanList.ContainsKey(dictKey) Then
                            Dim summary = prodplanList(dictKey)

                            ' --- 消込対象かどうかの判定 (reconcileTypeによる比較) ---
                            Dim isTarget As Boolean = False
                            ' 年月のみで比較するための変数作成
                            Dim fcstMonth As DateTime = New DateTime(shipScheduledDate.Year, shipScheduledDate.Month, 1)
                            Dim curMonth As DateTime = New DateTime(summary.EarliestDueDate.Year, summary.EarliestDueDate.Month, 1)

                            Select Case reconcileType
                                Case 1 : isTarget = True ' 1:順次（全対象）
                                Case 2 : isTarget = (fcstMonth <= curMonth) ' 2:同月まで
                                Case 3 : isTarget = (fcstMonth = curMonth)  ' 3:同月のみ
                            End Select

                            ' 対象であり、かつまだ消込枠(注文合計)が残っている場合のみ処理
                            If isTarget AndAlso summary.TotalDemandQty > 0 Then
                                Dim rid As String = drProd("rowid").ToString()
                                Dim pastQty As Decimal = Convert.ToDecimal(drProd("demand_qty"))
                                Dim remainLimit As Decimal = summary.TotalDemandQty ' 現在の消込可能残数

                                Dim newDemandQty As Decimal = 0

                                ' --- 消込計算ロジック ---
                                If pastQty > remainLimit Then
                                    ' 内示残数の方が大きい場合：内示を一部減らし、消込枠を使い切る
                                    newDemandQty = pastQty - remainLimit
                                    summary.TotalDemandQty = 0
                                Else
                                    ' 消込枠の方が多い場合：この内示レコードを0にし、残った枠を次の納期分へ
                                    newDemandQty = 0
                                    summary.TotalDemandQty -= pastQty
                                End If

                                ' --- データベース更新 (rowid指定でピンポイント更新) ---
                                UpdateProdPlanRow(tran, customerSettingId, rid, newDemandQty, updatedAt, updateUserId, updatepgId)
                                'ridList.Add(rid)
                                OrderType1UpdateFlag = True
                            End If
                        End If
                    End While
                    ' 内示変更は 全レコード出力
                    If (OrderType1UpdateFlag) Then
                        ' 残りの レコードを Post_plan_due_set　に更新
                        Dim additinalParam As String = "And active_flag = 'Y' And status <> 'RECONCILED' And order_type = 1"
                        UpdateProdPlanPostPlanDueSet(tran, customerSettingId, updatedAt, updateUserId, updatepgId, additinalParam)
                    End If
                End Using
            End Using
            '--
        End Sub
        ''' <summary>
        ''' 内示消込処理を実行する(確定データの内示消込用)
        ''' </summary>
        ''' <param name="tran">トランザクション</param>
        ''' <param name="customerSettingId">処理中の取引先設定ID</param>
        ''' <param name="impFileStageId">処理中の取込ワークファイルID</param>
        ''' <param name="orderType">受注区分（2:確定 or 3:納入指示）</param>
        ''' <param name="reconcileType">消込条件（1:順次, 2:同月まで, 3:同月のみ）</param>
        ''' <param name="updatedAt">更新日時</param>
        ''' <param name="updateUserId">更新ユーザーID</param>
        ''' <param name="updatepgId">更新プログラムID</param>
        Public Sub ReconcileForecastYamahaRobotex(ByVal tran As OracleTransaction,
                                        ByVal customerSettingId As Long,
                                        ByVal impFileStageId As Long,
                                        ByVal orderType As Integer,
                                        ByVal reconcileType As Integer,
                                        ByVal updatedAt As DateTime,
                                        ByVal updateUserId As String,
                                        ByVal updatepgId As String)

            ' 前工程での消費数がない（減算不要な）場合は Nothing を渡して本体を呼び出す
            ReconcileForecastYamahaRobotex(tran, customerSettingId, impFileStageId, orderType, reconcileType, updatedAt, updateUserId, updatepgId, Nothing, Nothing)

        End Sub
        ''' <summary>
        ''' 内示消込処理を実行する YamahaRobotex用
        ''' OrderNo 先頭文字が 'R' を取り除き、残りの OrderNo の桁数が6桁のものを対象
        ''' </summary>
        ''' <param name="tran">トランザクション</param>
        ''' <param name="customerSettingId">処理中の取引先設定ID</param>
        ''' <param name="impFileStageId">処理中の取込ワークファイルID</param>
        ''' <param name="orderType">受注区分（2:確定 or 3:納入指示）</param>
        ''' <param name="reconcileType">消込条件（1:順次, 2:同月まで, 3:同月のみ）</param>
        ''' <param name="updatedAt">更新日時</param>
        ''' <param name="updateUserId">更新ユーザーID</param>
        ''' <param name="updatepgId">更新プログラムID</param>
        ''' <param name="stageconsumedDict">ORDERS_STAGEテーブル用 確定データの品目No毎消込数</param>
        ''' <param name="prodPlanconsumedDict">PROD_PLANテーブル用 確定データの品目No毎消込数</param>
        Public Sub ReconcileForecastYamahaRobotex(ByVal tran As OracleTransaction,
                                                    ByVal customerSettingId As Long,
                                                    ByVal impFileStageId As Long,
                                                    ByVal orderType As Integer,
                                                    ByVal reconcileType As Integer,
                                                    ByVal updatedAt As DateTime,
                                                    ByVal updateUserId As String,
                                            ByVal updatepgId As String,
                                            ByVal stageconsumedDict As Dictionary(Of String, Decimal),
                                            ByVal prodPlanconsumedDict As Dictionary(Of String, Decimal))
            ' --- 1. 今回取込データの集計（品目ごとの需要数の合計を取得、納期は最も古いものを採用） ---
            Dim stageList As New Dictionary(Of String, OrderSummaryRow)
            Dim prodplanList As New Dictionary(Of String, OrderSummaryRow)

            Dim curSelect As String = ""
            Dim curWhere As String = ""
            Dim curGroupBy As String = ""
            Select Case reconcileType
                Case 1
                    curSelect = " MIN(due_date) AS earliest_due_date,"
                    'curWhere = ""
                    If orderType = 2 Then
                        curWhere = " AND (info_type IS NULL OR info_type = 'I')"
                    End If
                    curGroupBy = ""
                Case 2
                    curSelect = " MAX(due_date) AS earliest_due_date,"
                    'curWhere = " AND (info_type IS NULL OR info_type = 'I')"
                    If orderType = 2 Then
                        curWhere = " AND (info_type IS NULL OR info_type = 'I')"
                    End If
                    curGroupBy = ""
                Case 3
                    ' YamahaRobotexでは、消込条件は「同月のみ」
                    curSelect = " TRUNC(due_date, 'MM') AS earliest_due_date,"
                    'curWhere = ""
                    If orderType = 2 Then
                        curWhere = " AND (info_type IS NULL OR info_type = 'I')"
                    End If
                    curGroupBy = " ,TRUNC(due_date, 'MM')"
                Case Else
                    curSelect = " MIN(due_date) AS earliest_due_date,"
                    'curWhere = ""
                    If orderType = 2 Then
                        curWhere = " AND (info_type IS NULL OR info_type = 'I')"
                    End If
                    curGroupBy = ""
            End Select


            Dim cursql As String = $"
                SELECT
                    item_no,
                    {curSelect}
                    SUM(demand_qty) AS total_demand_qty
                FROM orders_stage
                WHERE imp_file_stage_id = :p_imp_file_stage_id
                    AND order_type = :p_order_type
                    AND status = 'IMPORTED'
                    AND active_flag = 'Y'
                    -- ↓ YamahaRobotex 追加した条件（客先発注No 先頭の'R'を除去した後の桁数が6桁）
                    AND LENGTH(REGEXP_REPLACE(customer_order_no, '^R')) = 6
                    {curWhere}
                GROUP BY order_type,item_no
                    {curGroupBy}
                ORDER BY item_no ASC"

            Using cmdCur As New OracleCommand(cursql, tran.Connection)
                cmdCur.Transaction = tran
                cmdCur.BindByName = True
                cmdCur.CommandType = CommandType.Text
                cmdCur.Parameters.Clear()

                cmdCur.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Long).Value = impFileStageId
                cmdCur.Parameters.Add(":p_order_type", OracleDbType.Int32).Value = orderType

                Using dr As OracleDataReader = cmdCur.ExecuteReader()
                    While dr.Read()

                        Dim itemNo As String = dr("item_no").ToString()
                        Dim dueDate As DateTime = Convert.ToDateTime(dr("earliest_due_date"))
                        Dim baseDemandQty As Decimal = Convert.ToDecimal(dr("total_demand_qty"))

                        Dim row As New OrderSummaryRow With {
                            .ItemNo = itemNo,
                            .EarliestDueDate = dueDate,
                            .TotalDemandQty = Convert.ToDecimal(dr("total_demand_qty"))
                        }
                        Dim dictKey As String = itemNo
                        If reconcileType = 3 Then
                            ' 品目No_202310 のような形式で月ごとに枠を管理する
                            dictKey = $"{itemNo}_{dueDate:yyyyMM}"
                        End If

                        'stageList.Add(dictKey, row)

                        'ORDERS_STAGEテーブル用
                        '確定消込で消込された数量がある場合は差し引く
                        Dim stageDemandQty As Decimal = baseDemandQty
                        If stageconsumedDict IsNot Nothing AndAlso stageconsumedDict.ContainsKey(itemNo) Then
                            stageDemandQty -= stageconsumedDict(itemNo)
                        End If
                        If stageDemandQty > 0 Then
                            stageList.Add(dictKey, New OrderSummaryRow With {
                                .ItemNo = itemNo,
                                .EarliestDueDate = dueDate,
                                .TotalDemandQty = stageDemandQty
                            })
                        End If

                        'PROD_PLANテーブル用
                        '確定消込で消込された数量がある場合は差し引く
                        Dim prodPlanDemandQty As Decimal = baseDemandQty
                        If prodPlanconsumedDict IsNot Nothing AndAlso prodPlanconsumedDict.ContainsKey(itemNo) Then
                            prodPlanDemandQty -= prodPlanconsumedDict(itemNo)
                        End If
                        If prodPlanDemandQty > 0 Then
                            prodplanList.Add(dictKey, New OrderSummaryRow With {
                                .ItemNo = itemNo,
                                .EarliestDueDate = dueDate,
                                .TotalDemandQty = prodPlanDemandQty
                            })
                        End If

                    End While
                End Using
            End Using

            ' --- 2. 今回取込データの内示データを古い順に取得
            Dim pastSql As String = $"
                    SELECT p.rowid, p.item_no, p.demand_qty, p.due_date
                    FROM orders_stage p
                    WHERE p.order_type = 1 
                      AND p.active_flag = 'Y' 
                      AND p.self_fcst_flag = 'N' 
                    ORDER BY p.item_no, p.due_date, p.rowid"

            Using cmdPast As New OracleCommand(pastSql, tran.Connection)
                cmdPast.Transaction = tran
                cmdPast.BindByName = True
                cmdPast.CommandType = CommandType.Text
                cmdPast.Parameters.Clear()

                Dim OrderType1UpdateFlag = False
                Using drPast As OracleDataReader = cmdPast.ExecuteReader()
                    While drPast.Read()
                        Dim itemNo As String = drPast("item_no").ToString()
                        Dim forecastDate As DateTime = Convert.ToDateTime(drPast("due_date"))

                        Dim dictKey As String = itemNo
                        If reconcileType = 3 Then
                            dictKey = $"{itemNo}_{forecastDate:yyyyMM}"
                        End If

                        ' Dictionaryに該当品目（かつ該当月）の消込枠があるか確認
                        If stageList.ContainsKey(dictKey) Then
                            Dim summary = stageList(dictKey)

                            ' --- 消込対象かどうかの判定 (reconcileTypeによる比較) ---
                            Dim isTarget As Boolean = False
                            ' 年月のみで比較するための変数作成
                            Dim fcstMonth As DateTime = New DateTime(forecastDate.Year, forecastDate.Month, 1)
                            Dim curMonth As DateTime = New DateTime(summary.EarliestDueDate.Year, summary.EarliestDueDate.Month, 1)

                            Select Case reconcileType
                                Case 1 : isTarget = True ' 1:順次（全対象）
                                Case 2 : isTarget = (fcstMonth <= curMonth) ' 2:同月まで
                                Case 3 : isTarget = (fcstMonth = curMonth)  ' 3:同月のみ
                            End Select

                            ' 対象であり、かつまだ消込枠(注文合計)が残っている場合のみ処理
                            If isTarget AndAlso summary.TotalDemandQty > 0 Then
                                Dim rid As String = drPast("rowid").ToString()
                                Dim pastQty As Decimal = Convert.ToDecimal(drPast("demand_qty"))
                                Dim remainLimit As Decimal = summary.TotalDemandQty ' 現在の消込可能残数

                                Dim newDemandQty As Decimal = 0

                                ' --- 消込計算ロジック ---
                                If pastQty > remainLimit Then
                                    ' 内示残数の方が大きい場合：内示を一部減らし、消込枠を使い切る
                                    newDemandQty = pastQty - remainLimit
                                    summary.TotalDemandQty = 0
                                Else
                                    ' 消込枠の方が多い場合：この内示レコードを0にし、残った枠を次の納期分へ
                                    newDemandQty = 0
                                    summary.TotalDemandQty -= pastQty
                                End If

                                ' --- データベース更新 (rowid指定でピンポイント更新) ---
                                UpdateOrderRow(tran, rid, newDemandQty, updatedAt, updateUserId, updatepgId)
                                OrderType1UpdateFlag = True
                            End If
                        End If
                    End While
                End Using
            End Using

            '2026/11/19 酒井  PLOD_PLANでも内示消込をする
            ' --- 3. 生産計画データ(PLOD_PLAN)の内示データを出荷予定日の古い順に取得
            Dim prodPlanSql As String = $"
                    SELECT p.rowid, p.item_no, p.demand_qty, p.ship_scheduled_date
                    FROM prod_plan p
                    WHERE p.order_type = 1 
                      AND p.active_flag = 'Y' 
                      AND p.self_fcst_flag = 'N' 
                      AND p.ship_scheduled_date IS NOT NULL
                    ORDER BY p.item_no, p.ship_scheduled_date, p.rowid"

            Using cmdProdPlan As New OracleCommand(prodPlanSql, tran.Connection)
                cmdProdPlan.Transaction = tran
                cmdProdPlan.BindByName = True
                cmdProdPlan.CommandType = CommandType.Text
                cmdProdPlan.Parameters.Clear()

                Using drProd As OracleDataReader = cmdProdPlan.ExecuteReader()
                    'Dim ridList As List(Of String) = New List(Of String)
                    Dim OrderType1UpdateFlag = False
                    While drProd.Read()
                        Dim itemNo As String = drProd("item_no").ToString()
                        Dim shipScheduledDate As DateTime = Convert.ToDateTime(drProd("ship_scheduled_date"))

                        Dim dictKey As String = itemNo
                        If reconcileType = 3 Then
                            dictKey = $"{itemNo}_{shipScheduledDate:yyyyMM}"
                        End If

                        ' Dictionaryに該当品目（かつ該当月）の消込枠があるか確認
                        If prodplanList.ContainsKey(dictKey) Then
                            Dim summary = prodplanList(dictKey)

                            ' --- 消込対象かどうかの判定 (reconcileTypeによる比較) ---
                            Dim isTarget As Boolean = False
                            ' 年月のみで比較するための変数作成
                            Dim fcstMonth As DateTime = New DateTime(shipScheduledDate.Year, shipScheduledDate.Month, 1)
                            Dim curMonth As DateTime = New DateTime(summary.EarliestDueDate.Year, summary.EarliestDueDate.Month, 1)

                            Select Case reconcileType
                                Case 1 : isTarget = True ' 1:順次（全対象）
                                Case 2 : isTarget = (fcstMonth <= curMonth) ' 2:同月まで
                                Case 3 : isTarget = (fcstMonth = curMonth)  ' 3:同月のみ
                            End Select

                            ' 対象であり、かつまだ消込枠(注文合計)が残っている場合のみ処理
                            If isTarget AndAlso summary.TotalDemandQty > 0 Then
                                Dim rid As String = drProd("rowid").ToString()
                                Dim pastQty As Decimal = Convert.ToDecimal(drProd("demand_qty"))
                                Dim remainLimit As Decimal = summary.TotalDemandQty ' 現在の消込可能残数

                                Dim newDemandQty As Decimal = 0

                                ' --- 消込計算ロジック ---
                                If pastQty > remainLimit Then
                                    ' 内示残数の方が大きい場合：内示を一部減らし、消込枠を使い切る
                                    newDemandQty = pastQty - remainLimit
                                    summary.TotalDemandQty = 0
                                Else
                                    ' 消込枠の方が多い場合：この内示レコードを0にし、残った枠を次の納期分へ
                                    newDemandQty = 0
                                    summary.TotalDemandQty -= pastQty
                                End If

                                ' --- データベース更新 (rowid指定でピンポイント更新) ---
                                UpdateProdPlanRow(tran, customerSettingId, rid, newDemandQty, updatedAt, updateUserId, updatepgId)
                                'ridList.Add(rid)
                                OrderType1UpdateFlag = True
                            End If
                        End If
                    End While

                    If (OrderType1UpdateFlag = True) Then
                        ' 残りの 内示レコードを Post_plan_due_set　に更新
                        Dim additinalParam As String = "And active_flag = 'Y' And status <> 'RECONCILED' And order_type = 1"
                        UpdateProdPlanPostPlanDueSet(tran, customerSettingId, updatedAt, updateUserId, updatepgId, additinalParam)
                    End If
                End Using
            End Using
        End Sub


        'Public Sub ReconcileForecastYamahaRobotex(ByVal tran As OracleTransaction,
        '                                            ByVal customerSettingId As Long,
        '                                            ByVal impFileStageId As Long,
        '                                            ByVal orderType As Integer,
        '                                            ByVal reconcileType As Integer,
        '                                            ByVal updatedAt As DateTime,
        '                                            ByVal updateUserId As String,
        '                                ByVal updatepgId As String,
        '                                ByVal stageconsumedDict As Dictionary(Of String, Decimal),
        '                                ByVal prodPlanconsumedDict As Dictionary(Of String, Decimal))


        '    ' --- 1. 今回取込データの集計（品目ごとの需要数の合計を取得、納期は最も古いものを採用） ---
        '    Dim stageList As New Dictionary(Of String, OrderSummaryRow)
        '    Dim prodplanList As New Dictionary(Of String, OrderSummaryRow)

        '    Dim curSelect As String = ""
        '    Dim curWhere As String = ""
        '    Dim curGroupBy As String = ""
        '    Select Case reconcileType
        '        Case 1
        '            curSelect = " MIN(due_date) AS earliest_due_date,"
        '            'curWhere = ""
        '            If orderType = 2 Then
        '                curWhere = " AND (info_type IS NULL OR info_type = 'I')"
        '            End If
        '            curGroupBy = ""
        '        Case 2
        '            curSelect = " MAX(due_date) AS earliest_due_date,"
        '            'curWhere = " AND (info_type IS NULL OR info_type = 'I')"
        '            If orderType = 2 Then
        '                curWhere = " AND (info_type IS NULL OR info_type = 'I')"
        '            End If
        '            curGroupBy = ""
        '        Case 3
        '            ' YamahaRobotexでは、消込条件は「同月のみ」
        '            curSelect = " TRUNC(due_date, 'MM') AS earliest_due_date,"
        '            'curWhere = ""
        '            If orderType = 2 Then
        '                curWhere = " AND (info_type IS NULL OR info_type = 'I')"
        '            End If
        '            curGroupBy = " ,TRUNC(due_date, 'MM')"
        '        Case Else
        '            curSelect = " MIN(due_date) AS earliest_due_date,"
        '            'curWhere = ""
        '            If orderType = 2 Then
        '                curWhere = " AND (info_type IS NULL OR info_type = 'I')"
        '            End If
        '            curGroupBy = ""
        '    End Select


        '    Dim cursql As String = $"
        '        SELECT
        '            item_no,
        '            {curSelect}
        '            SUM(demand_qty) AS total_demand_qty
        '        FROM orders_stage
        '        WHERE imp_file_stage_id = :p_imp_file_stage_id
        '            AND order_type = :p_order_type
        '            AND status = 'IMPORTED'
        '            AND active_flag = 'Y'
        '            -- ↓ YamahaRobotex 追加した条件（客先発注No 先頭の'R'を除去した後の桁数が6桁）
        '            AND LENGTH(REGEXP_REPLACE(customer_order_no, '^R')) = 6
        '            {curWhere}
        '        GROUP BY order_type,item_no
        '            {curGroupBy}
        '        ORDER BY item_no ASC"

        '    Using cmdCur As New OracleCommand(cursql, tran.Connection)
        '        cmdCur.Transaction = tran
        '        cmdCur.BindByName = True
        '        cmdCur.CommandType = CommandType.Text
        '        cmdCur.Parameters.Clear()

        '        cmdCur.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Long).Value = impFileStageId
        '        cmdCur.Parameters.Add(":p_order_type", OracleDbType.Int32).Value = orderType

        '        Using dr As OracleDataReader = cmdCur.ExecuteReader()
        '            While dr.Read()

        '                Dim itemNo As String = dr("item_no").ToString()
        '                Dim dueDate As DateTime = Convert.ToDateTime(dr("earliest_due_date"))
        '                Dim baseDemandQty As Decimal = Convert.ToDecimal(dr("total_demand_qty"))

        '                Dim row As New OrderSummaryRow With {
        '                    .ItemNo = itemNo,
        '                    .EarliestDueDate = dueDate,
        '                    .TotalDemandQty = Convert.ToDecimal(dr("total_demand_qty"))
        '                }
        '                Dim dictKey As String = itemNo
        '                If reconcileType = 3 Then
        '                    ' 品目No_202310 のような形式で月ごとに枠を管理する
        '                    dictKey = $"{itemNo}_{dueDate:yyyyMM}"
        '                End If

        '                'stageList.Add(dictKey, row)

        '                'ORDERS_STAGEテーブル用
        '                '確定消込で消込された数量がある場合は差し引く
        '                Dim stageDemandQty As Decimal = baseDemandQty
        '                If stageconsumedDict IsNot Nothing AndAlso stageconsumedDict.ContainsKey(itemNo) Then
        '                    stageDemandQty -= stageconsumedDict(itemNo)
        '                End If
        '                If stageDemandQty > 0 Then
        '                    stageList.Add(dictKey, New OrderSummaryRow With {
        '                        .ItemNo = itemNo,
        '                        .EarliestDueDate = dueDate,
        '                        .TotalDemandQty = stageDemandQty
        '                    })
        '                End If

        '                'PROD_PLANテーブル用
        '                '確定消込で消込された数量がある場合は差し引く
        '                Dim prodPlanDemandQty As Decimal = baseDemandQty
        '                If prodPlanconsumedDict IsNot Nothing AndAlso prodPlanconsumedDict.ContainsKey(itemNo) Then
        '                    prodPlanDemandQty -= prodPlanconsumedDict(itemNo)
        '                End If
        '                If prodPlanDemandQty > 0 Then
        '                    prodplanList.Add(dictKey, New OrderSummaryRow With {
        '                        .ItemNo = itemNo,
        '                        .EarliestDueDate = dueDate,
        '                        .TotalDemandQty = prodPlanDemandQty
        '                    })
        '                End If

        '            End While
        '        End Using
        '    End Using

        '    ' --- 2. 今回取込データの内示データを古い順に取得
        '    Dim pastSql As String = $"
        '            SELECT p.rowid, p.item_no, p.demand_qty, p.due_date
        '            FROM orders_stage p
        '            WHERE p.order_type = 1 
        '              AND p.active_flag = 'Y' 
        '              AND p.self_fcst_flag = 'N' 
        '            ORDER BY p.item_no, p.due_date, p.rowid"

        '    Using cmdPast As New OracleCommand(pastSql, tran.Connection)
        '        cmdPast.Transaction = tran
        '        cmdPast.BindByName = True
        '        cmdPast.CommandType = CommandType.Text
        '        cmdPast.Parameters.Clear()

        '        Dim OrderType1UpdateFlag = False
        '        Using drPast As OracleDataReader = cmdPast.ExecuteReader()
        '            While drPast.Read()
        '                Dim itemNo As String = drPast("item_no").ToString()
        '                Dim forecastDate As DateTime = Convert.ToDateTime(drPast("due_date"))

        '                Dim dictKey As String = itemNo
        '                If reconcileType = 3 Then
        '                    dictKey = $"{itemNo}_{forecastDate:yyyyMM}"
        '                End If

        '                ' Dictionaryに該当品目（かつ該当月）の消込枠があるか確認
        '                If stageList.ContainsKey(dictKey) Then
        '                    Dim summary = stageList(dictKey)

        '                    ' --- 消込対象かどうかの判定 (reconcileTypeによる比較) ---
        '                    Dim isTarget As Boolean = False
        '                    ' 年月のみで比較するための変数作成
        '                    Dim fcstMonth As DateTime = New DateTime(forecastDate.Year, forecastDate.Month, 1)
        '                    Dim curMonth As DateTime = New DateTime(summary.EarliestDueDate.Year, summary.EarliestDueDate.Month, 1)

        '                    Select Case reconcileType
        '                        Case 1 : isTarget = True ' 1:順次（全対象）
        '                        Case 2 : isTarget = (fcstMonth <= curMonth) ' 2:同月まで
        '                        Case 3 : isTarget = (fcstMonth = curMonth)  ' 3:同月のみ
        '                    End Select

        '                    ' 対象であり、かつまだ消込枠(注文合計)が残っている場合のみ処理
        '                    If isTarget AndAlso summary.TotalDemandQty > 0 Then
        '                        Dim rid As String = drPast("rowid").ToString()
        '                        Dim pastQty As Decimal = Convert.ToDecimal(drPast("demand_qty"))
        '                        Dim remainLimit As Decimal = summary.TotalDemandQty ' 現在の消込可能残数

        '                        Dim newDemandQty As Decimal = 0

        '                        ' --- 消込計算ロジック ---
        '                        If pastQty > remainLimit Then
        '                            ' 内示残数の方が大きい場合：内示を一部減らし、消込枠を使い切る
        '                            newDemandQty = pastQty - remainLimit
        '                            summary.TotalDemandQty = 0
        '                        Else
        '                            ' 消込枠の方が多い場合：この内示レコードを0にし、残った枠を次の納期分へ
        '                            newDemandQty = 0
        '                            summary.TotalDemandQty -= pastQty
        '                        End If

        '                        ' --- データベース更新 (rowid指定でピンポイント更新) ---
        '                        UpdateOrderRow(tran, rid, newDemandQty, updatedAt, updateUserId, updatepgId)
        '                        OrderType1UpdateFlag = True
        '                    End If
        '                End If
        '            End While
        '            If (OrderType1UpdateFlag = True) Then
        '                ' 残りの 内示レコードを Post_plan_due_set　に更新
        '                Dim additinalParam As String = "And active_flag = 'Y' And status <> 'RECONCILED' And order_type = 1"
        '                UpdateProdPlanPostPlanDueSet(tran, customerSettingId, updatedAt, updateUserId, updatepgId, additinalParam)
        '            End If
        '        End Using
        '    End Using
        'End Sub

        ''' <summary>
        ''' レコード更新用(rowid指定でピンポイント更新)
        ''' </summary>
        ''' <param name="tran">トランザクション</param>
        ''' <param name="rowid">更新対象の行ID</param>
        ''' <param name="qty">需要数</param>
        ''' <param name="updatedAt">更新日時</param>
        ''' <param name="updateUserId">更新ユーザーID</param>
        ''' <param name="updatepgId">更新プログラムID</param>
        Private Sub UpdateOrderRow(ByVal tran As OracleTransaction,
                                   ByVal rowid As String,
                                   ByVal qty As Decimal,
                                   ByVal updatedAt As DateTime,
                                   ByVal updateUserId As String,
                                   ByVal updatepgId As String)
            Dim sql As String = "
                    UPDATE orders_stage SET 
                        demand_qty = :p_qty,
                        status = CASE WHEN :p_qty <= 0 THEN 'RECONCILED' ELSE status END,
                        active_flag = CASE WHEN :p_qty <= 0 THEN 'N' ELSE active_flag END,
                        updated_at = :p_updated_at,
                        updated_user_id = :p_user_id,
                        updated_pg_id = :p_updated_pg_id
                    WHERE rowid = :p_rid "

            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                cmd.Parameters.Add(":p_qty", OracleDbType.Decimal).Value = qty
                cmd.Parameters.Add(":p_rid", OracleDbType.Varchar2).Value = rowid
                cmd.Parameters.Add(":p_updated_at", OracleDbType.Date).Value = updatedAt
                cmd.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(updateUserId, 9)
                cmd.Parameters.Add(":p_updated_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(updatepgId, 150)

                cmd.ExecuteNonQuery()
            End Using
        End Sub

        '2026/11/19 酒井  PLOD_PLANでも内示消込をする
        ''' <summary>
        ''' レコード更新用(rowid指定でピンポイント更新)
        ''' </summary>
        ''' <param name="tran">トランザクション</param>
        ''' <param name="customerSettingId"></param>
        ''' <param name="rowid">更新対象の行ID</param>
        ''' <param name="qty">需要数</param>
        ''' <param name="updatedAt">更新日時</param>
        ''' <param name="updateUserId">更新ユーザーID</param>
        ''' <param name="updatepgId">更新プログラムID</param>
        Private Sub UpdateProdPlanRow(ByVal tran As OracleTransaction,
                                    ByVal customerSettingId As Long,
                                    ByVal rowid As String,
                                    ByVal qty As Decimal,
                                    ByVal updatedAt As DateTime,
                                    ByVal updateUserId As String,
                                    ByVal updatepgId As String)

            ' 2026/11/20 sagisaka
            Dim sql As String = "
                    UPDATE prod_plan SET 
                        demand_qty = :p_qty,
                        status = CASE WHEN :p_qty <= 0 THEN 'RECONCILED' ELSE 'POST_PLAN_DUE_SET' END,
                        active_flag = CASE WHEN :p_qty <= 0 THEN 'N' ELSE active_flag END,
                        updated_at = :p_updated_at,
                        updated_user_id = :p_user_id,
                        updated_pg_id = :p_updated_pg_id
                    WHERE rowid = :p_rid  "

            'Dim sql As String = "
            '        UPDATE prod_plan SET 
            '            demand_qty = :p_qty,
            '            status = CASE WHEN :p_qty <= 0 THEN 'RECONCILED' ELSE status END,
            '            active_flag = CASE WHEN :p_qty <= 0 THEN 'N' ELSE active_flag END,
            '            updated_at = :p_updated_at,
            '            updated_user_id = :p_user_id,
            '            updated_pg_id = :p_updated_pg_id
            '        WHERE rowid = :p_rid"

            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                cmd.Parameters.Add(":p_qty", OracleDbType.Decimal).Value = qty
                cmd.Parameters.Add(":p_rid", OracleDbType.Varchar2).Value = rowid
                cmd.Parameters.Add(":p_updated_at", OracleDbType.Date).Value = updatedAt
                cmd.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(updateUserId, 9)
                cmd.Parameters.Add(":p_updated_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(updatepgId, 150)
                cmd.Parameters.Add(":p_customerSettingId", OracleDbType.Int64).Value = customerSettingId

                cmd.ExecuteNonQuery()
            End Using
        End Sub
        '--

        ''' <summary>
        ''' 一括 更新
        ''' </summary>
        ''' <param name="tran"></param>
        ''' <param name="customerSettingId"></param>
        ''' <param name="updatedAt"></param>
        ''' <param name="updateUserId"></param>
        ''' <param name="updatepgId"></param>
        Private Sub UpdateProdPlanPostPlanDueSet(ByVal tran As OracleTransaction,
                                    ByVal customerSettingId As Long,
                                    ByVal updatedAt As DateTime,
                                    ByVal updateUserId As String,
                                    ByVal updatepgId As String,
                                    Optional additinalParam As String = "")


            Dim sql As String = "
                    UPDATE prod_plan SET 
                        status = 'POST_PLAN_DUE_SET',
                        updated_at = :p_updated_at,
                        updated_user_id = :p_user_id,
                        updated_pg_id = :p_updated_pg_id
                    WHERE customer_setting_id = :p_customerSettingId " + additinalParam

            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()
                cmd.Parameters.Add(":p_updated_at", OracleDbType.Date).Value = updatedAt
                cmd.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(updateUserId, 9)
                cmd.Parameters.Add(":p_updated_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(updatepgId, 150)
                cmd.Parameters.Add(":p_customerSettingId", OracleDbType.Int64).Value = customerSettingId

                cmd.ExecuteNonQuery()
            End Using

        End Sub


        ''' <summary>
        ''' 今回取込したレコードのステータス更新(確定 新規)を実行する
        ''' </summary>
        ''' <param name="tran">実行中のトランザクション</param>
        ''' <param name="impFileStageId">処理中の一時取込ファイルID</param>
        Public Sub UpdateKakuteiNewOrders(ByVal tran As OracleTransaction, ByVal impFileStageId As Long)

            Const sql As String =
                        " UPDATE orders_stage " &
                        " SET status = 'PROCESSED' " &
                        " ,info_type = 'I' " &
                        " WHERE imp_file_stage_id = :p_imp_file_stage_id " &
                        " AND order_type = 2 " &
                        " AND active_flag = 'Y'" &
                        " AND (info_type = 'I' OR info_type IS NULL)"

            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                ' パラメータ設定
                cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId
                ' 更新実行
                'Dim count As Integer = cmd.ExecuteNonQuery()
                cmd.ExecuteNonQuery()

            End Using
        End Sub

        '''' <summary>
        '''' 確定消込（客先発注No、客先品目Noでの消込）を実行する
        '''' </summary>
        '''' <param name="tran">トランザクション</param>
        '''' <param name="customerSettingId">処理中の取引先設定ID</param>
        '''' <param name="impFileStageId">今回取込の IMP_FILE_STAGE_ID</param>
        '''' <param name="updatedAt">更新日時</param>
        '''' <param name="updateUserId">更新ユーザーID</param>
        '''' <param name="updatepgId">更新プログラムID</param>
        'Public Function ExecuteOrderReconciliationByOrderNo(ByVal tran As OracleTransaction,
        '                                                ByVal customerSettingId As Long,
        '                                                ByVal impFileStageId As Long,
        '                                                ByVal updatedAt As DateTime,
        '                                                ByVal updateUserId As String,
        '                                                ByVal updatepgId As String) As Dictionary(Of String, Decimal)

        '    ' 1. 同一の CUSTOMER_SETTING_ID、CUSTOMER_ORDER_NO、CUSTOMER_ITEM_NOを持つ過去の確定データを特定
        '    ' 2. DEMAND_QTY を (過去 - 今回) で減数
        '    ' 3. 需要数が0以下になった場合は STATUS='RECONCILED', ACTIVE_FLAG='N' に更新
        '    ' 4. 需要数がマイナスになる場合はその残数で次の内示消込を行う

        '    Dim consumedDict As New Dictionary(Of String, Decimal)

        '    ' 1. 品目No(item_no)毎の「確定と相殺される」算出　cur(納入指示の今回データ) past(確定の過去データ)
        '    Dim sqlSelect As String =
        '            " WITH cur AS ( " &
        '            "   SELECT customer_setting_id, customer_order_no, customer_item_no, MAX(item_no) AS item_no, SUM(demand_qty) AS cur_qty " &
        '            "   FROM orders_stage " &
        '            "   WHERE imp_file_stage_id = :p_imp_file_stage_id " &
        '            "     AND order_type = 3 AND NVL(info_type, 'U') = 'U' AND active_flag = 'Y' " &
        '            "   GROUP BY customer_setting_id, customer_order_no, customer_item_no " &
        '            " ), " &
        '            " past AS ( " &
        '            "   SELECT customer_setting_id, customer_order_no, customer_item_no, SUM(demand_qty) AS past_qty " &
        '            "   FROM orders_stage " &
        '            "   WHERE (imp_file_id <> :p_imp_file_stage_id OR imp_file_stage_id <> :p_imp_file_stage_id) " &
        '            "     AND order_type = 2 AND active_flag = 'Y' AND customer_setting_id = :p_customer_setting_id " &
        '            "   GROUP BY customer_setting_id, customer_order_no, customer_item_no " &
        '            " ) " &
        '            " SELECT c.item_no, " &
        '            "        LEAST(NVL(c.cur_qty, 0), NVL(p.past_qty, 0)) AS consumed_qty " &
        '            " FROM cur c " &
        '            " JOIN past p ON c.customer_setting_id = p.customer_setting_id " &
        '            "            AND c.customer_order_no = p.customer_order_no " &
        '            "            AND c.customer_item_no = p.customer_item_no "

        '    Using cmdSel As New OracleCommand(sqlSelect, tran.Connection)
        '        cmdSel.Transaction = tran
        '        cmdSel.BindByName = True
        '        cmdSel.CommandType = CommandType.Text
        '        cmdSel.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId
        '        cmdSel.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId

        '        Using dr As OracleDataReader = cmdSel.ExecuteReader()
        '            While dr.Read()

        '                '相殺処理用のDictionaryへ格納
        '                Dim itemNo As String = dr("item_no").ToString()
        '                Dim consumed As Decimal = Convert.ToDecimal(dr("consumed_qty"))
        '                If consumedDict.ContainsKey(itemNo) Then
        '                    consumedDict(itemNo) += consumed
        '                Else
        '                    consumedDict(itemNo) = consumed
        '                End If

        '            End While
        '        End Using
        '    End Using

        '    ' 2. 確定データ(order_type=2)のみを更新する、需要数がマイナスになる場合はゼロに置き換え
        '    Dim sqlUpdate As String =
        '        " MERGE INTO orders_stage tgt " &
        '        " USING ( " &
        '        "   WITH cur AS ( " &
        '        "     SELECT customer_setting_id, customer_order_no, customer_item_no, SUM(demand_qty) AS cur_qty " &
        '        "     FROM orders_stage " &
        '        "     WHERE imp_file_stage_id = :p_imp_file_stage_id " &
        '        "       AND order_type = 3 AND NVL(info_type, 'U') = 'U' AND active_flag = 'Y' " &
        '        "     GROUP BY customer_setting_id, customer_order_no, customer_item_no " &
        '        "   ), " &
        '        "   past AS ( " &
        '        "     SELECT rowid AS rid, customer_setting_id, customer_order_no, customer_item_no, demand_qty " &
        '        "     FROM orders_stage " &
        '        "     WHERE (imp_file_id <> :p_imp_file_stage_id OR imp_file_stage_id <> :p_imp_file_stage_id) " &
        '        "       AND order_type = 2 AND active_flag = 'Y' AND customer_setting_id = :p_customer_setting_id " &
        '        "   ) " &
        '        "   SELECT p.rid, p.demand_qty AS past_qty, c.cur_qty " &
        '        "   FROM past p " &
        '        "   JOIN cur c ON c.customer_setting_id = p.customer_setting_id " &
        '        "             AND c.customer_order_no = p.customer_order_no " &
        '        "             AND c.customer_item_no = p.customer_item_no " &
        '        " ) m " &
        '        " ON (tgt.rowid = m.rid) " &
        '        " WHEN MATCHED THEN " &
        '        "   UPDATE SET " &
        '        "     tgt.demand_qty      = GREATEST(NVL(m.past_qty, 0) - NVL(m.cur_qty, 0), 0), " &
        '        "     tgt.status          = CASE WHEN (NVL(m.past_qty, 0) - NVL(m.cur_qty, 0)) <= 0 THEN 'RECONCILED' ELSE tgt.status END, " &
        '        "     tgt.active_flag     = CASE WHEN (NVL(m.past_qty, 0) - NVL(m.cur_qty, 0)) <= 0 THEN 'N' ELSE tgt.active_flag END, " &
        '        "     tgt.updated_at      = :p_updated_at, " &
        '        "     tgt.updated_user_id = :p_user_id, " &
        '        "     tgt.updated_pg_id   = :p_updated_pg_id "

        '    Using cmdUpd As New OracleCommand(sqlUpdate, tran.Connection)
        '        cmdUpd.Transaction = tran
        '        cmdUpd.BindByName = True
        '        cmdUpd.CommandType = CommandType.Text
        '        cmdUpd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId
        '        cmdUpd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId
        '        cmdUpd.Parameters.Add(":p_updated_at", OracleDbType.Date).Value = updatedAt
        '        cmdUpd.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(updateUserId, 9)
        '        cmdUpd.Parameters.Add(":p_updated_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(updatepgId, 150)

        '        cmdUpd.ExecuteNonQuery()
        '    End Using

        '    Return consumedDict

        'End Function

        '2026/11/19 酒井  PLOD_PLANでも確定消込をする
        ''' <summary>
        ''' 確定消込（客先発注No、客先品目Noでの消込）を実行する
        ''' </summary>
        ''' <param name="tran">トランザクション</param>
        ''' <param name="customerSettingId">処理中の取引先設定ID</param>
        ''' <param name="impFileStageId">今回取込の IMP_FILE_STAGE_ID</param>
        ''' <param name="updatedAt">更新日時</param>
        ''' <param name="updateUserId">更新ユーザーID</param>
        ''' <param name="updatepgId">更新プログラムID</param>
        Public Sub ExecuteOrderReconciliationByOrderNo(ByVal tran As OracleTransaction,
                                                        ByVal customerSettingId As Long,
                                                        ByVal impFileStageId As Long,
                                                        ByVal updatedAt As DateTime,
                                                        ByVal updateUserId As String,
                                                        ByVal updatepgId As String,
                                                        ByRef stageConsumedDict As Dictionary(Of String, Decimal),
                                                        ByRef prodPlanConsumedDict As Dictionary(Of String, Decimal))

            stageConsumedDict = New Dictionary(Of String, Decimal)()
            prodPlanConsumedDict = New Dictionary(Of String, Decimal)()

            ' 1. 同一の CUSTOMER_SETTING_ID、CUSTOMER_ORDER_NO、CUSTOMER_ITEM_NOを持つ過去の確定データを特定
            ' 2. DEMAND_QTY を (過去 - 今回) で減数
            ' 3. 需要数が0以下になった場合は STATUS='RECONCILED', ACTIVE_FLAG='N' に更新
            ' 4. 需要数がマイナスになる場合はその残数で次の内示消込を行う

            'ORDERS_STAGEテーブル用

            ' 1. 品目No(item_no)毎の「確定と相殺される」算出　cur(納入指示の今回データ) past(確定の過去データ)
            Dim sqlSelect As String =
                    " WITH cur AS ( " &
                    "   SELECT customer_setting_id, customer_order_no, customer_item_no, MAX(item_no) AS item_no, SUM(demand_qty) AS cur_qty " &
                    "   FROM orders_stage " &
                    "   WHERE imp_file_stage_id = :p_imp_file_stage_id " &
                    "     AND order_type = 3 AND NVL(info_type, 'U') = 'U' AND active_flag = 'Y' " &
                    "   GROUP BY customer_setting_id, customer_order_no, customer_item_no " &
                    " ), " &
                    " past AS ( " &
                    "   SELECT customer_setting_id, customer_order_no, customer_item_no, SUM(demand_qty) AS past_qty " &
                    "   FROM orders_stage " &
                    "   WHERE (imp_file_id <> :p_imp_file_stage_id OR imp_file_stage_id <> :p_imp_file_stage_id) " &
                    "     AND order_type = 2 AND active_flag = 'Y' AND customer_setting_id = :p_customer_setting_id " &
                    "   GROUP BY customer_setting_id, customer_order_no, customer_item_no " &
                    " ) " &
                    " SELECT c.item_no, " &
                    "        LEAST(NVL(c.cur_qty, 0), NVL(p.past_qty, 0)) AS consumed_qty " &
                    " FROM cur c " &
                    " JOIN past p ON c.customer_setting_id = p.customer_setting_id " &
                    "            AND c.customer_order_no = p.customer_order_no " &
                    "            AND c.customer_item_no = p.customer_item_no "

            Using cmdSel As New OracleCommand(sqlSelect, tran.Connection)
                cmdSel.Transaction = tran
                cmdSel.BindByName = True
                cmdSel.CommandType = CommandType.Text
                cmdSel.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId
                cmdSel.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId

                Using dr As OracleDataReader = cmdSel.ExecuteReader()
                    While dr.Read()

                        '相殺処理用のDictionaryへ格納
                        Dim itemNo As String = dr("item_no").ToString()
                        Dim consumed As Decimal = Convert.ToDecimal(dr("consumed_qty"))
                        If stageConsumedDict.ContainsKey(itemNo) Then
                            stageConsumedDict(itemNo) += consumed
                        Else
                            stageConsumedDict(itemNo) = consumed
                        End If

                    End While
                End Using
            End Using

            ' 2. 確定データ(order_type=2)のみを更新する、需要数がマイナスになる場合はゼロに置き換え
            Dim sqlUpdate As String =
                " MERGE INTO orders_stage tgt " &
                " USING ( " &
                "   WITH cur AS ( " &
                "     SELECT customer_setting_id, customer_order_no, customer_item_no, SUM(demand_qty) AS cur_qty " &
                "     FROM orders_stage " &
                "     WHERE imp_file_stage_id = :p_imp_file_stage_id " &
                "       AND order_type = 3 AND NVL(info_type, 'U') = 'U' AND active_flag = 'Y' " &
                "     GROUP BY customer_setting_id, customer_order_no, customer_item_no " &
                "   ), " &
                "   past AS ( " &
                "     SELECT rowid AS rid, customer_setting_id, customer_order_no, customer_item_no, demand_qty " &
                "     FROM orders_stage " &
                "     WHERE (imp_file_id <> :p_imp_file_stage_id OR imp_file_stage_id <> :p_imp_file_stage_id) " &
                "       AND order_type = 2 AND active_flag = 'Y' AND customer_setting_id = :p_customer_setting_id " &
                "   ) " &
                "   SELECT p.rid, p.demand_qty AS past_qty, c.cur_qty " &
                "   FROM past p " &
                "   JOIN cur c ON c.customer_setting_id = p.customer_setting_id " &
                "             AND c.customer_order_no = p.customer_order_no " &
                "             AND c.customer_item_no = p.customer_item_no " &
                " ) m " &
                " ON (tgt.rowid = m.rid) " &
                " WHEN MATCHED THEN " &
                "   UPDATE SET " &
                "     tgt.demand_qty      = GREATEST(NVL(m.past_qty, 0) - NVL(m.cur_qty, 0), 0), " &
                "     tgt.status          = CASE WHEN (NVL(m.past_qty, 0) - NVL(m.cur_qty, 0)) <= 0 THEN 'RECONCILED' ELSE tgt.status END, " &
                "     tgt.active_flag     = CASE WHEN (NVL(m.past_qty, 0) - NVL(m.cur_qty, 0)) <= 0 THEN 'N' ELSE tgt.active_flag END, " &
                "     tgt.updated_at      = :p_updated_at, " &
                "     tgt.updated_user_id = :p_user_id, " &
                "     tgt.updated_pg_id   = :p_updated_pg_id "

            Using cmdUpd As New OracleCommand(sqlUpdate, tran.Connection)
                cmdUpd.Transaction = tran
                cmdUpd.BindByName = True
                cmdUpd.CommandType = CommandType.Text
                cmdUpd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId
                cmdUpd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId
                cmdUpd.Parameters.Add(":p_updated_at", OracleDbType.Date).Value = updatedAt
                cmdUpd.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(updateUserId, 9)
                cmdUpd.Parameters.Add(":p_updated_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(updatepgId, 150)

                cmdUpd.ExecuteNonQuery()
            End Using


            'PROD_PLANテーブル(生産計画)用
            '3. 品目No(item_no)毎の「確定と相殺される」算出　cur(納入指示の今回データ) past(PROD_PLANテーブル(生産計画)の確定データ)
            Dim sqlSelectProdPlan As String =
                    " WITH cur AS ( " &
                    "   SELECT customer_setting_id, customer_order_no, customer_item_no, MAX(item_no) AS item_no, SUM(demand_qty) AS cur_qty " &
                    "   FROM orders_stage " &
                    "   WHERE imp_file_stage_id = :p_imp_file_stage_id " &
                    "     AND order_type = 3 AND NVL(info_type, 'U') = 'U' AND active_flag = 'Y' " &
                    "   GROUP BY customer_setting_id, customer_order_no, customer_item_no " &
                    " ), " &
                    " past AS ( " &
                    "   SELECT customer_setting_id, customer_order_no, customer_item_no, SUM(demand_qty) AS past_qty " &
                    "   FROM prod_plan " &
                    "   WHERE order_type = 2 AND active_flag = 'Y' AND customer_setting_id = :p_customer_setting_id " &
                    "   GROUP BY customer_setting_id, customer_order_no, customer_item_no " &
                    " ) " &
                    " SELECT c.item_no, " &
                    "        LEAST(NVL(c.cur_qty, 0), NVL(p.past_qty, 0)) AS consumed_qty " &
                    " FROM cur c " &
                    " JOIN past p ON c.customer_setting_id = p.customer_setting_id " &
                    "            AND c.customer_order_no = p.customer_order_no " &
                    "            AND c.customer_item_no = p.customer_item_no "

            Using cmdSelProd As New OracleCommand(sqlSelectProdPlan, tran.Connection)
                cmdSelProd.Transaction = tran
                cmdSelProd.BindByName = True
                cmdSelProd.CommandType = CommandType.Text
                cmdSelProd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId
                cmdSelProd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId

                Using drProd As OracleDataReader = cmdSelProd.ExecuteReader()
                    While drProd.Read()
                        Dim itemNo As String = drProd("item_no").ToString()
                        Dim consumed As Decimal = Convert.ToDecimal(drProd("consumed_qty"))
                        If prodPlanConsumedDict.ContainsKey(itemNo) Then
                            prodPlanConsumedDict(itemNo) += consumed
                        Else
                            prodPlanConsumedDict(itemNo) = consumed
                        End If
                    End While
                End Using
            End Using

            ' 4. PLOD_PLANテーブル(生産計画)の確定データ(order_type=2)のみを更新する、需要数がマイナスになる場合はゼロに置き換え
            Dim sqlPlodPlanUpdate As String =
                " MERGE INTO prod_plan tgt " &
                " USING ( " &
                "   WITH cur AS ( " &
                "     SELECT customer_setting_id, customer_order_no, customer_item_no, SUM(demand_qty) AS cur_qty " &
                "     FROM orders_stage " &
                "     WHERE imp_file_stage_id = :p_imp_file_stage_id " &
                "       AND order_type = 3 AND NVL(info_type, 'U') = 'U' AND active_flag = 'Y' " &
                "     GROUP BY customer_setting_id, customer_order_no, customer_item_no " &
                "   ), " &
                "   past AS ( " &
                "     SELECT rowid AS rid, customer_setting_id, customer_order_no, customer_item_no, demand_qty " &
                "     FROM prod_plan " &
                "     WHERE order_type = 2 AND active_flag = 'Y' AND customer_setting_id = :p_customer_setting_id " &
                "   ) " &
                "   SELECT p.rid, p.demand_qty AS past_qty, c.cur_qty " &
                "   FROM past p " &
                "   JOIN cur c ON c.customer_setting_id = p.customer_setting_id " &
                "             AND c.customer_order_no = p.customer_order_no " &
                "             AND c.customer_item_no = p.customer_item_no " &
                " ) m " &
                " ON (tgt.rowid = m.rid) " &
                " WHEN MATCHED THEN " &
                "   UPDATE SET " &
                "     tgt.demand_qty      = GREATEST(NVL(m.past_qty, 0) - NVL(m.cur_qty, 0), 0), " &
                "     tgt.status          = CASE WHEN (NVL(m.past_qty, 0) - NVL(m.cur_qty, 0)) <= 0 THEN 'RECONCILED' ELSE 'POST_PLAN_DUE_SET' END, " &
                "     tgt.active_flag     = CASE WHEN (NVL(m.past_qty, 0) - NVL(m.cur_qty, 0)) <= 0 THEN 'N' ELSE tgt.active_flag END, " &
                "     tgt.updated_at      = :p_updated_at, " &
                "     tgt.updated_user_id = :p_user_id, " &
                "     tgt.updated_pg_id   = :p_updated_pg_id "

            '"     tgt.status          = CASE WHEN (NVL(m.past_qty, 0) - NVL(m.cur_qty, 0)) <= 0 THEN 'RECONCILED' ELSE tgt.status END, " &

            Using cmdPlodPlanUpd As New OracleCommand(sqlPlodPlanUpdate, tran.Connection)
                cmdPlodPlanUpd.Transaction = tran
                cmdPlodPlanUpd.BindByName = True
                cmdPlodPlanUpd.CommandType = CommandType.Text
                cmdPlodPlanUpd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId
                cmdPlodPlanUpd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId
                cmdPlodPlanUpd.Parameters.Add(":p_updated_at", OracleDbType.Date).Value = updatedAt
                cmdPlodPlanUpd.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(updateUserId, 9)
                cmdPlodPlanUpd.Parameters.Add(":p_updated_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(updatepgId, 150)

                cmdPlodPlanUpd.ExecuteNonQuery()
            End Using

        End Sub
        '--

        ''' <summary>
        ''' 今回取込した納入指示データ取得
        ''' </summary>
        ''' <param name="tran">トランザクション</param>
        ''' <param name="ImpFileStageId">処理中の取込ワークファイルID</param>
        Public Function GetNonyuSijiData(ByVal tran As OracleTransaction, ByVal ImpFileStageId As Long) As DataTable

            Dim dt As New DataTable()

            Const sql As String =
                        "  SELECT * FROM orders_stage " &
                        "  WHERE imp_file_stage_id = :p_imp_file_stage_id " &
                        "  AND order_type = 3 " &
                        "  AND active_flag = 'Y' " &
                        "  ORDER BY due_date ASC "

            Using cmd As New OracleCommand(sql, tran.Connection)

                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = ImpFileStageId

                Using reader As OracleDataReader = cmd.ExecuteReader()
                    dt.Load(reader)
                End Using
            End Using

            Return dt
        End Function

        ''' <summary>
        ''' 今回取込したレコードのステータス更新(納入指示 新規)を実行する
        ''' </summary>
        ''' <param name="tran">実行中のトランザクション</param>
        ''' <param name="impFileStageId">処理中の一時取込ファイルID</param>
        Public Sub UpdateNonyuSijiNewOrders(ByVal tran As OracleTransaction, ByVal impFileStageId As Long)
            ' 仕様書 P5「確定新規」の条件に基づくUPDATE文
            Const sql As String =
                        " UPDATE orders_stage " &
                        " SET status = 'PROCESSED' " &
                        " WHERE imp_file_stage_id = :p_imp_file_stage_id " &
                        " AND order_type = 3 " &
                        " AND (info_type = 'I' OR info_type IS NULL) " &
                        " AND active_flag = 'Y'"

            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                ' パラメータ設定
                cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId
                ' 更新実行
                Dim count As Integer = cmd.ExecuteNonQuery()

                ' ログ出力（必要に応じて）
                Console.WriteLine($"{count} 件の確定新規レコードを更新しました。")
            End Using
        End Sub

        '2026/05/26 酒井 フェーズ2 受注残対応
        ''' <summary>
        ''' 受注残消込処理を実行する
        ''' </summary>
        ''' <param name="tran">トランザクション</param>
        ''' <param name="customerSettingId">処理中の取引先設定ID</param>
        ''' <param name="impFileStageId">処理中の取込ワークファイルID</param>
        ''' <param name="reconcileType">消込条件（1:順次, 2:同月まで, 3:同月のみ）</param>
        ''' <param name="updatedAt">更新日時</param>
        ''' <param name="updateUserId">更新ユーザーID</param>
        ''' <param name="updatepgId">更新プログラムID</param>
        Public Sub BacklogForecast(ByVal tran As OracleTransaction,
                                        ByVal customerSettingId As Long,
                                        ByVal impFileStageId As Long,
                                        ByVal reconcileType As Integer,
                                        ByVal updatedAt As DateTime,
                                        ByVal updateUserId As String,
                                        ByVal updatepgId As String)


            ' --- 1. 今回取込データの集計（品目ごとの需要数の合計を取得、納期は最も古いものを採用） ---
            Dim curList As New Dictionary(Of String, OrderSummaryRow)

            Dim curSelect As String = ""
            Dim curWhere As String = ""
            Dim curGroupBy As String = ""
            Select Case reconcileType
                Case 1
                    curSelect = " MIN(pre_daily_delivery_date) AS earliest_pre_daily_delivery_date,"
                    curWhere = ""
                    curGroupBy = ""
                Case 2
                    curSelect = " MAX(pre_daily_delivery_date) AS earliest_pre_daily_delivery_date,"
                    curWhere = ""
                    curGroupBy = ""
                Case 3
                    curSelect = " TRUNC(pre_daily_delivery_date, 'MM') AS earliest_pre_daily_delivery_date,"
                    curWhere = ""
                    curGroupBy = " ,TRUNC(pre_daily_delivery_date, 'MM')"
                Case Else
                    curSelect = " MIN(pre_daily_delivery_date) AS earliest_pre_daily_delivery_date,"
                    curWhere = ""
                    curGroupBy = ""
            End Select

            Dim cursql As String = $"
                SELECT
                    item_no,
                    {curSelect}
                    SUM(stra_order_backlog) AS total_stra_order_backlog
                FROM order_backlog_view
                WHERE 1=1
                    {curWhere}
                GROUP BY item_no
                    {curGroupBy}
                ORDER BY item_no ASC"

            Using cmdCur As New OracleCommand(cursql, tran.Connection)
                cmdCur.Transaction = tran
                cmdCur.BindByName = True
                cmdCur.CommandType = CommandType.Text
                cmdCur.Parameters.Clear()

                Using dr As OracleDataReader = cmdCur.ExecuteReader()
                    While dr.Read()

                        Dim itemNo As String = dr("item_no").ToString()
                        Dim dueDate As DateTime = Convert.ToDateTime(dr("earliest_pre_daily_delivery_date"))

                        Dim row As New OrderSummaryRow With {
                            .ItemNo = itemNo,
                            .EarliestDueDate = dueDate,
                            .TotalDemandQty = Convert.ToDecimal(dr("total_stra_order_backlog"))
                        }
                        Dim dictKey As String = itemNo
                        If reconcileType = 3 Then
                            ' 品目No_202310 のような形式で月ごとに枠を管理する
                            dictKey = $"{itemNo}_{dueDate:yyyyMM}"
                        End If

                        curList.Add(dictKey, row)

                    End While
                End Using
            End Using

            ' --- 2. 今回取込データの内示データを古い順に取得
            Dim pastSql As String = $"
                    SELECT p.rowid, p.item_no, p.demand_qty, p.due_date
                    FROM orders_stage p
                    WHERE p.order_type = 1 
                      AND p.active_flag = 'Y' 
                      AND p.self_fcst_flag = 'N' 
                    ORDER BY p.item_no, p.due_date, p.rowid"

            Using cmdPast As New OracleCommand(pastSql, tran.Connection)
                cmdPast.Transaction = tran
                cmdPast.BindByName = True
                cmdPast.CommandType = CommandType.Text
                cmdPast.Parameters.Clear()

                Using drPast As OracleDataReader = cmdPast.ExecuteReader()
                    While drPast.Read()
                        Dim itemNo As String = drPast("item_no").ToString()
                        Dim forecastDate As DateTime = Convert.ToDateTime(drPast("due_date"))

                        Dim dictKey As String = itemNo
                        If reconcileType = 3 Then
                            dictKey = $"{itemNo}_{forecastDate:yyyyMM}"
                        End If

                        ' Dictionaryに該当品目（かつ該当月）の消込枠があるか確認
                        If curList.ContainsKey(dictKey) Then
                            Dim summary = curList(dictKey)

                            ' --- 消込対象かどうかの判定 (reconcileTypeによる比較) ---
                            Dim isTarget As Boolean = False
                            ' 年月のみで比較するための変数作成
                            Dim fcstMonth As DateTime = New DateTime(forecastDate.Year, forecastDate.Month, 1)
                            Dim curMonth As DateTime = New DateTime(summary.EarliestDueDate.Year, summary.EarliestDueDate.Month, 1)

                            Select Case reconcileType
                                Case 1 : isTarget = True ' 1:順次（全対象）
                                Case 2 : isTarget = (fcstMonth <= curMonth) ' 2:同月まで
                                Case 3 : isTarget = (fcstMonth = curMonth)  ' 3:同月のみ
                            End Select

                            ' 対象であり、かつまだ消込枠(注文合計)が残っている場合のみ処理
                            If isTarget AndAlso summary.TotalDemandQty > 0 Then
                                Dim rid As String = drPast("rowid").ToString()
                                Dim pastQty As Decimal = Convert.ToDecimal(drPast("demand_qty"))
                                Dim remainLimit As Decimal = summary.TotalDemandQty ' 現在の消込可能残数

                                Dim newDemandQty As Decimal = 0

                                ' --- 消込計算ロジック ---
                                If pastQty > remainLimit Then
                                    ' 内示残数の方が大きい場合：内示を一部減らし、消込枠を使い切る
                                    newDemandQty = pastQty - remainLimit
                                    summary.TotalDemandQty = 0
                                Else
                                    ' 消込枠の方が多い場合：この内示レコードを0にし、残った枠を次の納期分へ
                                    newDemandQty = 0
                                    summary.TotalDemandQty -= pastQty
                                End If

                                ' --- データベース更新 (rowid指定でピンポイント更新) ---
                                UpdateOrderRow(tran, rid, newDemandQty, updatedAt, updateUserId, updatepgId)
                            End If
                        End If
                    End While
                End Using

            End Using

        End Sub
        '--
        ''' <summary>
        ''' 指示日の再セット を実行する
        ''' YamahaRobotex 用
        ''' </summary>
        ''' <param name="tran">トランザクション</param>
        ''' <param name="customerSettingId">処理中の取引先設定ID</param>
        ''' <param name="impFileStageId">処理中の取込ワークファイルID</param>
        ''' <param name="reconcileType">消込条件（1:順次, 2:同月まで, 3:同月のみ）</param>
        ''' <param name="updatedAt">更新日時</param>
        ''' <param name="updateUserId">更新ユーザーID</param>
        ''' <param name="updatepgId">更新プログラムID</param>
        Public Sub ResetShipScheduledateYamahaRobotex(ByVal tran As OracleTransaction,
                                        ByVal customerSettingId As Long,
                                        ByVal impFileStageId As Long,
                                        ByVal reconcileType As Integer,
                                        ByVal updatedAt As DateTime,
                                        ByVal updateUserId As String,
                                        ByVal updatepgId As String)

            Dim dtConfirmed As New DataTable()

            ' ==========================================
            ' ブロック 1) 確定レコードを検索し DataTable に取得
            ' 
            ' ==========================================
            'Dim selectSql As String = "
            '    SELECT customer_item_no,  TO_CHAR(due_date, 'YYYYMM') AS due_month 
            '    FROM orders_stage 
            '    WHERE order_type = 2 
            '      AND customer_Setting_Id = :p_customerSettingId 
            '      AND active_flag = 'Y' 
            '      AND status = 'IMPORTED'
            '    GROUP BY customer_item_no, TO_CHAR(due_date, 'YYYYMM')
            '"

            Dim selectSql As String = "
                SELECT 
                    customer_item_no,  
                    TO_CHAR(due_date, 'YYYYMM') AS due_month,
                    MIN(due_date) AS due_date -- グループ内の最小（先頭）の日付を取得
                FROM orders_stage 
                WHERE order_type = 2 
                  AND customer_Setting_Id = :p_customerSettingId 
                  AND active_flag = 'Y' 
                  AND status = 'IMPORTED'
                GROUP BY customer_item_no, TO_CHAR(due_date, 'YYYYMM')
            "
            ' 同じ 月の 異なる customer_item_no は 取得されます
            ' 異なる月の同じ customer_item_no も 取得されます

            ' 要 確認
            ' 当月以外の Group も 取得されるので 日付更新もそのデータに対して行われます。
            ' @@@@@ 仕様からは 当月限定とは記載が無いため そのまま にしてあります。 @@@@@
            ' @@@@@ 当月限定の場合は下(※1)にあるリマークを無効にします 。               @@@@@

            'Using conn As New OracleConnection(connectionString)
            Using cmd As New OracleCommand(selectSql, tran.Connection)
                cmd.Parameters.Add(New OracleParameter(":p_customerSettingId", OracleDbType.Int64)).Value = customerSettingId

                Using adapter As New OracleDataAdapter(cmd)
                    Try
                        'conn.Open()
                        adapter.Fill(dtConfirmed)
                    Catch ex As Exception
                        Console.WriteLine("データ取得時にエラーが発生しました: " & ex.Message)
                        Throw
                    End Try
                End Using
            End Using
            'End Using

            ' ==========================================
            ' ブロック 2) DataTable をループして内示レコードを更新
            ' ==========================================
            Dim updateSql As String = "
                UPDATE orders_stage 
                SET ship_scheduled_date = :p_AssignDate, 
                    due_date = :p_AssignDate 
                WHERE order_type = 1 
                  AND customer_setting_id = :p_customerSettingId 
                  AND active_flag = 'Y' 
                  AND customer_item_no = :p_customerItemNo
                  AND TO_CHAR(due_date, 'YYYYMM') = :p_monthDt
                "

            'Using conn As New OracleConnection(connectionString)
            Using cmd As New OracleCommand(updateSql, tran.Connection)
                ' ★これを追加（名前によるバインドを有効にする）
                cmd.BindByName = True
                ' ループ内でパラメータ値を書き換えるため、先に定義を登録しておきます
                cmd.Parameters.Add(New OracleParameter(":p_AssignDate", OracleDbType.Date))
                cmd.Parameters.Add(New OracleParameter(":p_customerSettingId", OracleDbType.Int64))
                cmd.Parameters.Add(New OracleParameter(":p_customerItemNo", OracleDbType.Varchar2, 45))
                cmd.Parameters.Add(New OracleParameter(":p_monthDt", OracleDbType.Varchar2, 6))

                Try
                    'conn.Open()

                    ' トランザクションの開始（大量更新時のパフォーマンス向上と一貫性確保のため）
                    'Using tx As OracleTransaction = conn.BeginTransaction()
                    cmd.Transaction = tran

                    For Each row As DataRow In dtConfirmed.Rows

                        ' DBのNullチェック
                        If row.IsNull("due_date") OrElse row.IsNull("customer_item_no") Then
                            Continue For
                        End If

                        Dim currentShipScheduledDate As Date = Convert.ToDateTime(row("due_date"))
                        Dim customerItemNo As String = row("customer_item_no").ToString()
                        Dim dueMonth As String = row("due_month").ToString()

                        ' @@@@@ 当月限定 @@@@@
                        ' 当月だけ処理する場合 (※1)
                        If (updatedAt.ToString("yyyyMM") <> currentShipScheduledDate.ToString("yyyyMM")) Then
                            Continue For
                        End If

                        ' 2つの日付を関数呼び出して設定
#If CalenderType Then
                        Dim calType = row("calender_type")
                        Dim nextDay As Date = GetNextDay(tran, calType, currentShipScheduledDate)
                        Dim endOfMonth As Date = GetEndOfMonth(tran, calType, currentShipScheduledDate)
#Else
                        Dim nextDay As Date = GetNextDay(tran, currentShipScheduledDate)
                        Dim endOfMonth As Date = GetEndOfMonth(tran, currentShipScheduledDate)
#End If
                        'Dim monthDt As Date = row("due_month")
                        ' 条件判定して代入日付を決定
                        Dim p_AssignDate As Date
                        If (currentShipScheduledDate >= endOfMonth) Then
                            p_AssignDate = endOfMonth
                        Else
                            p_AssignDate = nextDay
                        End If

                        ' SQLパラメータの値を更新して実行
                        cmd.Parameters(":p_AssignDate").Value = p_AssignDate
                        cmd.Parameters(":p_customerSettingId").Value = customerSettingId
                        cmd.Parameters(":p_customerItemNo").Value = customerItemNo
                        cmd.Parameters(":p_monthDt").Value = dueMonth

                        cmd.ExecuteNonQuery()
                    Next

                    ' すべての更新が成功したらコミット
                    'tx.Commit()
                    Console.WriteLine($"{dtConfirmed.Rows.Count} 件のループ処理が完了しました。")
                    'End Try

                Catch ex As Exception
                    Console.WriteLine("更新処理中にエラーが発生しました: " & ex.Message)
                    Throw
                End Try
            End Using
            'End Using
        End Sub
        ''' <summary>
        ''' Demand_qty が0のレコードを削除する
        ''' </summary>
        ''' <param name="tran"></param>
        ''' <param name="customerSettingId"></param>
        ''' <returns></returns>
        Public Function DeleteZeroDemandOrders(ByVal tran As OracleTransaction, ByVal customerSettingId As Long) As Integer
            Dim deletedCount As Integer = 0

            ' テーブル名・カラム名は実際の環境に合わせて調整してください
            Dim sql As String = "DELETE FROM orders_stage WHERE customer_setting_id = :p_CustomerSettingId AND demand_qty = 0"

            'Using conn As New SqlConnection(connectionString)
            Using cmd As New OracleCommand(sql, tran.Connection)
                ' SQLインジェクション対策としてパラメータを使用（型はDBの定義に合わせて変更してください）
                cmd.Parameters.Add(":p_CustomerSettingId", OracleDbType.Int64).Value = customerSettingId

                'conn.Open()
                ' ExecuteNonQuery() は DELETE で削除されたレコード数を返します
                deletedCount = cmd.ExecuteNonQuery()
            End Using
            'End Using
            Return deletedCount
        End Function
        ''' <summary>
        ''' Yamaha robotex 指示日(出荷予定日)更新 次の稼働日取得
        ''' </summary>
        ''' <param name="baseDate"></param>
        ''' <returns></returns>
        Private Function GetNextDay(tran As OracleTransaction, baseDate As Date) As Date

            Return GetNextDay(tran, "00001", baseDate)

        End Function
        ''' <summary>
        ''' Yamaha robotex 指示日(出荷予定日)更新 次の稼働日取得
        ''' </summary>
        ''' <param name="tran"></param>
        ''' <param name="calType"></param>
        ''' <param name="baseDate"></param>
        ''' <returns></returns>
        Private Function GetNextDay(tran As OracleTransaction, calType As String, baseDate As Date) As Date
            Dim cal = New CalenderRepository(Utils.GetConnectionString())
            Return cal.AddWorkingDays2(calType, baseDate, 1)

        End Function
        ''' <summary>
        ''' Yamaha robotex 指示日(出荷予定日)更新 月末稼働日取得
        ''' </summary>
        ''' <param name="baseDate"></param>
        ''' <returns></returns>
        Private Function GetEndOfMonth(tran As OracleTransaction, baseDate As Date) As Date


            Return GetEndOfMonth(tran, "00001", baseDate)

        End Function
        ''' <summary>
        ''' Yamaha robotex 指示日(出荷予定日)更新 月末稼働日取得
        ''' </summary>
        ''' <param name="tran"></param>
        ''' <param name="calType"></param>
        ''' <param name="baseDate"></param>
        ''' <returns></returns>
        Private Function GetEndOfMonth(tran As OracleTransaction, calType As String, baseDate As Date) As Date

            Dim lastDay As Date = New Date(Date.Today.Year, Date.Today.Month, Date.DaysInMonth(Date.Today.Year, Date.Today.Month))
            Dim cal = New CalenderRepository(Utils.GetConnectionString())
            Return cal.AddWorkingDays2(calType, lastDay, 0)

        End Function

        ''' <summary>
        ''' ログインユーザーが担当する加工済みデータの取込先設定ID(customer_setting_id)の一覧とデータ件数を取得する
        ''' </summary>
        ''' <param name="LoginUserId">ログインユーザーID</param>
        Public Function GetProcessedCustomerSettingIds(ByVal LoginUserId As String) As DataTable

            'sql =
            '             " SELECT os.customer_setting_id " &
            '             " ,os.customer_code " &
            '             " ,COUNT(*) as cnt " &
            '             " FROM orders_stage os " &
            '             " WHERE os.status = 'PROCESSED' " &
            '             " AND EXISTS ( " &
            '             "   SELECT 1 " &
            '             "   FROM customer_setting_mst csm " &
            '             "   WHERE csm.customer_setting_id = os.customer_setting_id " &
            '             "     AND UPPER(csm.prod_mgmt_user_id) = UPPER(:p_login_user_id) " &
            '             " ) " &
            '             " GROUP BY os.customer_setting_id, os.customer_code " &
            '             " ORDER BY os.customer_setting_id ASC "

            Dim dt As New DataTable()

            Dim sql As String = "SELECT os.customer_setting_id " &
                                 " ,os.customer_code " &
                                 " ,COUNT(*) As cnt " &
                                 " FROM orders_stage os " &
                                 " WHERE os.status = 'PROCESSED' "

            Dim isAdmin As Boolean = String.Equals(LoginUserId, AdminUserID, StringComparison.OrdinalIgnoreCase)

            If Not isAdmin Then
                sql &= " AND EXISTS ( " &
                         "   SELECT 1 " &
                         "   FROM customer_setting_mst csm " &
                         "   WHERE csm.customer_setting_id = os.customer_setting_id " &
                         "     AND UPPER(csm.prod_mgmt_user_id) = UPPER(:p_login_user_id) " &
                         " ) " &
                         " GROUP BY os.customer_setting_id, os.customer_code " &
                         " ORDER BY os.customer_setting_id ASC "
            Else
                sql &= " GROUP BY os.customer_setting_id, os.customer_code " &
                       " ORDER BY os.customer_setting_id ASC "
            End If

            Using conn As New OracleConnection(_connectionString)
                conn.Open()
                Dim pLoginUserId As String = If(String.IsNullOrWhiteSpace(LoginUserId), Nothing, LoginUserId.Trim())

                Using cmd As New OracleCommand(sql, conn)
                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text
                    cmd.Parameters.Clear()

                    If Not isAdmin Then
                        ' パラメータ設定
                        cmd.Parameters.Add(":p_login_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(pLoginUserId, 9)
                    End If

                    Using reader As OracleDataReader = cmd.ExecuteReader()
                        dt.Load(reader)
                    End Using

                End Using

            End Using

            Return dt

        End Function
        ''' <summary>
        ''' ログインユーザーが担当する加工済みデータの取込先設定ID(customer_setting_id)の一覧とデータ件数を取得する
        ''' </summary>
        ''' <param name="LoginUserId">ログインユーザーID</param>
        Public Function GetProcessedCustomerSettingIds(ByVal LoginUserId As String, additionalOption As String) As DataTable

            Dim dt As New DataTable()

            Dim sql As String = "SELECT os.customer_setting_id " &
                                 " ,os.customer_code " &
                                 " ,COUNT(*) As cnt " &
                                 " FROM orders_stage os " &
                                 " WHERE os.status = 'PROCESSED' "

            sql &= additionalOption

            Dim isAdmin As Boolean = String.Equals(LoginUserId, AdminUserID, StringComparison.OrdinalIgnoreCase)

            If Not isAdmin Then
                sql &= " AND EXISTS ( " &
                         "   SELECT 1 " &
                         "   FROM customer_setting_mst csm " &
                         "   WHERE csm.customer_setting_id = os.customer_setting_id " &
                         "     AND UPPER(csm.prod_mgmt_user_id) = UPPER(:p_login_user_id) " &
                         " ) " &
                         " GROUP BY os.customer_setting_id, os.customer_code " &
                         " ORDER BY os.customer_setting_id ASC "
            Else
                sql &= " GROUP BY os.customer_setting_id, os.customer_code " &
                       " ORDER BY os.customer_setting_id ASC "
            End If

            Using conn As New OracleConnection(_connectionString)
                conn.Open()
                Dim pLoginUserId As String = If(String.IsNullOrWhiteSpace(LoginUserId), Nothing, LoginUserId.Trim())

                Using cmd As New OracleCommand(sql, conn)
                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text
                    cmd.Parameters.Clear()

                    If Not isAdmin Then
                        ' パラメータ設定
                        cmd.Parameters.Add(":p_login_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(pLoginUserId, 9)
                    End If

                    Using reader As OracleDataReader = cmd.ExecuteReader()
                        dt.Load(reader)
                    End Using

                End Using

            End Using

            Return dt

        End Function

        ''' <summary>
        ''' ログインユーザーが担当する加工済みデータの取込先設定ID(customer_setting_id)単位の取込ファイルの一覧を取得する
        ''' </summary>
        ''' <param name="LoginUserId">ログインユーザーID</param>
        ''' <param name="customerSettingId">対象の取引先設定ID</param>
        Public Function GetProcessedImpFileStageIds(ByVal LoginUserId As String, ByVal customerSettingId As Long) As DataTable

            Dim dt As New DataTable()

            Using conn As New OracleConnection(_connectionString)
                conn.Open()
                Dim pLoginUserId As String = If(String.IsNullOrWhiteSpace(LoginUserId), Nothing, LoginUserId.Trim())

                'Dim sql As String =
                ' " SELECT os.imp_file_stage_id " &
                ' " FROM orders_stage os " &
                ' " WHERE os.status = 'PROCESSED' " &
                ' " AND os.imp_file_stage_id IS NOT NULL " &
                ' " AND EXISTS ( " &
                ' "   SELECT 1 " &
                ' "   FROM customer_setting_mst csm " &
                ' "   WHERE csm.customer_setting_id = os.customer_setting_id " &
                ' "     AND UPPER(csm.prod_mgmt_user_id) = UPPER(:p_login_user_id) " &
                ' "     AND os.customer_setting_id = :p_customer_setting_id " &
                ' " ) " &
                ' " GROUP BY os.imp_file_stage_id " &
                ' " ORDER BY os.imp_file_stage_id ASC "

                Dim sql As String = " SELECT os.imp_file_stage_id " &
                                    " FROM orders_stage os " &
                                    " WHERE os.status = 'PROCESSED' " &
                                    " AND os.imp_file_stage_id IS NOT NULL "

                Dim isAdmin As Boolean = String.Equals(LoginUserId, AdminUserID, StringComparison.OrdinalIgnoreCase)

                If Not isAdmin Then
                    sql &= " AND EXISTS ( " &
                           "   SELECT 1 " &
                           "   FROM customer_setting_mst csm " &
                           "   WHERE csm.customer_setting_id = os.customer_setting_id " &
                           "     AND UPPER(csm.prod_mgmt_user_id) = UPPER(:p_login_user_id) " &
                           "     AND os.customer_setting_id = :p_customer_setting_id " &
                           " ) " &
                           " GROUP BY os.imp_file_stage_id " &
                           " ORDER BY os.imp_file_stage_id ASC "
                Else
                    sql &= " AND EXISTS ( " &
                           "   SELECT 1 " &
                           "   FROM customer_setting_mst csm " &
                           "   WHERE csm.customer_setting_id = os.customer_setting_id " &
                           "     AND os.customer_setting_id = :p_customer_setting_id " &
                           " ) " &
                           " GROUP BY os.imp_file_stage_id " &
                           " ORDER BY os.imp_file_stage_id ASC "
                End If

                Using cmd As New OracleCommand(sql, conn)
                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text
                    cmd.Parameters.Clear()

                    If Not isAdmin Then
                        ' パラメータ設定
                        cmd.Parameters.Add(":p_login_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(pLoginUserId, 9)
                    End If

                    ' パラメータ設定
                    cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId

                    Using reader As OracleDataReader = cmd.ExecuteReader()
                        dt.Load(reader)
                    End Using

                End Using

            End Using

            Return dt

        End Function

        ''' <summary>
        ''' ログインユーザーが担当する加工済みの受注ワークデータを削除する
        ''' </summary>
        ''' <param name="LoginUserId">ログインユーザーID</param>
        ''' <param name="customerSettingId">対象の取引先設定ID</param>
        Public Sub DeleteProcessedOrdersRange(ByVal LoginUserId As String, ByVal customerSettingId As Long)

            Using conn As New OracleConnection(_connectionString)
                conn.Open()
                Using tran As OracleTransaction = conn.BeginTransaction()
                    DeleteProcessedOrdersRange(tran, LoginUserId, customerSettingId)
                    tran.Commit()
                End Using
            End Using

        End Sub

        ''' <summary>
        ''' ログインユーザーが担当する加工済みの受注ワークデータを取込ファイルID単位で削除する
        ''' </summary>
        ''' <param name="tran">トランザクション</param>
        ''' <param name="LoginUserId">ログインユーザーID</param>
        ''' <param name="impFileStageId">処理中の一時取込ファイルID</param>
        Public Function DeleteProcessedOrdersByFileId(ByVal tran As OracleTransaction, ByVal LoginUserId As String, ByVal impFileStageId As Long) As Integer

            Dim DeleteCount As Integer = 0

            Dim pLoginUserId As String = If(String.IsNullOrWhiteSpace(LoginUserId), Nothing, LoginUserId.Trim())

            Dim sql As String = " DELETE FROM orders_stage os " &
                                " WHERE os.status = 'PROCESSED' "

            Dim isAdmin As Boolean = String.Equals(LoginUserId, AdminUserID, StringComparison.OrdinalIgnoreCase)

            If Not isAdmin Then
                '通常ユーザー
                sql &= " AND EXISTS ( " &
                       "     SELECT 1 " &
                       "     FROM customer_setting_mst csm " &
                       "     WHERE csm.customer_setting_id = os.customer_setting_id " &
                       "     AND UPPER(csm.prod_mgmt_user_id) = UPPER(:p_login_user_id) " &
                       "     AND os.imp_file_stage_id = :p_imp_file_stage_id " &
                       " ) "
            Else
                '管理者
                sql &= " AND EXISTS ( " &
                       "     SELECT 1 " &
                       "     FROM customer_setting_mst csm " &
                       "     WHERE csm.customer_setting_id = os.customer_setting_id " &
                       "     AND os.imp_file_stage_id = :p_imp_file_stage_id " &
                       " ) "
            End If

            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text

                cmd.Parameters.Clear()

                If Not isAdmin Then
                    ' パラメータ設定
                    cmd.Parameters.Add(":p_login_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(pLoginUserId, 9)
                End If

                ' パラメータ設定
                cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId

                ' 実行（一致するレコードを一括で更新）
                DeleteCount = cmd.ExecuteNonQuery()

            End Using

            Return DeleteCount

        End Function

        ''' <summary>
        ''' ログインユーザーが担当する加工済みの受注ワークデータを削除する
        ''' </summary>
        ''' <param name="tran">トランザクション</param>
        ''' <param name="LoginUserId">ログインユーザーID</param>
        ''' <param name="customerSettingId">対象の取引先設定ID</param>
        Public Function DeleteProcessedOrdersRange(ByVal tran As OracleTransaction, ByVal LoginUserId As String, ByVal customerSettingId As Long) As Integer

            Dim DeleteCount As Integer = 0

            Dim pLoginUserId As String = If(String.IsNullOrWhiteSpace(LoginUserId), Nothing, LoginUserId.Trim())

            Dim sql As String = " DELETE FROM orders_stage os " &
                                " WHERE os.status = 'PROCESSED' "

            Dim isAdmin As Boolean = String.Equals(LoginUserId, AdminUserID, StringComparison.OrdinalIgnoreCase)

            If Not isAdmin Then
                '通常ユーザー
                sql &= " AND EXISTS ( " &
                       "     SELECT 1 " &
                       "     FROM customer_setting_mst csm " &
                       "     WHERE csm.customer_setting_id = os.customer_setting_id " &
                       "     AND UPPER(csm.prod_mgmt_user_id) = UPPER(:p_login_user_id) " &
                       "     AND os.customer_setting_id = :p_customer_setting_id " &
                       " ) "
            Else
                '管理者
                sql &= " AND EXISTS ( " &
                       "     SELECT 1 " &
                       "     FROM customer_setting_mst csm " &
                       "     WHERE csm.customer_setting_id = os.customer_setting_id " &
                       "     AND os.customer_setting_id = :p_customer_setting_id " &
                       " ) "
            End If

            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text

                cmd.Parameters.Clear()

                If Not isAdmin Then
                    ' パラメータ設定
                    cmd.Parameters.Add(":p_login_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(pLoginUserId, 9)
                End If

                ' パラメータ設定
                cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId

                ' 実行（一致するレコードを一括で更新）
                DeleteCount = cmd.ExecuteNonQuery()

            End Using

            Return DeleteCount

        End Function

        ''' <summary>
        ''' 【Stage 2 工程1】ORDERS_STAGE（受注ワークテーブル）の物理削除
        ''' CUSTOMER_SETTING_ID または CUSTOMER_CODE='5455' かつ FOLDER_TYPE (ORDER_TYPE) に一致するレコードを削除
        ''' </summary>
        Public Function DeleteOrdersStageForSuzuki(ByVal tran As OracleTransaction, ByVal customerSettingId As Long, ByVal folderType As Integer) As Integer
            Dim deleteCount As Integer = 0
            Dim whereOrderType As String = ""
            Select Case folderType
                Case 1
                    whereOrderType = " AND order_type = 1"
                Case 2
                    whereOrderType = " AND order_type = 2"
                Case 3
                    whereOrderType = " AND order_type = 3"
                Case 4
                    whereOrderType = "" ' 混在のため全種別削除
                Case Else
                    whereOrderType = ""
            End Select

            Dim sql As String = "DELETE FROM orders_stage WHERE (customer_setting_id = :p_customer_setting_id OR customer_code = '5455')" & whereOrderType

            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId
                deleteCount = cmd.ExecuteNonQuery()
            End Using

            Return deleteCount
        End Function

        ''' <summary>
        ''' バッチ失敗時にスズキ専用ステージングテーブルから未コミット・対象ファイルのレコードを物理削除する
        ''' </summary>
        Public Sub DeleteSuzukiStagingRowsByFileId(ByVal tran As OracleTransaction, ByVal impFileStageId As Long)
            If impFileStageId <= 0 Then Return

            Dim tables As String() = {
                "SUZUKI_SPIRITS_0501AND0502",
                "SUZUKI_SPIRITS_0600AND0630",
                "SUZUKI_SPIRITS_0602",
                "SUZUKI_SPIRITS_0650",
                "SUZUKI_SPIRITS_0651",
                "SUZUKI_SPIRITS_0740",
                "SUZUKI_SPIRITS_0814",
                "SUZUKI_SPIRITS_6604AND6634",
                "SUZUKI_SPIRITS_6624",
                "SUZUKI_SPIRITS_663NAND663SAND664T"
            }

            For Each tbl In tables
                Dim sql As String = $"DELETE FROM {tbl} WHERE imp_file_id = :p_imp_file_id"
                Using cmd As New OracleCommand(sql, tran.Connection)
                    cmd.Transaction = tran
                    cmd.BindByName = True
                    cmd.Parameters.Add(":p_imp_file_id", OracleDbType.Int64).Value = impFileStageId
                    cmd.ExecuteNonQuery()
                End Using
            Next
        End Sub

        ''' <summary>
        ''' 【Stage 2 工程1】ORDERS_STAGE（受注ワークテーブル）の物理削除（汎用）
        ''' </summary>
        Public Function DeleteOrdersStageByCustomerSettingAndFolder(ByVal tran As OracleTransaction, ByVal customerSettingId As Long, ByVal folderType As Integer) As Integer
            Dim deleteCount As Integer = 0
            Dim whereOrderType As String = ""
            Select Case folderType
                Case 1
                    whereOrderType = " AND order_type = 1"
                Case 2
                    whereOrderType = " AND order_type = 2"
                Case 3
                    whereOrderType = " AND order_type = 3"
                Case 4
                    whereOrderType = "" ' 混在のため全種別削除
                Case Else
                    whereOrderType = ""
            End Select

            Dim sql As String = "DELETE FROM orders_stage WHERE customer_setting_id = :p_customer_setting_id" & whereOrderType

            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId
                deleteCount = cmd.ExecuteNonQuery()
            End Using

            Return deleteCount
        End Function

        ''' <summary>
        ''' 【Stage 2 工程6】スズキ納入先変換 (SUZUKI_SPIRITS_CONVERSION_MST)
        ''' ORDERS_STAGE の SHIP_TO を DELIVERY_CODE_PLAN に変換する
        ''' </summary>
        Public Function ConvertShipToForSuzuki(ByVal tran As OracleTransaction, ByVal customerSettingId As Long) As Integer
            Dim sql As String =
                " UPDATE orders_stage s " &
                " SET s.ship_to = (" &
                "   SELECT c.delivery_code_plan " &
                "   FROM suzuki_spirits_conversion_mst c " &
                "   WHERE c.delivery_code_order = s.ship_to " &
                "     AND c.active_flag = 'Y' " &
                "     AND ROWNUM = 1" &
                " ) " &
                " WHERE (s.customer_setting_id = :p_customer_setting_id OR s.customer_code = '5455') " &
                "   AND s.active_flag = 'Y' " &
                "   AND EXISTS (" &
                "     SELECT 1 " &
                "     FROM suzuki_spirits_conversion_mst c " &
                "     WHERE c.delivery_code_order = s.ship_to " &
                "       AND c.active_flag = 'Y'" &
                "   )"

            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId
                Return cmd.ExecuteNonQuery()
            End Using
        End Function

        ''' <summary>
        ''' 【Stage 2 工程6】スズキ内示加工 (洗い替え)
        ''' 0602(追加内示)は除外し、0600, 0813, 6604 の過去内示を無効化 (REPLACED)
        ''' </summary>
        Public Sub ReplaceNaijiRelationSuzuki(ByVal tran As OracleTransaction,
                                              ByVal impFileStageId As Long,
                                              ByVal customerSettingId As Long,
                                              ByVal updatedAt As DateTime,
                                              ByVal updateUserId As String,
                                              ByVal updatepgId As String)

            ' 1. 0602 (追加内示) は洗い替えを行わず常に PROCESSED に更新
            Dim sql0602 As String =
                " UPDATE orders_stage " &
                " SET status = 'PROCESSED', " &
                "     updated_at = :p_updated_at, " &
                "     updated_user_id = :p_user_id, " &
                "     updated_pg_id = :p_pg_id " &
                " WHERE (customer_setting_id = :p_customer_setting_id OR customer_code = '5455') " &
                "   AND order_type = 1 " &
                "   AND info_type_code = '0602' " &
                "   AND active_flag = 'Y' " &
                "   AND status = 'IMPORTED' "
            If impFileStageId > 0 Then
                sql0602 &= " AND imp_file_stage_id = :p_imp_file_stage_id"
            End If

            Using cmd As New OracleCommand(sql0602, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId
                cmd.Parameters.Add(":p_updated_at", OracleDbType.Date).Value = updatedAt
                cmd.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(updateUserId, 9)
                cmd.Parameters.Add(":p_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(updatepgId, 150)
                If impFileStageId > 0 Then
                    cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId
                End If
                cmd.ExecuteNonQuery()
            End Using

            ' 2. 0600, 0813, 6604: 既存内示 (imp_file_stage_id IS NULL) を REPLACED / ACTIVE_FLAG='N' に更新
            Dim sqlWash As String =
                " UPDATE orders_stage tgt " &
                " SET tgt.status = 'REPLACED', " &
                "     tgt.active_flag = 'N', " &
                "     tgt.updated_at = :p_updated_at, " &
                "     tgt.updated_user_id = :p_user_id, " &
                "     tgt.updated_pg_id = :p_pg_id " &
                " WHERE (tgt.customer_setting_id = :p_customer_setting_id OR tgt.customer_code = '5455') " &
                "   AND tgt.order_type = 1 " &
                "   AND tgt.active_flag = 'Y' " &
                "   AND tgt.imp_file_stage_id IS NULL " &
                "   AND tgt.info_type_code IN ('0600', '6604') " & ' 【2026/09/25 仕様変更】0813廃止に伴い洗い替え対象から除外
                "   AND EXISTS (" &
                "     SELECT 1 FROM orders_stage cur " &
                "     WHERE (cur.customer_setting_id = :p_customer_setting_id OR cur.customer_code = '5455') " &
                "       AND cur.order_type = 1 " &
                "       AND cur.active_flag = 'Y' " &
                "       AND cur.item_no = tgt.item_no " &
                "       AND cur.ship_to = tgt.ship_to " &
                "       AND NVL(cur.target_reference_date_type, ' ') = NVL(tgt.target_reference_date_type, ' ') " &
                "       AND NVL(cur.target_reference_date, ' ') = NVL(tgt.target_reference_date, ' ') " &
                "       AND cur.info_type_code = tgt.info_type_code "
            If impFileStageId > 0 Then
                sqlWash &= " AND cur.imp_file_stage_id = :p_imp_file_stage_id "
            End If
            sqlWash &= " )"

            Using cmd As New OracleCommand(sqlWash, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId
                cmd.Parameters.Add(":p_updated_at", OracleDbType.Date).Value = updatedAt
                cmd.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(updateUserId, 9)
                cmd.Parameters.Add(":p_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(updatepgId, 150)
                If impFileStageId > 0 Then
                    cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId
                End If
                cmd.ExecuteNonQuery()
            End Using

            ' 3. 今回取込の 0600, 0813, 6604 を PROCESSED に更新
            Dim sqlProcessed As String =
                " UPDATE orders_stage " &
                " SET status = 'PROCESSED', " &
                "     updated_at = :p_updated_at, " &
                "     updated_user_id = :p_user_id, " &
                "     updated_pg_id = :p_pg_id " &
                " WHERE (customer_setting_id = :p_customer_setting_id OR customer_code = '5455') " &
                "   AND order_type = 1 " &
                "   AND info_type_code IN ('0600', '0813', '6604') " &
                "   AND active_flag = 'Y' " &
                "   AND status = 'IMPORTED' "
            If impFileStageId > 0 Then
                sqlProcessed &= " AND imp_file_stage_id = :p_imp_file_stage_id"
            End If

            Using cmd As New OracleCommand(sqlProcessed, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId
                cmd.Parameters.Add(":p_updated_at", OracleDbType.Date).Value = updatedAt
                cmd.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(updateUserId, 9)
                cmd.Parameters.Add(":p_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(updatepgId, 150)
                If impFileStageId > 0 Then
                    cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId
                End If
                cmd.ExecuteNonQuery()
            End Using

        End Sub

        ''' <summary>
        ''' 【Stage 2 工程6】スズキ内示消込処理 (納入指示加工)
        ''' 0650/0651 -> 0600, 0814 -> 0813, 6624 -> 6604
        ''' </summary>
        Public Sub ReconcileForecastSuzuki(ByVal tran As OracleTransaction,
                                           ByVal customerSettingId As Long,
                                           ByVal impFileStageId As Long,
                                           ByVal updatedAt As DateTime,
                                           ByVal updateUserId As String,
                                           ByVal updatepgId As String)

            ' 1. 指示レコード (order_type = 3) を取得
            Dim sqlInstr As String =
                " SELECT stage_id, item_no, ship_to, demand_qty, info_type_code " &
                " FROM orders_stage " &
                " WHERE (customer_setting_id = :p_customer_setting_id OR customer_code = '5455') " &
                "   AND order_type = 3 " &
                "   AND active_flag = 'Y' " &
                "   AND info_type_code IN ('0650', '0651', '0814', '6624') "
            If impFileStageId > 0 Then
                sqlInstr &= " AND imp_file_stage_id = :p_imp_file_stage_id "
            End If
            sqlInstr &= " ORDER BY item_no ASC, due_date ASC, stage_id ASC "

            Dim instrRows As New List(Of (StageId As Long, ItemNo As String, ShipTo As String, DemandQty As Decimal, InfoTypeCode As String))()

            Using cmd As New OracleCommand(sqlInstr, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId
                If impFileStageId > 0 Then
                    cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId
                End If
                Using reader = cmd.ExecuteReader()
                    While reader.Read()
                        Dim sid = Convert.ToInt64(reader("stage_id"))
                        Dim item = reader("item_no").ToString()
                        Dim shipto = If(reader.IsDBNull(reader.GetOrdinal("ship_to")), "", reader("ship_to").ToString())
                        Dim qty = Convert.ToDecimal(reader("demand_qty"))
                        Dim code = If(reader.IsDBNull(reader.GetOrdinal("info_type_code")), "", reader("info_type_code").ToString())
                        instrRows.Add((sid, item, shipto, qty, code))
                    End While
                End Using
            End Using

            ' 2. 各指示レコードについて対応する内示レコードを消込
            ' 【2026/09/25 仕様変更】0814の消込先を 0813 から 0600 に変更 (0650, 0651, 0814 -> 0600)
            For Each instRow In instrRows
                Dim targetFcstCode As String = ""
                Select Case instRow.InfoTypeCode
                    Case "0650", "0651", "0814"
                        targetFcstCode = "0600"
                    Case "6624"
                        targetFcstCode = "6604"
                    Case Else
                        Continue For
                End Select

                Dim remainingQty As Decimal = instRow.DemandQty

                ' 消込対象の内示レコードを取得 (納期昇順)
                Dim sqlFcst As String =
                    " SELECT stage_id, demand_qty " &
                    " FROM orders_stage " &
                    " WHERE (customer_setting_id = :p_customer_setting_id OR customer_code = '5455') " &
                    "   AND order_type = 1 " &
                    "   AND active_flag = 'Y' " &
                    "   AND item_no = :p_item_no " &
                    "   AND ship_to = :p_ship_to " &
                    "   AND info_type_code = :p_target_fcst_code " &
                    "   AND demand_qty > 0 " &
                    " ORDER BY due_date ASC, stage_id ASC "

                Dim fcstRows As New List(Of (StageId As Long, DemandQty As Decimal))()
                Using cmdF As New OracleCommand(sqlFcst, tran.Connection)
                    cmdF.Transaction = tran
                    cmdF.BindByName = True
                    cmdF.CommandType = CommandType.Text
                    cmdF.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId
                    cmdF.Parameters.Add(":p_item_no", OracleDbType.Varchar2, 45).Value = instRow.ItemNo
                    cmdF.Parameters.Add(":p_ship_to", OracleDbType.Varchar2, 25).Value = instRow.ShipTo
                    cmdF.Parameters.Add(":p_target_fcst_code", OracleDbType.Varchar2, 4).Value = targetFcstCode
                    Using readerF = cmdF.ExecuteReader()
                        While readerF.Read()
                            fcstRows.Add((Convert.ToInt64(readerF("stage_id")), Convert.ToDecimal(readerF("demand_qty"))))
                        End While
                    End Using
                End Using

                For Each fcst In fcstRows
                    If remainingQty <= 0 Then Exit For

                    If fcst.DemandQty <= remainingQty Then
                        ' 内示数量全額消込
                        remainingQty -= fcst.DemandQty
                        Dim sqlUpd As String =
                            " UPDATE orders_stage " &
                            " SET demand_qty = 0, status = 'RECONCILED', active_flag = 'N', " &
                            "     updated_at = :p_updated_at, updated_user_id = :p_user_id, updated_pg_id = :p_pg_id " &
                            " WHERE stage_id = :p_stage_id "
                        Using cmdU As New OracleCommand(sqlUpd, tran.Connection)
                            cmdU.Transaction = tran
                            cmdU.BindByName = True
                            cmdU.CommandType = CommandType.Text
                            cmdU.Parameters.Add(":p_updated_at", OracleDbType.Date).Value = updatedAt
                            cmdU.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(updateUserId, 9)
                            cmdU.Parameters.Add(":p_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(updatepgId, 150)
                            cmdU.Parameters.Add(":p_stage_id", OracleDbType.Int64).Value = fcst.StageId
                            cmdU.ExecuteNonQuery()
                        End Using
                    Else
                        ' 一部消込
                        Dim newQty = fcst.DemandQty - remainingQty
                        remainingQty = 0
                        Dim sqlUpd As String =
                            " UPDATE orders_stage " &
                            " SET demand_qty = :p_demand_qty, " &
                            "     updated_at = :p_updated_at, updated_user_id = :p_user_id, updated_pg_id = :p_pg_id " &
                            " WHERE stage_id = :p_stage_id "
                        Using cmdU As New OracleCommand(sqlUpd, tran.Connection)
                            cmdU.Transaction = tran
                            cmdU.BindByName = True
                            cmdU.CommandType = CommandType.Text
                            cmdU.Parameters.Add(":p_demand_qty", OracleDbType.Decimal).Value = newQty
                            cmdU.Parameters.Add(":p_updated_at", OracleDbType.Date).Value = updatedAt
                            cmdU.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(updateUserId, 9)
                            cmdU.Parameters.Add(":p_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(updatepgId, 150)
                            cmdU.Parameters.Add(":p_stage_id", OracleDbType.Int64).Value = fcst.StageId
                            cmdU.ExecuteNonQuery()
                        End Using
                    End If
                Next
            Next

        End Sub

        ''' <summary>
        ''' 【Stage 2 工程6】スズキ納入指示新規確定 (order_type = 3)
        ''' </summary>
        Public Sub UpdateKakuteiNewOrdersSuzuki(ByVal tran As OracleTransaction, ByVal impFileStageId As Long)
            Dim sql As String =
                " UPDATE orders_stage " &
                " SET status = 'PROCESSED' " &
                " WHERE (customer_code = '5455') " &
                "   AND order_type = 3 " &
                "   AND active_flag = 'Y' " &
                "   AND status = 'IMPORTED' "
            If impFileStageId > 0 Then
                sql &= " AND imp_file_stage_id = :p_imp_file_stage_id"
            End If

            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                If impFileStageId > 0 Then
                    cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = impFileStageId
                End If
                cmd.ExecuteNonQuery()
            End Using
        End Sub

        ''' <summary>
        ''' 【Stage 2 工程7】スズキ専用テーブルのステータス更新 (STATUS = 'REGISTERED')
        ''' </summary>
        Public Sub UpdateSuzukiStagingStatusRegistered(ByVal tran As OracleTransaction, ByVal impFileStageId As Long, ByVal userId As String, ByVal pgId As String)
            Dim tables As String() = {
                "SUZUKI_SPIRITS_0600AND0630",
                "SUZUKI_SPIRITS_0602",
                "SUZUKI_SPIRITS_0650",
                "SUZUKI_SPIRITS_0651",
                "SUZUKI_SPIRITS_0814",
                "SUZUKI_SPIRITS_6604AND6634",
                "SUZUKI_SPIRITS_6624",
                "SUZUKI_SPIRITS_663NAND663SAND664T"
            }

            For Each tbl In tables
                Dim sql As String =
                    $" UPDATE {tbl} SET " &
                    "    status = 'REGISTERED', " &
                    "    updated_at = SYSDATE, " &
                    "    updated_user_id = :p_user_id, " &
                    "    updated_pg_id = :p_pg_id " &
                    " WHERE active_flag = 'Y' " &
                    "   AND (status IS NULL OR status <> 'REGISTERED') "
                If impFileStageId > 0 Then
                    sql &= " AND imp_file_id = :p_imp_file_id"
                End If

                Using cmd As New OracleCommand(sql, tran.Connection)
                    cmd.Transaction = tran
                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text
                    cmd.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(userId, 9)
                    cmd.Parameters.Add(":p_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(pgId, 150)
                    If impFileStageId > 0 Then
                        cmd.Parameters.Add(":p_imp_file_id", OracleDbType.Int64).Value = impFileStageId
                    End If
                    cmd.ExecuteNonQuery()
                End Using
            Next
        End Sub

        ''' <summary>
        ''' 【Stage 2 工程7】スズキ専用テーブルのステータス更新（IMP_RUN_ID単位）
        ''' </summary>
        Public Sub UpdateSuzukiStagingStatusRegisteredByRunId(ByVal tran As OracleTransaction, ByVal impRunId As Long, ByVal userId As String, ByVal pgId As String)
            Dim tables As String() = {
                "SUZUKI_SPIRITS_0600AND0630",
                "SUZUKI_SPIRITS_0602",
                "SUZUKI_SPIRITS_0650",
                "SUZUKI_SPIRITS_0651",
                "SUZUKI_SPIRITS_0814",
                "SUZUKI_SPIRITS_6604AND6634",
                "SUZUKI_SPIRITS_6624",
                "SUZUKI_SPIRITS_663NAND663SAND664T"
            }

            For Each tbl In tables
                Dim sql As String =
                    $" UPDATE {tbl} SET " &
                    "    status = 'REGISTERED', " &
                    "    updated_at = SYSDATE, " &
                    "    updated_user_id = :p_user_id, " &
                    "    updated_pg_id = :p_pg_id " &
                    " WHERE active_flag = 'Y' " &
                    "   AND (status IS NULL OR status <> 'REGISTERED') "
                If impRunId > 0 Then
                    sql &= " AND imp_run_id = :p_imp_run_id"
                End If

                Using cmd As New OracleCommand(sql, tran.Connection)
                    cmd.Transaction = tran
                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text
                    cmd.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(userId, 9)
                    cmd.Parameters.Add(":p_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(pgId, 150)
                    If impRunId > 0 Then
                        cmd.Parameters.Add(":p_imp_run_id", OracleDbType.Int64).Value = impRunId
                    End If
                    cmd.ExecuteNonQuery()
                End Using
            Next
        End Sub

        ''' <summary>
        ''' 指定した取引先設定IDのデータを正規テーブル(orders)に反映する
        ''' </summary>
        ''' <param name="tran">呼び出し元から引き継ぐトランザクション</param>
        ''' <param name="customerSettingId">対象の取引先設定ID</param>
        ''' <param name="updatedAt">更新日時</param>
        ''' <param name="updateUserId">更新実行ユーザーID</param>
        ''' <param name="updatepgId">更新プログラムID</param>
        Public Sub UpdateOrdersFromStage(ByVal tran As OracleTransaction,
                                            ByVal customerSettingId As Long,
                                            ByVal updatedAt As DateTime,
                                            ByVal updateUserId As String,
                                            ByVal updatepgId As String)

            ' ORDER_IDをキーにして、受注ワーク(orders_stage)から正規(orders)へ更新をかける
            'Const sql As String = "
            '        MERGE INTO orders tgt
            '        USING (
            '            SELECT 
            '                order_id, 
            '                customer_order_no,
            '                due_date,
            '                customer_item_no,
            '                demand_qty, 
            '                status, 
            '                active_flag
            '            FROM orders_stage
            '            WHERE imp_file_stage_id = :p_imp_file_stage_id
            '        ) src
            '        ON (tgt.order_id = src.order_id)
            '        WHEN MATCHED THEN
            '            UPDATE SET
            '                tgt.customer_order_no = src.customer_order_no,                
            '                tgt.due_date = src.due_date,
            '                tgt.customer_item_no = src.customer_item_no,
            '                tgt.demand_qty = src.demand_qty,
            '                tgt.status = src.status,
            '                tgt.active_flag = src.active_flag,
            '                tgt.updated_at = :p_updated_at,
            '                tgt.updated_user_id = :p_user_id,
            '                tgt.updated_pg_id = :p_updated_pg_id"
            Const sql As String = "
                    MERGE INTO orders tgt
                    USING (
                        SELECT 
                            order_id, 
                            customer_order_no,
                            due_date,
                            customer_item_no,
                            demand_qty, 
                            status, 
                            active_flag,
                            updated_at,
                            updated_user_id,
                            updated_pg_id
                        FROM orders_stage
                        WHERE customer_setting_id = :p_customer_setting_id
                    ) src
                    ON (tgt.order_id = src.order_id)
                    WHEN MATCHED THEN
                        UPDATE SET
                            tgt.customer_order_no = src.customer_order_no,                
                            tgt.due_date = src.due_date,
                            tgt.customer_item_no = src.customer_item_no,
                            tgt.demand_qty = src.demand_qty,
                            tgt.status = src.status,
                            tgt.active_flag = src.active_flag,
                            tgt.updated_at = src.updated_at,
                            tgt.updated_user_id = src.updated_user_id,
                            tgt.updated_pg_id = src.updated_pg_id"

            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                ' パラメータの設定
                'cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Long).Value = impFileStageId
                cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId
                'cmd.Parameters.Add(":p_updated_at", OracleDbType.Date).Value = updatedAt
                'cmd.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(updateUserId, 9)
                'cmd.Parameters.Add(":p_updated_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(updatepgId, 150)

                ' 実行（一致するレコードを一括で更新）
                Dim updatedCount As Integer = cmd.ExecuteNonQuery()

            End Using
        End Sub

        ''' <summary>
        ''' 指定した取引先設定IDのデータを正規テーブル(orders)に反映する
        ''' </summary>
        ''' <param name="tran">呼び出し元から引き継ぐトランザクション</param>
        ''' <param name="customerSettingId">対象の取引先設定ID</param>
        ''' <param name="updatedAt">更新日時</param>
        ''' <param name="updateUserId">更新実行ユーザーID</param>
        ''' <param name="updatepgId">更新プログラムID</param>
        Public Function InsertOrdersFromStage(ByVal tran As OracleTransaction,
                                            ByVal customerSettingId As Long,
                                            ByVal updatedAt As DateTime,
                                            ByVal updateUserId As String,
                                            ByVal updatepgId As String) As Integer

            Dim insertedCount As Integer = 0

            ' 受注ワーク(orders_stage)から正規(orders)へデータを追加する
            'Const sql As String =
            '            "INSERT INTO orders (" &
            '            "  customer_setting_id, customer_code, billing_to, customer_order_no, demand_status, ship_to, " &
            '            "  order_date, due_date, customer_item_no, item_no, " &
            '            "  demand_qty, demand_unit, currency_code, ship_stock_location, company_id, " &
            '            "  product_code, billing_standard, ship_process_type, delivery_instr_flag, " &
            '            "  remarks, delivery_code, total_ship_qty, transport_method, " &
            '            "  customer_order_line_no, " &
            '            "  pre_daily_order_qty, pre_daily_delivery_date, imp_file_id, " &
            '            "  order_type, prorated_type, customer_info_type, info_type, self_fcst_flag, self_fcst_delete_flag, " &
            '            "  reconcile_type, imp_run_id, status, active_flag, " &
            '            "  created_at, created_user_id, created_pg_id, " &
            '            "  updated_at, updated_user_id, updated_pg_id, " &
            '            "  stra_order_qty, stra_ship_qty, stra_order_backlog " &
            '            ") SELECT " &
            '            "  customer_setting_id, customer_code, billing_to, customer_order_no, demand_status, ship_to, " &
            '            "  order_date, due_date, customer_item_no, item_no, " &
            '            "  demand_qty, demand_unit, currency_code, ship_stock_location, company_id, " &
            '            "  product_code, billing_standard, ship_process_type, delivery_instr_flag, " &
            '            "  remarks, delivery_code, total_ship_qty, transport_method, " &
            '            "  customer_order_line_no, " &
            '            "  pre_daily_order_qty, pre_daily_delivery_date, imp_file_stage_id, " &
            '            "  order_type, prorated_type, customer_info_type, info_type, self_fcst_flag, self_fcst_delete_flag, " &
            '            "  reconcile_type, imp_run_id, status, active_flag, " &
            '            "  :p_updated_at, :p_user_id, :p_updated_pg_id, " &
            '            "  :p_updated_at, :p_user_id, :p_updated_pg_id, " &
            '            "  stra_order_qty, stra_ship_qty, stra_order_backlog " &
            '            "  FROM orders_stage " &
            '            "  WHERE customer_setting_id = :p_customer_setting_id " &
            '            "  AND status = 'PROCESSED' " &
            '            "  AND order_id IS NULL " &
            '            "  AND active_flag = 'Y' "
#If CalenderType Then
            Const sql As String =
                        "INSERT INTO orders (" &
                        "  customer_setting_id, customer_code, billing_to, customer_order_no, demand_status, ship_to, " &
                        "  order_date, due_date, customer_item_no, item_no, " &
                        "  demand_qty, demand_unit, currency_code, ship_stock_location, company_id, " &
                        "  product_code, billing_standard, ship_process_type, delivery_instr_flag, " &
                        "  remarks, delivery_code, total_ship_qty, transport_method, " &
                        "  customer_order_line_no, " &
                        "  pre_daily_order_qty, pre_daily_delivery_date, imp_file_id, " &
                        "  order_type, prorated_type, customer_info_type, info_type, self_fcst_flag, self_fcst_delete_flag, " &
                        "  reconcile_type, imp_run_id, status, active_flag, " &
                        "  created_at, created_user_id, created_pg_id, " &
                        "  updated_at, updated_user_id, updated_pg_id, " &
                        "  stra_order_qty, stra_ship_qty, stra_order_backlog, " &
                        "  order_time, sales_unit_price, delivery_time, " &
                        "  usage_location, production_category, container_no, " &
                        "  container_capacity, customer_lot_no, initial_flag, order_reason, " &
                        "  target_reference_date_type, target_reference_date, info_type_code, " &
                        "  delivery_type, production_month_type, " &
                        "  calender_type, expiry_date, effective_date " &
                        ") SELECT " &
                        "  customer_setting_id, customer_code, billing_to, customer_order_no, demand_status, ship_to, " &
                        "  order_date, due_date, customer_item_no, item_no, " &
                        "  demand_qty, demand_unit, currency_code, ship_stock_location, company_id, " &
                        "  product_code, billing_standard, ship_process_type, delivery_instr_flag, " &
                        "  remarks, delivery_code, total_ship_qty, transport_method, " &
                        "  customer_order_line_no, " &
                        "  pre_daily_order_qty, pre_daily_delivery_date, imp_file_stage_id, " &
                        "  order_type, prorated_type, customer_info_type, info_type, self_fcst_flag, self_fcst_delete_flag, " &
                        "  reconcile_type, imp_run_id, status, active_flag, " &
                        "  :p_updated_at, :p_user_id, :p_updated_pg_id, " &
                        "  :p_updated_at, :p_user_id, :p_updated_pg_id, " &
                        "  stra_order_qty, stra_ship_qty, stra_order_backlog, " &
                        "  order_time, sales_unit_price, delivery_time, " &
                        "  usage_location, production_category, container_no, " &
                        "  container_capacity, customer_lot_no, initial_flag, order_reason, " &
                        "  target_reference_date_type, target_reference_date, info_type_code, " &
                        "  delivery_type, production_month_type, " &
                        "  calender_type, expiry_date, effective_date " &
                        "  FROM orders_stage " &
                        "  WHERE customer_setting_id = :p_customer_setting_id " &
                        "  AND status = 'PROCESSED' " &
                        "  AND order_id IS NULL " &
                        "  AND active_flag = 'Y' "
#Else
            Const sql As String =
                        "INSERT INTO orders (" &
                        "  customer_setting_id, customer_code, billing_to, customer_order_no, demand_status, ship_to, " &
                        "  order_date, due_date, customer_item_no, item_no, " &
                        "  demand_qty, demand_unit, currency_code, ship_stock_location, company_id, " &
                        "  product_code, billing_standard, ship_process_type, delivery_instr_flag, " &
                        "  remarks, delivery_code, total_ship_qty, transport_method, " &
                        "  customer_order_line_no, " &
                        "  pre_daily_order_qty, pre_daily_delivery_date, imp_file_id, " &
                        "  order_type, prorated_type, customer_info_type, info_type, self_fcst_flag, self_fcst_delete_flag, " &
                        "  reconcile_type, imp_run_id, status, active_flag, " &
                        "  created_at, created_user_id, created_pg_id, " &
                        "  updated_at, updated_user_id, updated_pg_id, " &
                        "  stra_order_qty, stra_ship_qty, stra_order_backlog, " &
                        "  order_time, sales_unit_price, delivery_time, " &
                        "  usage_location, production_category, container_no, " &
                        "  container_capacity, customer_lot_no, initial_flag, order_reason, " &
                        "  target_reference_date_type, target_reference_date, info_type_code, " &
                        "  delivery_type, production_month_type " &
                        ") SELECT " &
                        "  customer_setting_id, customer_code, billing_to, customer_order_no, demand_status, ship_to, " &
                        "  order_date, due_date, customer_item_no, item_no, " &
                        "  demand_qty, demand_unit, currency_code, ship_stock_location, company_id, " &
                        "  product_code, billing_standard, ship_process_type, delivery_instr_flag, " &
                        "  remarks, delivery_code, total_ship_qty, transport_method, " &
                        "  customer_order_line_no, " &
                        "  pre_daily_order_qty, pre_daily_delivery_date, imp_file_stage_id, " &
                        "  order_type, prorated_type, customer_info_type, info_type, self_fcst_flag, self_fcst_delete_flag, " &
                        "  reconcile_type, imp_run_id, status, active_flag, " &
                        "  :p_updated_at, :p_user_id, :p_updated_pg_id, " &
                        "  :p_updated_at, :p_user_id, :p_updated_pg_id, " &
                        "  stra_order_qty, stra_ship_qty, stra_order_backlog, " &
                        "  order_time, sales_unit_price, delivery_time, " &
                        "  usage_location, production_category, container_no, " &
                        "  container_capacity, customer_lot_no, initial_flag, order_reason, " &
                        "  target_reference_date_type, target_reference_date, info_type_code, " &
                        "  delivery_type, production_month_type " &
                        "  FROM orders_stage " &
                        "  WHERE customer_setting_id = :p_customer_setting_id " &
                        "  AND status = 'PROCESSED' " &
                        "  AND order_id IS NULL " &
                        "  AND active_flag = 'Y' "
#End If
            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                ' パラメータの設定
                cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId
                cmd.Parameters.Add(":p_updated_at", OracleDbType.Date).Value = updatedAt
                cmd.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(updateUserId, 9)
                cmd.Parameters.Add(":p_updated_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(updatepgId, 150)

                ' 実行
                insertedCount = cmd.ExecuteNonQuery()

            End Using

            Return insertedCount

        End Function

        ''' <summary>
        ''' 指定した取引先設定IDのデータ受注テーブル(orders)のデータを受注履歴テーブル(orders_history)に反映する
        ''' </summary>
        ''' <param name="tran">呼び出し元から引き継ぐトランザクション</param>
        ''' <param name="customerSettingId">対象の取引先設定ID</param>
        ''' <param name="updatedAt">更新日時</param>
        ''' <param name="updateUserId">更新実行ユーザーID</param>
        ''' <param name="updatepgId">更新プログラムID</param>
        Public Sub InsertHistoryFromOrders(ByVal tran As OracleTransaction,
                                            ByVal customerSettingId As Long,
                                            ByVal updatedAt As DateTime,
                                            ByVal updateUserId As String,
                                            ByVal updatepgId As String)

            ' 受注履歴テーブル(orders_history)へ受注テーブル(orders)のデータを追加する
            'Const sql As String =
            '            "INSERT INTO orders_history (" &
            '            "  order_id, customer_setting_id, customer_code, billing_to, customer_order_no, demand_status, ship_to, " &
            '            "  order_date, due_date, ship_scheduled_date, customer_item_no, item_no, " &
            '            "  demand_qty, demand_unit, currency_code, ship_stock_location, company_id, " &
            '            "  product_code, billing_standard, ship_process_type, delivery_instr_flag, " &
            '            "  order_no, remarks, delivery_code, total_ship_qty, ship_date, transport_method, " &
            '            "  customer_order_line_no, " &
            '            "  pre_daily_order_qty, pre_daily_delivery_date, imp_file_id, " &
            '            "  order_type, prorated_type, customer_info_type, info_type, self_fcst_flag, self_fcst_delete_flag, " &
            '            "  reconcile_type, imp_run_id, status, active_flag, " &
            '            "  created_at, created_user_id, created_pg_id, " &
            '            "  updated_at, updated_user_id, updated_pg_id, " &
            '            "  stra_order_qty, stra_ship_qty, stra_order_backlog " &
            '            ") SELECT " &
            '            "  order_id, customer_setting_id, customer_code, billing_to, customer_order_no, demand_status, ship_to, " &
            '            "  order_date, due_date, ship_scheduled_date, customer_item_no, item_no, " &
            '            "  demand_qty, demand_unit, currency_code, ship_stock_location, company_id, " &
            '            "  product_code, billing_standard, ship_process_type, delivery_instr_flag, " &
            '            "  order_no, remarks, delivery_code, total_ship_qty, ship_date, transport_method, " &
            '            "  customer_order_line_no, " &
            '            "  pre_daily_order_qty, pre_daily_delivery_date, imp_file_id, " &
            '            "  order_type, prorated_type, customer_info_type, info_type, self_fcst_flag, self_fcst_delete_flag, " &
            '            "  reconcile_type, imp_run_id, status, active_flag, " &
            '            "  created_at, created_user_id, created_pg_id, " &
            '            "  updated_at, updated_user_id, updated_pg_id, " &
            '            "  stra_order_qty, stra_ship_qty, stra_order_backlog " &
            '            "  FROM orders " &
            '            "  WHERE customer_setting_id = :p_customer_setting_id " &
            '            "  AND status = 'PROCESSED' " &
            '            "  AND active_flag = 'Y' " &
            '            "  AND created_at = :p_updated_at " &
            '            "  AND created_user_id = :p_user_id " &
            '            "  AND created_pg_id = :p_updated_pg_id "
#If CalenderType Then
            Const sql As String =
                        "INSERT INTO orders_history (" &
                        "  order_id, customer_setting_id, customer_code, billing_to, customer_order_no, demand_status, ship_to, " &
                        "  order_date, due_date, ship_scheduled_date, customer_item_no, item_no, " &
                        "  demand_qty, demand_unit, currency_code, ship_stock_location, company_id, " &
                        "  product_code, billing_standard, ship_process_type, delivery_instr_flag, " &
                        "  order_no, remarks, delivery_code, total_ship_qty, ship_date, transport_method, " &
                        "  customer_order_line_no, " &
                        "  pre_daily_order_qty, pre_daily_delivery_date, imp_file_id, " &
                        "  order_type, prorated_type, customer_info_type, info_type, self_fcst_flag, self_fcst_delete_flag, " &
                        "  reconcile_type, imp_run_id, status, active_flag, " &
                        "  created_at, created_user_id, created_pg_id, " &
                        "  updated_at, updated_user_id, updated_pg_id, " &
                        "  stra_order_qty, stra_ship_qty, stra_order_backlog, " &
                        "  order_time, sales_unit_price, delivery_time, " &
                        "  usage_location, production_category, container_no, " &
                        "  container_capacity, customer_lot_no, initial_flag, order_reason, " &
                        "  target_reference_date_type, target_reference_date, info_type_code, " &
                        "  delivery_type, production_month_type, " &
                        "  calender_type, expiry_date, effective_date " &
                        ") SELECT " &
                        "  order_id, customer_setting_id, customer_code, billing_to, customer_order_no, demand_status, ship_to, " &
                        "  order_date, due_date, ship_scheduled_date, customer_item_no, item_no, " &
                        "  demand_qty, demand_unit, currency_code, ship_stock_location, company_id, " &
                        "  product_code, billing_standard, ship_process_type, delivery_instr_flag, " &
                        "  order_no, remarks, delivery_code, total_ship_qty, ship_date, transport_method, " &
                        "  customer_order_line_no, " &
                        "  pre_daily_order_qty, pre_daily_delivery_date, imp_file_id, " &
                        "  order_type, prorated_type, customer_info_type, info_type, self_fcst_flag, self_fcst_delete_flag, " &
                        "  reconcile_type, imp_run_id, status, active_flag, " &
                        "  created_at, created_user_id, created_pg_id, " &
                        "  updated_at, updated_user_id, updated_pg_id, " &
                        "  stra_order_qty, stra_ship_qty, stra_order_backlog, " &
                        "  order_time, sales_unit_price, delivery_time, " &
                        "  usage_location, production_category, container_no, " &
                        "  container_capacity, customer_lot_no, initial_flag, order_reason, " &
                        "  target_reference_date_type, target_reference_date, info_type_code, " &
                        "  delivery_type, production_month_type, " &
                        "  calender_type, expiry_date, effective_date " &
                        "  FROM orders " &
                        "  WHERE customer_setting_id = :p_customer_setting_id " &
                        "  AND status = 'PROCESSED' " &
                        "  AND active_flag = 'Y' " &
                        "  AND created_at = :p_updated_at " &
                        "  AND created_user_id = :p_user_id " &
                        "  AND created_pg_id = :p_updated_pg_id "
#Else
            Const sql As String =
                        "INSERT INTO orders_history (" &
                        "  order_id, customer_setting_id, customer_code, billing_to, customer_order_no, demand_status, ship_to, " &
                        "  order_date, due_date, ship_scheduled_date, customer_item_no, item_no, " &
                        "  demand_qty, demand_unit, currency_code, ship_stock_location, company_id, " &
                        "  product_code, billing_standard, ship_process_type, delivery_instr_flag, " &
                        "  order_no, remarks, delivery_code, total_ship_qty, ship_date, transport_method, " &
                        "  customer_order_line_no, " &
                        "  pre_daily_order_qty, pre_daily_delivery_date, imp_file_id, " &
                        "  order_type, prorated_type, customer_info_type, info_type, self_fcst_flag, self_fcst_delete_flag, " &
                        "  reconcile_type, imp_run_id, status, active_flag, " &
                        "  created_at, created_user_id, created_pg_id, " &
                        "  updated_at, updated_user_id, updated_pg_id, " &
                        "  stra_order_qty, stra_ship_qty, stra_order_backlog, " &
                        "  order_time, sales_unit_price, delivery_time, " &
                        "  usage_location, production_category, container_no, " &
                        "  container_capacity, customer_lot_no, initial_flag, order_reason, " &
                        "  target_reference_date_type, target_reference_date, info_type_code, " &
                        "  delivery_type, production_month_type " &
                        ") SELECT " &
                        "  order_id, customer_setting_id, customer_code, billing_to, customer_order_no, demand_status, ship_to, " &
                        "  order_date, due_date, ship_scheduled_date, customer_item_no, item_no, " &
                        "  demand_qty, demand_unit, currency_code, ship_stock_location, company_id, " &
                        "  product_code, billing_standard, ship_process_type, delivery_instr_flag, " &
                        "  order_no, remarks, delivery_code, total_ship_qty, ship_date, transport_method, " &
                        "  customer_order_line_no, " &
                        "  pre_daily_order_qty, pre_daily_delivery_date, imp_file_id, " &
                        "  order_type, prorated_type, customer_info_type, info_type, self_fcst_flag, self_fcst_delete_flag, " &
                        "  reconcile_type, imp_run_id, status, active_flag, " &
                        "  created_at, created_user_id, created_pg_id, " &
                        "  updated_at, updated_user_id, updated_pg_id, " &
                        "  stra_order_qty, stra_ship_qty, stra_order_backlog, " &
                        "  order_time, sales_unit_price, delivery_time, " &
                        "  usage_location, production_category, container_no, " &
                        "  container_capacity, customer_lot_no, initial_flag, order_reason, " &
                        "  target_reference_date_type, target_reference_date, info_type_code, " &
                        "  delivery_type, production_month_type " &
                        "  FROM orders " &
                        "  WHERE customer_setting_id = :p_customer_setting_id " &
                        "  AND status = 'PROCESSED' " &
                        "  AND active_flag = 'Y' " &
                        "  AND created_at = :p_updated_at " &
                        "  AND created_user_id = :p_user_id " &
                        "  AND created_pg_id = :p_updated_pg_id "
#End If
            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                ' パラメータの設定
                cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int64).Value = customerSettingId
                cmd.Parameters.Add(":p_updated_at", OracleDbType.Date).Value = updatedAt
                cmd.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = SafeVarchar(updateUserId, 9)
                cmd.Parameters.Add(":p_updated_pg_id", OracleDbType.Varchar2, 150).Value = SafeVarchar(updatepgId, 150)

                ' 実行
                Dim insertedCount As Integer = cmd.ExecuteNonQuery()

            End Using
        End Sub

        ''' <summary>
        ''' 正規データ更新 (ORDERSテーブルのIMP_FILE_IDを更新する)
        ''' </summary>
        ''' <param name="tran">トランザクション</param>
        ''' <param name="newImpFileId">INSERT(取込ファイル)処理にて取得した新しいIMP_FILE_ID</param>
        ''' <param name="impFileStageId">現在処理中の一時取込ファイルID</param>
        Public Sub UpdateOrdersImpFileId(ByVal tran As OracleTransaction,
                                         ByVal newImpFileId As Long,
                                         ByVal impFileStageId As Long)

            ' 抽出条件：IMP_FILE_STAGE_ID (一時取込ファイルID)
            ' 更新内容：IMP_FILE_ID をセット
            Const sql As String = "
                    UPDATE orders
                    SET imp_file_id = :p_new_imp_file_id
                    WHERE imp_file_id = :p_imp_file_stage_id"

            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                ' パラメータの設定
                ' ※newImpFileId は「正規データ追加」メソッドの戻り値を使用します
                cmd.Parameters.Add(":p_new_imp_file_id", OracleDbType.Long).Value = newImpFileId
                cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Long).Value = impFileStageId

                ' 実行
                Dim updatedCount As Integer = cmd.ExecuteNonQuery()

                ' ログ出力など（必要に応じて）
                ' Console.WriteLine($"{updatedCount} 件の受注データを更新しました。")
            End Using
        End Sub

        ' 受注ワーク一覧取得
        Public Function GetOrdersStage(
            Optional ByVal customerCode As String = Nothing,
            Optional ByVal customerName As String = Nothing,
            Optional ByVal profitCenter As String = Nothing,
            Optional ByVal customerUnitName As String = Nothing,
            Optional ByVal status As String = Nothing,
            Optional ByVal prodMgmtUserId As String = Nothing,
            Optional ByVal activeFlag As String = Nothing,
            Optional ByVal additionalOption As String = Nothing
        ) As DataTable

            Dim dt As New DataTable()
            Dim sb As New StringBuilder()
            sb.AppendLine("SELECT ")
            sb.AppendLine("  order_id                   AS ""OrderId"", ")
            sb.AppendLine("  customer_setting_id        AS ""CustomerSettingId"", ")
            sb.AppendLine("  customer_code              AS ""CustomerCode"", ")
            sb.AppendLine("  customer_name              AS ""CustomerName"", ")
            sb.AppendLine("  profit_center              AS ""ProfitCenter"", ")
            sb.AppendLine("  customer_unit_id           AS ""CustomerUnitId"", ")
            sb.AppendLine("  customer_unit_name         AS ""CustomerUnitName"", ")
            sb.AppendLine("  billing_to                 AS ""BillingTo"", ")
            sb.AppendLine("  customer_order_no          AS ""CustomerOrderNo"", ")
            sb.AppendLine("  demand_status              AS ""DemandStatus"", ")
            sb.AppendLine("  ship_to                    AS ""ShipTo"", ")
            sb.AppendLine("  order_date                 AS ""OrderDate"", ")
            sb.AppendLine("  due_date                   AS ""DueDate"", ")
            sb.AppendLine("  ship_scheduled_date        AS ""ShipScheduledDate"", ")
            sb.AppendLine("  customer_item_no           AS ""CustomerItemNo"", ")
            sb.AppendLine("  item_no                    AS ""ItemNo"", ")
            sb.AppendLine("  demand_qty                 AS ""DemandQty"", ")
            sb.AppendLine("  demand_unit                AS ""DemandUnit"", ")
            sb.AppendLine("  currency_code              AS ""CurrencyCode"", ")
            sb.AppendLine("  ship_stock_location        AS ""ShipStockLocation"", ")
            sb.AppendLine("  company_id                 AS ""CompanyId"", ")
            sb.AppendLine("  product_code               AS ""ProductCode"", ")
            sb.AppendLine("  billing_standard           AS ""BillingStandard"", ")
            sb.AppendLine("  ship_process_type          AS ""ship_process_type"", ")
            sb.AppendLine("  delivery_instr_flag        AS ""DeliveryInstrFlag"", ")
            sb.AppendLine("  order_no                   AS ""OrderNo"", ")
            sb.AppendLine("  remarks                    AS ""Remarks"", ")
            sb.AppendLine("  delivery_code              AS ""DeliveryCode"", ")
            sb.AppendLine("  total_ship_qty             AS ""TotalShipQty"", ")
            sb.AppendLine("  ship_date                  AS ""ShipDate"", ")
            sb.AppendLine("  transport_method           AS ""TransportMethod"", ")
            sb.AppendLine("  ship_plan_date             AS ""ShipPlanDate"", ")
            sb.AppendLine("  customer_order_line_no     AS ""CustomerOrderLineNo"", ")
            sb.AppendLine("  pre_daily_order_qty        AS ""PreDailyOrderQty"", ")
            sb.AppendLine("  pre_daily_delivery_date    AS ""PreDailyDeliveryDate"", ")
            sb.AppendLine("  imp_file_id                AS ""ImpFileId"", ")
            sb.AppendLine("  order_type                 AS ""OrderType"", ")
            sb.AppendLine("  prorated_type              AS ""ProratedType"", ")
            sb.AppendLine("  customer_info_type         AS ""CustomerInfoType"", ")
            sb.AppendLine("  info_type                  AS ""InfoType"", ")
            sb.AppendLine("  self_fcst_flag             AS ""SalfFcstFlag"", ")
            sb.AppendLine("  self_fcst_delete_flag      AS ""SalfFcstDeleteFlag"", ")
            sb.AppendLine("  reconcile_type             AS ""ReconcileType"", ")
            sb.AppendLine("  imp_run_id                 AS ""ImpRunId"", ")
            sb.AppendLine("  status                     AS ""Status"", ")
            sb.AppendLine("  active_flag                AS ""ActiveFlag"", ")
            sb.AppendLine("  created_at                 AS ""CreatedAt"", ")
            sb.AppendLine("  created_user_id            AS ""CreatedUserId"", ")
            sb.AppendLine("  created_user_id            AS ""CreatedUserId"", ")
            sb.AppendLine("  created_pg_id              AS ""CreatedPgId"", ")
            sb.AppendLine("  updated_at                 AS ""UpdatedAt"", ")
            sb.AppendLine("  updated_user_id            AS ""UpdatedUserId"", ")
            sb.AppendLine("  updated_pg_id              AS ""UpdatedPgId"",")
            sb.AppendLine("  prod_mgmt_user_id          AS ""ProdMgmtUserId"" ")
            ' Pharse2
            'sb.AppendLine("  stra_order_qty             AS ""StraOrderQty"" ")
            'sb.AppendLine("  stra_ship_qty              AS ""StraShipQty"" ")
            'sb.AppendLine("  stra_order_backlog         AS ""StraOrderBacklog"" ")
#If CalenderType Then
            sb.AppendLine("  calender_type              AS ""CalenderType"", ")
            sb.AppendLine("  expiry_date                AS ""ExpiryDate"", ")
            sb.AppendLine("  effective_date             AS ""EffectiveDate"", ")
#End If
            sb.AppendLine("FROM orders_stage_view ")
            sb.AppendLine("WHERE 1=1 ")

            Dim prm As New List(Of OracleParameter)()

            ' 文字列を安全にLIKEパターンへ（%と_をエスケープしてから %term% に）
            Dim pCustomerCode As String = Utils.BuildLikePattern(customerCode, LikeMode.Contains)
            Dim pCustomerName As String = Utils.BuildLikePattern(customerName, LikeMode.Contains)
            Dim pProfitCenter As String = Utils.BuildLikePattern(profitCenter, LikeMode.Contains)
            Dim pCustomerUnitName As String = Utils.BuildLikePattern(customerUnitName, LikeMode.Contains)
            Dim pProdMgmtUserId As String = Utils.BuildLikePattern(prodMgmtUserId, LikeMode.Contains)

            Dim pActiveFlag As String = If(String.IsNullOrWhiteSpace(activeFlag), Nothing, activeFlag.Trim())

            If pCustomerCode IsNot Nothing Then
                sb.AppendLine("AND UPPER(customer_code) LIKE UPPER(:p_ccode) ESCAPE '\' ")
                prm.Add(New OracleParameter(":p_ccode", OracleDbType.Varchar2) With {.Value = pCustomerCode})
            End If

            If pCustomerName IsNot Nothing Then
                sb.AppendLine("AND UPPER(customer_name) LIKE UPPER(:p_cname) ESCAPE '\' ")
                prm.Add(New OracleParameter(":p_cname", OracleDbType.Varchar2) With {.Value = pCustomerCode})
            End If

            If pProfitCenter IsNot Nothing Then
                sb.AppendLine("AND UPPER(profit_center) LIKE UPPER(:p_pc) ESCAPE '\' ")
                prm.Add(New OracleParameter(":p_pc", OracleDbType.Varchar2) With {.Value = pProfitCenter})
            End If

            If pCustomerUnitName IsNot Nothing Then
                sb.AppendLine("AND UPPER(customer_unit_name) LIKE UPPER(:p_cuname) ESCAPE '\' ")
                prm.Add(New OracleParameter(":p_cuname", OracleDbType.Varchar2) With {.Value = pCustomerUnitName})
            End If

            If status IsNot Nothing Then
                sb.AppendLine("AND UPPER(status) LIKE UPPER(:p_status) ESCAPE '\' ")
                prm.Add(New OracleParameter(":p_status", OracleDbType.Varchar2) With {.Value = status})
            End If

            If pProdMgmtUserId IsNot Nothing Then
                Dim isAdmin As Boolean = String.Equals(prodMgmtUserId, AdminUserID, StringComparison.OrdinalIgnoreCase)
                If Not isAdmin Then
                    'sb.AppendLine("AND UPPER(prod_mgmt_user_id) = :p_user ")
                    sb.AppendLine("AND UPPER(prod_mgmt_user_id) LIKE UPPER(:p_user) ")
                    prm.Add(New OracleParameter(":p_user", OracleDbType.Varchar2) With {.Value = pProdMgmtUserId})
                End If
            End If

            If Not String.IsNullOrEmpty(pActiveFlag) Then
                'sb.AppendLine("AND UPPER(active_flag) = :p_active ")
                sb.AppendLine("AND UPPER(active_flag) = UPPER(:p_active) ")
                prm.Add(New OracleParameter(":p_active", OracleDbType.Char) With {.Value = pActiveFlag})
            End If

            If (additionalOption IsNot Nothing) Then
                sb.AppendLine(additionalOption)
            Else
                sb.AppendLine("ORDER BY created_at, customer_setting_id ")
            End If

            Using conn As New OracleConnection(_connectionString)
                Using cmd As New OracleCommand(sb.ToString(), conn)
                    cmd.BindByName = True
                    cmd.CommandType = CommandType.Text
                    If prm.Count > 0 Then cmd.Parameters.AddRange(prm.ToArray())
                    conn.Open()
                    Using reader As OracleDataReader = cmd.ExecuteReader()
                        dt.Load(reader)
                    End Using
                End Using
            End Using

            Return dt
        End Function

        '2026/03/26 酒井 ed

        ''' <summary>
        '''  受注ファイル出力 出荷状況チェック PROD_PLAN_STAGE 更新(Pharse-2 )
        ''' </summary>
        ''' <returns></returns>
        Public Function ShippingStatusCheck(conn As OracleConnection, tran As OracleTransaction, customerSettingId As Long, customerOrderNo As String, itemNo As String, updateDate As Date, userId As String) As String
            ' PROD_PLAN_HISTORY（生産計画履歴）と
            ' PROD_PLAN_STAGE（生産計画ワーク)テーブル
            ' 1) 両テーブルにある下記の フィールド値 を外部から与えて抽出します。
            '   CUSTOMER_SETTING_ID（取引先設定ID）
            '   CUSTOMER_ORDER_NO(客先発注No)
            '   ITEM_NO（品目No）
            ' 2) 抽出した 対になる両レコードのうち  次のフィールドが下記の条件の時 
            '   PROD_PLAN_HISTORY が STATUS = 'EXPORTED'、ACTIVE_FLAG = 'Y'
            '   PROD_PLAN_STAGE が STATUS = 'POST_PLAN_DUE_SET'、ACTIVE_FLAG = 'Y'
            ' 3)PROD_PLAN_STAGE の 下記フィールドを更新します。
            '   ACTIVE_FLAG(有効フラグ) = 'N'
            '   UPDATED_AT(更新日時) = [処理開始日時]
            '   UPDATED_USER_ID(更新ユーザーID) = [ログインユーザーID]
            '   UPDATED_PG_ID(更新プログラムID) = 'OrderExport'

            Dim sb As New StringBuilder()
            Dim errors = ""

            sb.AppendLine("MERGE INTO PROD_PLAN_STAGE target ")
            sb.AppendLine("USING ( ")
            sb.AppendLine("    SELECT  ")
            sb.AppendLine("        CUSTOMER_SETTING_ID, ")
            sb.AppendLine("        CUSTOMER_ORDER_NO, ")
            sb.AppendLine("        ITEM_NO ")
            sb.AppendLine("    FROM  ")
            sb.AppendLine("        PROD_PLAN_HISTORY ")
            sb.AppendLine("    WHERE  ")
            sb.AppendLine("        CUSTOMER_SETTING_ID = :p_customer_setting_id ")
            sb.AppendLine("        AND CUSTOMER_ORDER_NO = :p_customer_order_no ")
            sb.AppendLine("        AND ITEM_NO = :p_item_no ")
            sb.AppendLine("        AND STATUS = 'EXPORTED' ")
            sb.AppendLine("        AND ACTIVE_FLAG = 'Y' ")
            sb.AppendLine(") source ")
            sb.AppendLine("ON ( ")
            sb.AppendLine("    target.CUSTOMER_SETTING_ID = source.CUSTOMER_SETTING_ID ")
            sb.AppendLine("    AND target.CUSTOMER_ORDER_NO = source.CUSTOMER_ORDER_NO ")
            sb.AppendLine("    AND target.ITEM_NO = source.ITEM_NO ")
            sb.AppendLine("    AND target.STATUS = 'POST_PLAN_DUE_SET' ")
            sb.AppendLine("    AND target.ACTIVE_FLAG = 'Y' ")
            sb.AppendLine(") ")
            sb.AppendLine("WHEN MATCHED THEN ")
            sb.AppendLine("UPDATE SET ")
            sb.AppendLine("    target.ACTIVE_FLAG = 'N', ")
            sb.AppendLine("    target.UPDATED_AT = :p_date, ")
            sb.AppendLine("    target.UPDATED_USER_ID = :p_user_id, ")
            sb.AppendLine("    target.UPDATED_PG_ID = 'OrderExport' ")

            Try
                'Using conn As New OracleConnection(_connectionString)
                Using cmd As New OracleCommand(sb.ToString(), conn)
                    cmd.Parameters.Add(":p_customer_setting_id", OracleDbType.Int32).Value = customerSettingId
                    cmd.Parameters.Add(":p_customer_order_no", OracleDbType.Varchar2, 40).Value = customerOrderNo
                    cmd.Parameters.Add(":p_item_no", OracleDbType.Varchar2, 45).Value = itemNo
                    cmd.Parameters.Add(":p_date", OracleDbType.Date).Value = updateDate
                    cmd.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = userId
                    'conn.Open()
                    'Using tran As OracleTransaction = conn.BeginTransaction()
                    Dim cnt = cmd.ExecuteNonQuery()
                    'tran.Commit()
                End Using
                'conn.Close()
                'End Using
                'End Using

            Catch ex As Exception
                errors = ex.Message
            End Try

            Return errors

        End Function

        ''' <summary>
        ''' 受注ファイル出力ページ - 生産計画ワーク update
        ''' </summary>
        ''' <returns></returns>
        Public Function ProductionPlanWorkUpdate(conn As OracleConnection, tran As OracleTransaction, updateDate As Date, userId As String) As String

            Dim sb As New StringBuilder()
            Dim errors = ""

            sb.AppendLine("UPDATE PROD_PLAN_STAGE ")
            sb.AppendLine("SET ")
            sb.AppendLine("    STATUS = 'EXPORTED', ")
            sb.AppendLine("    UPDATED_AT = :p_date, ")
            sb.AppendLine("    UPDATED_USER_ID = :p_user_id, ")
            sb.AppendLine("    UPDATED_PG_ID = 'OrderExport' ")
            sb.AppendLine("WHERE ")
            sb.AppendLine("    STATUS = 'POST_PLAN_DUE_SET' ")
            sb.AppendLine("    AND ACTIVE_FLAG = 'Y' ")

            Try
                'Using conn As New OracleConnection(_connectionString)
                Using cmd As New OracleCommand(sb.ToString(), conn)
                    cmd.Parameters.Add(":p_date", OracleDbType.Date).Value = updateDate
                    cmd.Parameters.Add(":p_user_id", OracleDbType.Varchar2, 9).Value = userId
                    'conn.Open()
                    'Using tran As OracleTransaction = conn.BeginTransaction()
                    Dim cnt = cmd.ExecuteNonQuery()
                    'tran.Commit()
                End Using
                'conn.Close()
                'End Using
                'End Using

            Catch ex As Exception
                errors = ex.Message
            End Try

            Return errors

        End Function


        ''' <summary>
        ''' 納期設定 (受注取り込み後) 受注ワーク ORDERS_STAGE 更新    
        ''' </summary>
        ''' <param name="conn"></param>
        ''' <param name="tran"></param>
        ''' <param name="customerCode"></param>
        ''' <param name="profitCenter"></param>
        ''' <param name="customerSettingId"></param>
        ''' <param name="processingStartDate"></param>
        ''' <returns>error  "DBxxx エラー" + VbCrLf + "DBxxx エラー" </returns>
        Public Function DeliveryDateSetting(conn As OracleConnection, tran As OracleTransaction, customerCode As String, profitCenter As String, customerSettingId As Long, processingStartDate As Date, updateUserId As String, Optional createdUserID As String = Nothing) As String

            ' 受注ワーク追加 (次の条件レコードを Orders から Orders_Stage にコピーする)
            ' ①	CUSTOMER_SETTING_ID = 処理中のCUSTOMER_SETTING_ID（取引先設定ID） 
            ' ②	STATUS（ステータス） = 'PROCESSED'
            ' ③	ACTIVE_FLAG（有効フラグ）= 'Y'

            ' 受注ワーク STRA 納期設定 (Orders_Stage の納期値を更新する)
            ' 1. SHIP_SCHEDULED_DATE(出荷予定日) ORDERS_STAGE.DUE_DATE - SHPROUTM.FTRANLT- USRDEFFLDF.FUSRDEC1
            ' 2. SHIP_DATE(出荷日) ORDERS_STAGE.DUE_DATE - SHPROUTM.FTRANLT
            ' 3. SHIP_PLAN_DATE  ORDERS_STAGE.DUE_DATE - SHPROUTM.FTRANLT - USRDEFFLDF.FUSRDEC1
            ' 4. STATUS(ステータス) 'DUE_SET'
            ' 5. UPDATED_AT(更新日時)
            ' 6. UPDATED_USER_ID(更新ユーザーID)
            ' 7. UPDATED_PG_ID(更新プログラムID)
            ' 8. CUSTOMER_SETTING_ID(取引先設定ID)
            ' 対象の受注データテーブルorders の受注ID(ORDER_ID)を 受注ワークから探して
            ' 納期設定値を上書きする

            Dim errors As New List(Of String)()
            Dim repo As New OrderRepository(_connectionString)
            Dim reps As New OrderStageRepository(_connectionString)
            Dim reph As New OrderHistoryRepository(_connectionString)
            Dim shproutm = New ShproutmRepository(_connectionString)

            ' 受注ワーク追加
            ' ①	CUSTOMER_SETTING_ID = 処理中のCUSTOMER_SETTING_ID（取引先設定ID） 
            ' ②	STATUS（ステータス） = 'PROCESSED'
            ' ③	ACTIVE_FLAG（有効フラグ）= 'Y'
            Dim orders = repo.GetOrders(conn, tran, status:="PROCESSED", activeFlag:="Y", customerSettingId:=customerSettingId)
            Dim orderRows = repo.ToClass(orders)

            Dim dberror = reps.InsertRange(conn, tran, orderRows)
            If (dberror <> "") Then
                errors.Add(dberror)
            End If

            For Each orderRow In orderRows
                ' STRAMMIC DB チェック  
                Dim deliveryCode = orderRow.DeliveryCode
                dberror = shproutm.CheckShippingDestination(conn, tran, customerCode, deliveryCode)
                If (dberror <> "") Then
                    errors.Add(dberror)
                    tran.Rollback()
                    Continue For
                End If

                Dim itemNo = orderRow.ItemNo
                'FUSRDEC1 ((A)品揃リードタイム)
                'Dim assortLeadTime = shproutm.GetAssortmentLeadTime(customerCode, profitCenter, itemNo)
                Dim alt = shproutm.GetAssortmentLeadTime(customerCode, profitCenter, itemNo, False)
                If (alt.err <> "") Then
                    errors.Add(alt.err)
                End If
                Dim assortLeadTime = alt.lt

                'FTRANLT(輸送L/T)
                'Dim transferLeadTime = shproutm.GetTransferLeadTime(orderRow.ShipTo, orderRow.ShipStockLocation)
                Dim tlt = shproutm.GetTransferLeadTime(customerCode, profitCenter, itemNo, orderRow.ShipTo, orderRow.ShipStockLocation, False)
                If (tlt.err <> "") Then
                    errors.Add(tlt.err)
                End If
                Dim transferLeadTime = tlt.lt

                Dim orderid = orderRow.OrderId
                Dim dueDate = orderRow.DueDate
                ' Calender ID 固定値
#If CalenderType Then
                Dim calType = orderRow.CalenderType
#Else
                Dim calType = "00001"
#End If
                Dim cal = New CalenderRepository(_connectionString)
                ' (受注ワークテーブル.希望納期 - 出荷ルートマスター.輸送L/T - ユーザー定義マスタ.(A)品揃リードタイム)
                'Dim shipScaduleDate = cal.AddWorkingDays(conn, tran, calType, dueDate.Value, -(transferLeadTime + assortLeadTime))
                Dim shipScaduleDate = cal.AddWorkingDays2(calType, dueDate.Value, -(transferLeadTime + assortLeadTime))
                ' (受注ワークテーブル.希望納期 - 出荷ルートマスター.輸送L/T)
                'Dim shipdate = cal.AddWorkingDays(conn, tran, calType, dueDate.Value, -transferLeadTime)
                Dim shipdate = cal.AddWorkingDays2(calType, dueDate.Value, -transferLeadTime)
                ' (受注ワークテーブル.希望納期 - 出荷ルートマスター.輸送L/T - ユーザー定義マスタ.(A)品揃リードタイム)
                'Dim shipPlanDate = cal.AddWorkingDays(conn, tran, calType, dueDate.Value, -(transferLeadTime + assortLeadTime))
                Dim shipPlanDate = cal.AddWorkingDays2(calType, dueDate.Value, -(transferLeadTime + assortLeadTime))

                ' UPDATE(受注) 受注ワーク
                Dim status = "DUE_SET"
                Dim updateAt = processingStartDate
                Dim updatePgId = "DueDateSetting(Order)"
                dberror = reps.UpdateDeadline(conn, tran, orderId:=orderid, shipScheduledDate:=shipScaduleDate, shipDate:=shipdate, shipPlanDate:=shipPlanDate, status:=status, updatedAt:=updateAt, updatedUserId:=updateUserId, updatedPgId:=updatePgId, createdUserID:=createdUserID)
                If (dberror <> "") Then
                    errors.Add(dberror)
                    tran.Rollback()
                    Continue For
                End If
            Next
            ' 正規データ更新 受注データ
            ' 2026/06/03 SQL 更新に変更
            dberror = repo.OrderUpdate(conn, tran, customerSettingId)
            If (dberror <> "") Then
                errors.Add(dberror)
                tran.Rollback()
            End If
            ' 受注履歴追加
            ' 受注データ取得
            ' CUSTOMER_SETTING_ID(取引先設定ID)
            ' STATUS(ステータス) 'DUE_SET'
            orders = repo.GetOrders(conn, tran, status:="DUE_SET", customerSettingId:=customerSettingId)
            dberror = reph.InsertRange(conn, tran, repo.ToClass(orders))
            If (dberror <> "") Then
                errors.Add(dberror)
                tran.Rollback()
            End If

            ' 同じエラーをまとめる
            errors = errors.Distinct().ToList()

            Return String.Join(Environment.NewLine, errors)

        End Function

        '''' <summary>
        '''' Yamaha robotex 内示/確定/ASTI 内示 ファイル読み込み Orders_stage テーブルに追加する
        '''' </summary>
        '''' <param name="conn"></param>
        '''' <param name="tran"></param>
        '''' <param name="filename"></param>
        '''' <param name="userID"></param>
        '''' <param name="impfilestageId"></param>
        '''' <param name="customerSettingId"></param>
        '''' <param name="folderType"></param>
        '''' <returns></returns>
        'Public Function YamahaRobotexOrdersStageImport(conn As OracleConnection, tran As OracleTransaction, filename As String, userID As String, impfilestageId As Long, customerSettingId As Long, folderType As Integer, ByRef ErrFlg As Boolean, ByRef ErrFileFlg As Boolean, ByRef errcnt As Integer, ByRef errorsList As List(Of String), ByRef rowsForTemp2 As List(Of OrdersStageRow)) As String
        '    Dim calen = New CalenderRepository(_connectionString)
        '    Dim customerSetting = New CustomerRepository(_connectionString)
        '    Dim impRunRepo = New ImpRunRepository(_connectionString)
        '    Dim rt As String = ""
        '    Dim errors As String = ""
        '    ' 内示 は データ変換後の csv ファイルを読み込む
        '    ' マトリックス設定は 使用せずに 直値 固定値で読み込む
        '    ' 受注ワーク(orders_stage)に追加する    
        '    Dim customer = customerSetting.GetCustomerSetting(customerSettingId)
        '    Dim customerCode = customer.Rows(0).Item("CustomerCode").ToString()
        '    Dim deliverycode = "0001"
        '    Dim runRepo = impRunRepo.GetImpRun(conn, tran, status:="RUNNING", startedUserId:=userID)
        '    Dim impRunId = Long.Parse(runRepo.Rows(0).Item("ImpRunId").ToString())
        '    Dim stardedAt = Date.Parse(runRepo.Rows(0).Item("StartedAt").ToString())

        '    ' ファイル形式確認
        '    Dim ft = YamahaRobotexFileCheck(filename)

        '    ' ファイル読み込み ASTI 追加内示フォーマット変換
        '    Dim dt = YamahaRobotexCreateNewDataSetFromCsv(filename, ft)

        '    Dim unofficialNoticeCount = 5   ' 内示 Field 数
        '    Dim confirmedCount = 10         ' 確定 Field 数
        '    Dim sysDate = DateTime.Now      ' システム日付
        '    'Dim dt = Utils.ConvertCsvToDataTable(filename)
        '    Dim ordersStage As New List(Of OrdersStageRow)
        '    For Each row As DataRow In dt.Rows
        '        Dim orderStageRow = New OrdersStageRow
        '        Dim shipto = ""
        '        Dim customerItemNo As String = row.ItemArray(0).ToString()
        '        Dim productCode As String = ""
        '        Dim itemNo As String = ""
        '        Dim errMsg As String = ""
        '        Dim demandunit As String = ""
        '        Dim currencycode As String = ""
        '        Dim shipstocklocation As String = ""
        '        Dim orderType As Integer = folderType
        '        Dim proratedType As Integer = 1
        '        Dim reconciletype As String = ""
        '        Dim calType = "00001"
        '        Dim dtcvt As DateTime = DateTime.ParseExact(row.ItemArray("希望納期"), "yyyyMMdd", Nothing)
        '        Dim FirstWorkingDay = calen.GetFirstWorkingDay(calType, dtcvt)

        '        ' Field 検索
        '        If (GetShipTo(customerCode, deliverycode, shipto, errMsg) = False) Then
        '            errors = errors & errMsg & vbCrLf
        '        End If
        '        If (GetProductCode(customerCode, customerItemNo, productCode, itemNo, errMsg) = False) Then
        '            errors = errors & errMsg & vbCrLf
        '        End If
        '        If (GetDemandUnit(productCode, demandunit, errMsg) = False) Then
        '            errors = errors & errMsg & vbCrLf
        '        End If
        '        If (GetCurrencyCode(customerCode, currencycode, errMsg) = False) Then
        '            errors = errors & errMsg & vbCrLf
        '        End If
        '        If (GetShipStockLocation(productCode, shipstocklocation, errMsg) = False) Then
        '            errors = errors & errMsg & vbCrLf
        '        End If
        '        If (GetProratedType(customerSettingId, folderType, proratedType, errMsg) = False) Then
        '            errors = errors & errMsg & vbCrLf
        '        End If
        '        If (GetReconcileType(customerSettingId, folderType, reconciletype, errMsg) = False) Then
        '            errors = errors & errMsg & vbCrLf
        '        End If
        '        ' Yamaha Data set
        '        orderStageRow.CustomerSettingId = customerSettingId '/IMP_FILES_STAGE.CUSTOMER_SETTING_ID
        '        orderStageRow.CustomerCode = customerCode           '/CUSTOMER_SETTING_MST.CUSTOMER_CODE
        '        orderStageRow.ShipTo = customerCode & customerCode  '/'SECTD.FSECTCD + CUSTOMER_CODE
        '        orderStageRow.OrderDate = sysDate
        '        orderStageRow.ItemNo = itemNo                       '(品目No) ASTI 品番
        '        orderStageRow.DemandUnit = demandunit               '/ ITEMM.FUNIT
        '        orderStageRow.CurrencyCode = currencycode           '/ Sectm.FCURR
        '        orderStageRow.ShipStockLocation = shipstocklocation '/'SHPROUTM.FSHPWHCD
        '        orderStageRow.CompanyId = "1000"                    ' 固定値
        '        orderStageRow.ProductCode = productCode             '/ PRDSLSODRM.FPRDCD(品目No)
        '        orderStageRow.BillingStandard = "S"                 '/'S' 固定値
        '        'orderStageRow.DeliveryInstrFlag = / 納入指示('Y') 以外('N')
        '        'orderStageRow.Remarks = ""
        '        orderStageRow.DeliveryCode = "0001"                 '/0001 '固定値
        '        orderStageRow.TransportMethod = 2                   '/ 2 固定値
        '        orderStageRow.ImpFileStageId = impfilestageId       'IMP_FILES_STAGE.IMP_FILE_STAGE_ID
        '        orderStageRow.OrderType = orderType                 '/内示(1) 確定(2)
        '        orderStageRow.ProratedType = proratedType           '/ 日割り(1)
        '        orderStageRow.CustomerInfoType = Nothing            'null
        '        orderStageRow.InfoType = Nothing                    ' null
        '        'orderStageRow.SelfFcstDeleteFlag = "N"              '/'N'
        '        orderStageRow.ReconcileType = reconciletype         'IMP_RULE_MST.RECONCILE_TYPE
        '        orderStageRow.ImpRunId = impRunId                   'IMP_RUN.IMP_RUN_ID
        '        orderStageRow.CreatedAt = stardedAt                 'IMP_RUN.STARTED_AT
        '        orderStageRow.CreatedUserId = userID                'ログイン情報
        '        '-----------------------------------------------
        '        'customerCode
        '        orderStageRow.CustomerOrderNo = If(ft = YamahaRobotexType.UnofficialNotice, FirstWorkingDay, row("客先発注No"))
        '        'orderStageRow.OrderDate = DateTime.ParseExact(row("受注日"), "yyyyMMdd", Nothing)
        '        orderStageRow.DueDate = DateTime.ParseExact(row("希望納期"), "yyyyMMdd", Nothing)
        '        orderStageRow.CustomerItemNo = row("製品コード")
        '        orderStageRow.DemandQty = Long.Parse(row("需要数"))
        '        'orderStageRow.CurrencyCode
        '        'orderStageRow.ProductCode
        '        'orderStageRow.DeliveryCode
        '        'orderStageRow.ProratedType
        '        'orderStageRow.OrderType
        '        orderStageRow.Remarks = row("コメント")
        '        'orderStageRow.InfoType
        '        orderStageRow.SelfFcstFlag = row("ASTI追加内示フラグ")
        '        orderStageRow.SelfFcstDeleteFlag = row("ASTI追加内示削除フラグ")

        '        'orderStageRow.DemandStatus = 内示('F') 内示以外('O')
        '        'orderStageRow.ShipProcessType = / 内示('O') 確定('E') 以外('K')
        '        'orderStageRow.TotalShipQty = / 内示(なし) 以外(0)
        '        orderStageRow.PreDailyOrderQty = orderStageRow.DemandQty '3.需要数
        '        orderStageRow.PreDailyDeliveryDate = orderStageRow.DueDate '2.日付

        '        orderStageRow.Status = "IMPORTED" ' 固定値
        '        orderStageRow.ActiveFlag = "Y" '固定値
        '        orderStageRow.CreatedPgId = "OrderImport(Execute)" ' 固定値
        '        orderStageRow.UpdatedAt = stardedAt
        '        orderStageRow.UpdatedUserId = userID
        '        orderStageRow.UpdatedPgId = "OrderImport(Execute)" ' 固定値

        '        ordersStage.Add(orderStageRow)
        '    Next

        '    If (rt = "") Then
        '        ' OrderStage 追加
        '        rt = InsertRange(conn, tran, OrdersTable.Orders, ordersStage)
        '    End If

        '    If (errors <> "") Then
        '        rt = errors & rt
        '    End If

        '    Return rt
        'End Function

        '''' <summary>
        '''' ファイル名（パス）からYamaha robotex 内示ファイルの種類を判定します
        '''' </summary>
        '''' <param name="filename"></param>
        '''' <returns></returns>
        'Private Function YamahaRobotexFileCheck(filename As String) As YamahaRobotexType

        '    If String.IsNullOrEmpty(filename) OrElse Not File.Exists(filename) Then
        '        Return YamahaRobotexType.Unknown
        '    End If

        '    Try
        '        ' 先頭行のみを読み込み
        '        Dim firstLine As String = ""
        '        Using reader As New StreamReader(filename, Encoding.GetEncoding("Shift_JIS"))
        '            firstLine = reader.ReadLine()
        '        End Using

        '        If String.IsNullOrEmpty(firstLine) Then
        '            Return YamahaRobotexType.Unknown
        '        End If

        '        ' 判定処理（1番目は可変のため前方一致で判定）
        '        If firstLine.StartsWith("""部品番号"",""部品名称"",,") Then
        '            Return YamahaRobotexType.UnofficialNotice
        '        ElseIf firstLine.StartsWith("""部品番号"",""部品名称"",""納入指示日""") Then
        '            Return YamahaRobotexType.Confirmed
        '        ElseIf firstLine.StartsWith("""取引先コード"",""客先発注No""") Then
        '            Return YamahaRobotexType.ASTIInternalNotification
        '        End If

        '    Catch ex As Exception
        '        ' エラーハンドリング（必要に応じてログ出力など）
        '        Return YamahaRobotexType.Unknown
        '    End Try

        '    Return YamahaRobotexType.Unknown

        'End Function
        Public Function UpdateOrderStageStatus(conn As OracleConnection, tran As OracleTransaction, ByVal updateDate As Date, ByVal userId As String, ByVal prgId As String) As String
            '' 1. 接続文字列の設定（環境に合わせて変更してください）
            'Dim connectionString As String = "User Id=your_user;Password=your_password;Data Source=your_datasource;"
            Dim rt As String = ""

            Dim sql As String = "UPDATE Orders_Stage " &
                    "SET status = 'EXPORTED', " &
                    "    UPDATED_AT      = :p_updatedate, " &
                    "    UPDATED_USER_ID = :p_userid, " &
                    "    UPDATED_PG_ID   = :p_prgid " &
                    "WHERE status = 'DUE_SET'"

            ' 3. データベース接続と実行
            'Using conn As New OracleConnection(connectionString)
            Using cmd As New OracleCommand(sql, conn)

                ' Oracleはデフォルトでパラメータを「追加順（位置）」で紐付けるため、
                ' 名前で確実に紐付けるようにこの設定を True にします（推奨）
                cmd.BindByName = True

                ' 4. 外部から渡された変数をパラメータとしてセット
                cmd.Parameters.Add(New OracleParameter("p_updatedate", OracleDbType.Date)).Value = updateDate
                cmd.Parameters.Add(New OracleParameter("p_userid", OracleDbType.Varchar2, 45)).Value = userId
                cmd.Parameters.Add(New OracleParameter("p_prgid", OracleDbType.Varchar2, 45)).Value = prgId

                Try
                    ' 接続を開いて実行
                    'conn.Open()
                    Dim rowsAffected As Integer = cmd.ExecuteNonQuery()

                    Console.WriteLine($"{rowsAffected} 件のレコードを更新しました。")

                Catch ex As OracleException
                    ' エラーハンドリング
                    'Console.WriteLine($"Oracleエラーが発生しました: {ex.Message}")
                    rt = $"Oracleエラーが発生しました: {ex.Message}"
                    'Throw
                Catch ex As Exception
                    'Console.WriteLine($"エラーが発生しました: {ex.Message}")
                    rt = $"エラーが発生しました: {ex.Message}"
                    'Throw
                End Try
            End Using
            'End Using
            Return rt
        End Function

        ''' <summary>
        ''' 受注ファイル出力 過去日チェック をSQL で実行する場合
        ''' </summary>
        ''' <param name="conn"></param>
        ''' <param name="tran"></param>
        ''' <param name="updatedAt"></param>
        ''' <param name="loginUserId"></param>
        ''' <returns></returns>
        Public Function UpdateProdPlanStage(conn As OracleConnection, tran As OracleTransaction, ByVal updatedAt As DateTime, ByVal loginUserId As String) As String

            Dim rt = ""
            ' 1. 実行するSQL文の定義
            Dim sql As String = "UPDATE PROD_PLAN_STAGE " &
                                "SET ACTIVE_FLAG = 'N', " &
                                "    UPDATED_AT = :updatedAt, " &
                                "    UPDATED_USER_ID = :loginUserId, " &
                                "    UPDATED_PG_ID = 'OrderExport' " &
                                "WHERE SHIP_SCHEDULED_DATE < ORDER_DATE " &
                                "  AND STATUS = 'POST_PLAN_DUE_SET' " &
                                "  AND ACTIVE_FLAG = 'Y'"

            ' 2. 接続とコマンドの生成（Using句で確実にリソースを解放）
            'Using conn As New OracleConnection(connectionString)
            Using cmd As New OracleCommand(sql, conn)

                ' ODP.NETではデフォルトでパラメータが位置順（名前ではなく）でバインドされるため、
                ' 名前で一致させる設定を True にしておくと安全です。
                cmd.BindByName = True

                ' 3. 外部からの変数をパラメータとして追加
                ' OracleDbType.Date や OracleDbType.Varchar2 を明示的に指定します
                cmd.Parameters.Add(New OracleParameter("updatedAt", OracleDbType.Date)).Value = updatedAt
                cmd.Parameters.Add(New OracleParameter("loginUserId", OracleDbType.Varchar2, 9)).Value = loginUserId

                Try
                    ' 4. データベース接続の開始とSQLの実行
                    'conn.Open()
                    Dim rowsAffected As Integer = cmd.ExecuteNonQuery()

                    Console.WriteLine($"{rowsAffected} 件のレコードを更新しました。")

                Catch ex As OracleException
                    ' エラーハンドリング
                    rt = ($"Oracle エラーが発生しました: {ex.Message}")
                    Throw
                Catch ex As Exception
                    rt = ($"予期せぬエラーが発生しました: {ex.Message}")
                    Throw
                End Try
            End Using
            'End Using
            Return rt
        End Function

        ''' <summary>
        ''' 消込済データ件数取得処理    処理中の一時取込ファイルIDのACTIVE_FLAG='N' で'RECONCILED'消込済データの件数を取得する
        ''' </summary>
        ''' <param name="tran">実行中のトランザクション</param>
        ''' <param name="impFileStageId">処理中の一時取込ファイルID</param>
        Public Function GetReconciledCount(ByVal tran As OracleTransaction, ByVal ImpFileStageId As Long) As Integer

            Dim ReconciledCount As Integer = 0

            Const sql As String =
                        " SELECT count(*) as cnt " &
                        "  FROM orders_stage " &
                        "  WHERE 1=1 " &
                        "  AND imp_file_stage_id = :p_imp_file_stage_id " &
                        "  AND status = 'RECONCILED' " &
                        "  AND active_flag = 'N' "

            Using cmd As New OracleCommand(sql, tran.Connection)
                cmd.Transaction = tran
                cmd.BindByName = True
                cmd.CommandType = CommandType.Text

                cmd.Parameters.Clear()
                cmd.Parameters.Add(":p_imp_file_stage_id", OracleDbType.Int64).Value = ImpFileStageId

                ReconciledCount = Convert.ToInt32(cmd.ExecuteScalar())

            End Using

            Return ReconciledCount

        End Function
        ''' <summary>
        ''' 指定の CustomerSettingId の Orders テーブルの件数を取得する
        ''' </summary>
        ''' <param name="connectionString"></param>
        ''' <param name="customerSettingIDList"></param>
        ''' <returns></returns>
        Public Function GetOrdersStageCountByCustomerSettingIds(ByVal connectionString As String, ByVal customerSettingIDList As List(Of Long)) As Long

            ' リストが空なら0を返す
            If customerSettingIDList Is Nothing OrElse customerSettingIDList.Count = 0 Then
                Return 0
            End If

            Using conn As New OracleConnection(connectionString)
                Using cmd As New OracleCommand()
                    cmd.Connection = conn
                    cmd.BindByName = True

                    Dim paramNames As New List(Of String)

                    ' リストの要素数分だけバインド変数を追加
                    For i As Integer = 0 To customerSettingIDList.Count - 1
                        Dim paramName As String = $"p{i}"
                        paramNames.Add($":{paramName}")
                        cmd.Parameters.Add(paramName, OracleDbType.Int64).Value = customerSettingIDList(i)
                    Next

                    ' SQL組み立て（例: SELECT COUNT(*) FROM Orders WHERE Customer_setting_id IN (:p0, :p1)）
                    cmd.CommandText = $"SELECT COUNT(*) FROM Orders_stage WHERE Customer_setting_id IN ({String.Join(", ", paramNames)})"

                    conn.Open()
                    Return Convert.ToInt64(cmd.ExecuteScalar())
                End Using
            End Using

        End Function

    End Class

    ''' <summary>
    ''' ORDERS 受け渡し用の行DTO（Repository向け）
    ''' </summary>
    Public Class OrdersStageRow

        Public Property OrderId As Long?                        ' ORDER_ID NUMBER(10,0)
        'Public Property ProdPlanId As Long?                        ' ORDER_ID NUMBER(10,0)

        ' ====== 行・元フアイル情報 (アラー表示・引当準備用) ======
        Public Property RowNo As Integer?                       ' 元フアイルの行番号 (未特定時はNothing)
        Public Property FileName As String                      ' 取込元フアイル名

        ' ====== 取引先・品目等 ======
        Public Property CustomerSettingId As Long               ' CUSTOMER_SETTING_ID NUMBER(10,0)
        'Public Property CustomerSettingId As String             ' CUSTOMER_SETTING_ID VARCHAR2(25)
        Public Property CustomerCode As String                  ' CUSTOMER_CODE VARCHAR2(25) 
        Public Property BillingTo As String                     ' BILLING_TO VARCHAR2(25)
        Public Property CustomerOrderNo As String               ' CUSTOMER_ORDER_NO CHAR(40)
        Public Property DemandStatus As String                  ' DEMAND_STATUS CHAR(1)
        Public Property ShipTo As String                        ' SHIP_TO VARCHAR2(25)
        Public Property CustomerItemNo As String                ' CUSTOMER_ITEM_NO VARCHAR2(45)
        Public Property ItemNo As String                        ' ITEM_NO VARCHAR2(45)
        Public Property DemandUnit As String                    ' DEMAND_UNIT CHAR(4)
        Public Property CurrencyCode As String                  ' CURRENCY_CODE CHAR(3)
        Public Property ShipStockLocation As String             ' SHIP_STOCK_LOCATION VARCHAR2(25)
        Public Property CompanyId As String                     ' COMPANY_ID VARCHAR2(25)
        Public Property ProductCode As String                   ' PRODUCT_CODE VARCHAR2(45)
        Public Property BillingStandard As String               ' BILLING_STANDARD VARCHAR2(3)
        Public Property ShipProcessType As String               ' SHIP_PROCESS_TYPE CHAR(1)
        Public Property DeliveryInstrFlag As String             ' DELIVERY_INSTR_FLAG CHAR(1)
        Public Property OrderNo As String                       ' ORDER_NO VARCHAR2(45)
        Public Property Remarks As String                       ' REMARKS VARCHAR2(45)
        Public Property DeliveryCode As String                  ' DELIVERY_CODE VARCHAR2(25)

        Public Property TransportMethod As String               ' TRANSPORT_METHOD VARCHAR2(3)
        Public Property CustomerOrderLineNo As String = "0"     ' CUSTOMER_ORDER_LINE_NO VARCHAR2(2)
        Public Property CustomerInfoType As String              ' CUSTOMER_INFO_TYPE VARCHAR2(50)
        Public Property InfoType As String                      ' INFO_TYPE CHAR(1)
        Public Property SelfFcstFlag As String                  ' SELF_FCST_FLAG CHAR(1)
        Public Property SelfFcstDeleteFlag As String            ' SELF_FCST_DELETE_FLAG CHAR(1)
        Public Property ImpRunId As Long?                      ' IMP_RUN_ID NUMBER (10,0)
        Public Property Status As String                        ' STATUS VARCHAR2(20)
        Public Property ActiveFlag As String                    ' ACTIVE_FLAG CHAR(1)
#If CalenderType Then
        Public Property CalenderType As String                  ' CALENDER_TYPE VARCHAR2(9)
#End If
        ' ====== 数値系 ======
        Public Property DemandQty As Long?                      ' DEMAND_QTY NUMBER(10,0)
        Public Property TotalShipQty As Decimal?                ' TOTAL_SHIP_QTY NUMBER(18,6)
        Public Property PreDailyOrderQty As Decimal?            ' PRE_DAILY_ORDER_QTY NUMBER(18,6)
        Public Property ImpFileStageId As Long?                      ' IMP_FILE_STAGE_ID NUMBER(10,0)
        Public Property ImpFileId As Long?                      ' IMP_FILE_ID NUMBER(10,0)
        Public Property OrderType As Int16?                     ' ORDER_TYPE NUMBER(1,0)
        Public Property ProratedType As Int16?                  ' PRORATED_TYPE NUMBER(1,0)
        Public Property ReconcileType As Int16?                 ' RECONCILE_TYPE NUMBER(1,0)
        ' Pharse2
        Public Property StraOrderQty As Decimal?                ' STRA_ORDER_QTY NUMBER(18, 6)
        Public Property StraShipQty As Decimal?                 ' STRA_SHIP_QTY NUMBER(18, 6)
        Public Property StraOrderBacklog As Decimal?            ' STRA_ORDER_BACKLOG NUMBER(18, 6)

        ' ====== 日付系 ======
        Public Property OrderDate As Date?                      ' ORDER_DATE DATE
        Public Property DueDate As Date?                        ' DUE_DATE DATE
        Public Property ShipScheduledDate As Date?              ' SHIP_SCHEDULED_DATE DATE
        Public Property ShipDate As Date?                       ' SHIP_DATE DATE
        Public Property ShipPlanDate As Date?                   ' SHIP_PLAN_DATE DATE
        Public Property PreDailyDeliveryDate As Date?           ' PRE_DAILY_DELIVERY_DATE DATE
#If CalenderType Then
        Public Property ExpiryDate As Date?                     ' EXPIRY_DATE DATE
        Public Property EffectiveDate As Date?                  ' EFFECTIVE_DATE
#End If
        ' 監査系
        Public Property CreatedAt As DateTime                   ' CREATED_AT
        Public Property CreatedUserId As String                 ' CREATED_USER_ID
        Public Property CreatedPgId As String                   ' CREATED_PG_ID
        Public Property UpdatedAt As DateTime                   ' UPDATED_AT
        Public Property UpdatedUserId As String                 ' UPDATED_USER_ID
        Public Property UpdatedPgId As String                   ' UPDATED_PG_ID

        ' Stage
        ' ====== 主キー／識別系 ======
        Public Property StageId As Long?                        ' STAGE_ID
        Public Property ImpFilesStageId As Long?                ' IMP_FILE_STAGE_ID

        'Pharse2 Suzuki
        Public Property DeliveryTime As Decimal?                '納入時間        NUMBER      18,6
        Public Property ContainerCapacity As Decimal?           '容器収容数      NUMBER      18,6
        Public Property InitialFlag As String                   '初品区分        VARCHAR2    45
        Public Property TargetReferenceDateType As String       '対象基準日区分  VARCHAR2    1 CHAR
        Public Property TargetReferenceDate As String           '対象基準日      VARCHAR2    8 CHAR
        Public Property InfoTypeCode As String                  '情報区分コード  VARCHAR2    4 CHAR

        ' Phase2 2026/08/17 追加
        Public Property OrderTime As Decimal?                   '受注時刻		NUMBER		18,6
        Public Property SalesUnitPrice As Decimal?              '売上単価		NUMBER		18,6
        Public Property UsageLocation As String                 '使用先			VARCHAR2	45 CHAR
        Public Property ProductionCategory As String            '生産区分		VARCHAR2	45 CHAR
        Public Property ContainerNo As String                   '容器番号		VARCHAR2	45 CHAR
        Public Property OrderReason As String                   '発注理由		VARCHAR2	45 CHAR
        Public Property CustomerLotNo As String                 '得意先 ﾛｯﾄNO	VARCHAR2	45 CHAR

        Public Property DeliveryType As String                  '納入指示区分		VARCHAR2	5 Char
        Public Property ProductionMonthType As String           '生産月度区分		VARCHAR2	1 Char

        Sub New()

        End Sub
        ''' <summary>
        ''' Copy constructor OrdersStageRow -> OrdersStageRow
        ''' </summary>
        ''' <param name="org"></param>
        Sub New(ByVal org As OrdersStageRow)
            OrderId = org.OrderId
            CustomerSettingId = org.CustomerSettingId
            CustomerCode = org.CustomerCode
            BillingTo = org.BillingTo
            CustomerOrderNo = org.CustomerOrderNo
            DemandStatus = org.DemandStatus
            ShipTo = org.ShipTo
            CustomerItemNo = org.CustomerItemNo
            ItemNo = org.ItemNo
            DemandUnit = org.DemandUnit
            CurrencyCode = org.CurrencyCode
            ShipStockLocation = org.ShipStockLocation
            CompanyId = org.CompanyId
            ProductCode = org.ProductCode
            BillingStandard = org.BillingStandard
            ShipProcessType = org.ShipProcessType
            DeliveryInstrFlag = org.DeliveryInstrFlag
            OrderNo = org.OrderNo
            Remarks = org.Remarks
            DeliveryCode = org.DeliveryCode
            TransportMethod = org.TransportMethod
            CustomerOrderLineNo = org.CustomerOrderLineNo
            If (CustomerOrderLineNo Is Nothing) Then
                CustomerOrderLineNo = "0"
            End If
            CustomerInfoType = org.CustomerInfoType
            InfoType = org.InfoType
            SelfFcstFlag = org.SelfFcstFlag
            SelfFcstDeleteFlag = org.SelfFcstDeleteFlag
            ImpRunId = org.ImpRunId
            Status = org.Status
            ActiveFlag = org.ActiveFlag
            DemandQty = org.DemandQty
            TotalShipQty = org.TotalShipQty
            PreDailyOrderQty = org.PreDailyOrderQty
            ImpFileId = org.ImpFileId
            OrderType = org.OrderType
            ProratedType = org.ProratedType
            ReconcileType = org.ReconcileType
            'Pharse2
            StraOrderQty = org.StraOrderQty
            StraShipQty = org.StraShipQty
            StraOrderBacklog = org.StraOrderBacklog
            'Pharse2
            OrderDate = org.OrderDate
            DueDate = org.DueDate
            ShipScheduledDate = org.ShipScheduledDate
            ShipDate = org.ShipDate
            ShipPlanDate = org.ShipPlanDate
            PreDailyDeliveryDate = org.PreDailyDeliveryDate
            CreatedAt = org.CreatedAt
            CreatedUserId = org.CreatedUserId
            CreatedPgId = org.CreatedPgId
            UpdatedAt = org.UpdatedAt
            UpdatedUserId = org.UpdatedUserId
            UpdatedPgId = org.UpdatedPgId
            StageId = org.StageId
            ImpFilesStageId = org.ImpFilesStageId

            'Pharse2 Suzuki
            DeliveryTime = org.DeliveryTime
            ContainerCapacity = org.ContainerCapacity
            InitialFlag = org.InitialFlag
            TargetReferenceDateType = org.TargetReferenceDateType
            TargetReferenceDate = org.TargetReferenceDate
            InfoTypeCode = org.InfoTypeCode

            DeliveryType = org.DeliveryType
            ProductionMonthType = org.ProductionMonthType

            ' Phase2 2026/08/17 追加
            OrderTime = org.OrderTime
            SalesUnitPrice = org.SalesUnitPrice
            UsageLocation = org.UsageLocation
            ProductionCategory = org.ProductionCategory
            ContainerNo = org.ContainerNo
            OrderReason = org.OrderReason
            CustomerLotNo = org.CustomerLotNo
            ' 2026/12/15 追加
#If CalenderType Then
            CalenderType = org.CalenderType
            ExpiryDate = org.ExpiryDate
            EffectiveDate = org.EffectiveDate
#End If
        End Sub
        ''' <summary>
        ''' Copy constructor OrdersRow -> OrdersStageRow
        ''' </summary>
        ''' <param name="org"></param>
        Sub New(ByVal org As OrdersRow)
            OrderId = org.OrderId
            CustomerSettingId = org.CustomerSettingId
            CustomerCode = org.CustomerCode
            BillingTo = org.BillingTo
            CustomerOrderNo = org.CustomerOrderNo
            DemandStatus = org.DemandStatus
            ShipTo = org.ShipTo
            CustomerItemNo = org.CustomerItemNo
            ItemNo = org.ItemNo
            DemandUnit = org.DemandUnit
            CurrencyCode = org.CurrencyCode
            ShipStockLocation = org.ShipStockLocation
            CompanyId = org.CompanyId
            ProductCode = org.ProductCode
            BillingStandard = org.BillingStandard
            ShipProcessType = org.ShipProcessType
            DeliveryInstrFlag = org.DeliveryInstrFlag
            OrderNo = org.OrderNo
            Remarks = org.Remarks
            DeliveryCode = org.DeliveryCode
            TransportMethod = org.TransportMethod
            CustomerOrderLineNo = org.CustomerOrderLineNo
            If (CustomerOrderLineNo Is Nothing) Then
                CustomerOrderLineNo = "0"
            End If
            CustomerInfoType = org.CustomerInfoType
            InfoType = org.InfoType
            SelfFcstFlag = org.SelfFcstFlag
            SelfFcstDeleteFlag = org.SelfFcstDeleteFlag
            ImpRunId = org.ImpRunId
            Status = org.Status
            ActiveFlag = org.ActiveFlag
            DemandQty = org.DemandQty
            TotalShipQty = org.TotalShipQty
            PreDailyOrderQty = org.PreDailyOrderQty
            ImpFileId = org.ImpFileId
            OrderType = org.OrderType
            ProratedType = org.ProratedType
            ReconcileType = org.ReconcileType
            'Pharse2
            StraOrderQty = org.StraOrderQty
            StraShipQty = org.StraShipQty
            StraOrderBacklog = org.StraOrderBacklog
            'Pharse2
            OrderDate = org.OrderDate
            DueDate = org.DueDate
            ShipScheduledDate = org.ShipScheduledDate
            ShipDate = org.ShipDate
            ShipPlanDate = org.ShipPlanDate
            PreDailyDeliveryDate = org.PreDailyDeliveryDate
            CreatedAt = org.CreatedAt
            CreatedUserId = org.CreatedUserId
            CreatedPgId = org.CreatedPgId
            UpdatedAt = org.UpdatedAt
            UpdatedUserId = org.UpdatedUserId
            UpdatedPgId = org.UpdatedPgId
            'Pharse2 Suzuki
            TargetReferenceDateType = org.TargetReferenceDateType
            TargetReferenceDate = org.TargetReferenceDate
            InfoTypeCode = org.InfoTypeCode

            DeliveryType = org.DeliveryType
            ProductionMonthType = org.ProductionMonthType

            ' Phase2 2026/08/17 追加
            OrderTime = org.OrderTime
            SalesUnitPrice = org.SalesUnitPrice
            UsageLocation = org.UsageLocation
            ProductionCategory = org.ProductionCategory
            ContainerNo = org.ContainerNo
            OrderReason = org.OrderReason
            CustomerLotNo = org.CustomerLotNo
            ' 2026/12/15 追加
#If CalenderType Then
            CalenderType = org.CalenderType
            ExpiryDate = org.ExpiryDate
            EffectiveDate = org.EffectiveDate
#End If
        End Sub

        ''' <summary>
        ''' OrderStageRow リストを OrdersRow リストに変換をする
        ''' </summary>
        ''' <param name="src"></param>
        ''' <returns></returns>
        Public Shared Function ToOrdersRow(src As List(Of OrdersStageRow)) As List(Of OrdersRow)

            Dim dst = New List(Of OrdersRow)
            For Each st In src

                dst.Add(ToOrdersRow(st))
            Next
            Return dst

        End Function

        ''' <summary>
        ''' OrderStageRow を OrdersRow に変換をする
        ''' </summary>
        ''' <param name="src"></param>
        ''' <returns></returns>
        Public Shared Function ToOrdersRow(src As OrdersStageRow) As OrdersRow
            Dim dst = New OrdersRow
            dst.OrderId = src.OrderId
            dst.CustomerSettingId = src.CustomerSettingId
            dst.CustomerCode = src.CustomerCode
            dst.BillingTo = src.BillingTo
            dst.CustomerOrderNo = src.CustomerOrderNo
            dst.DemandStatus = src.DemandStatus
            dst.ShipTo = src.ShipTo
            dst.CustomerItemNo = src.CustomerItemNo
            dst.ItemNo = src.ItemNo
            dst.DemandUnit = src.DemandUnit
            dst.CurrencyCode = src.CurrencyCode
            dst.ShipStockLocation = src.ShipStockLocation
            dst.CompanyId = src.CompanyId
            dst.ProductCode = src.ProductCode
            dst.BillingStandard = src.BillingStandard
            dst.ShipProcessType = src.ShipProcessType
            dst.DeliveryInstrFlag = src.DeliveryInstrFlag
            dst.OrderNo = src.OrderNo
            dst.Remarks = src.Remarks
            dst.DeliveryCode = src.DeliveryCode
            'dst.UsageLocation = src.UsageLocation
            'dst.ProductionCategory = src.ProductionCategory
            'dst.Char2 = src.Char2
            'dst.ContainerNo = src.ContainerNo
            'dst.Char3 = src.Char3
            'dst.Char4 = src.Char4
            'dst.Char4_2 = src.Char4_2
            'dst.Char5 = src.Char5
            'dst.Char5_2 = src.Char5_2
            'dst.Char6 = src.Char6
            'dst.OrderReason = src.OrderReason
            'dst.CustomerLotNo = src.CustomerLotNo
            'dst.InitialFlag = src.InitialFlag 
            'dst.Char50 = src.Char50
            dst.TransportMethod = src.TransportMethod
            dst.CustomerOrderLineNo = src.CustomerOrderLineNo
            If (dst.CustomerOrderLineNo Is Nothing) Then
                dst.CustomerOrderLineNo = "0"
            End If
            dst.CustomerInfoType = src.CustomerInfoType
            dst.InfoType = src.InfoType
            dst.SelfFcstFlag = src.SelfFcstFlag
            dst.SelfFcstDeleteFlag = src.SelfFcstDeleteFlag
            dst.ImpRunId = src.ImpRunId
            dst.Status = src.Status
            dst.ActiveFlag = src.ActiveFlag
            dst.DemandQty = src.DemandQty
            dst.TotalShipQty = src.TotalShipQty
            'dst.ContainerCapacity = src.ContainerCapacity
            'dst.OrderTime = src.OrderTime
            'dst.SalesUnitPrice = src.SalesUnitPrice
            'dst.DeliveryTime = src.DeliveryTime
            dst.PreDailyOrderQty = src.PreDailyOrderQty
            dst.ImpFileId = src.ImpFileId
            dst.OrderType = src.OrderType
            dst.ProratedType = src.ProratedType
            dst.ReconcileType = src.ReconcileType
            'Pharse2
            dst.StraOrderQty = src.StraOrderQty
            dst.StraShipQty = src.StraShipQty
            dst.StraOrderBacklog = src.StraOrderBacklog
            'Pharse2
            dst.OrderDate = src.OrderDate
            dst.DueDate = src.DueDate
            dst.ShipScheduledDate = src.ShipScheduledDate
            dst.ShipDate = src.ShipDate
            dst.ShipPlanDate = src.ShipPlanDate
            dst.PreDailyDeliveryDate = src.PreDailyDeliveryDate
            dst.CreatedAt = src.CreatedAt
            dst.CreatedUserId = src.CreatedUserId
            dst.CreatedPgId = src.CreatedPgId
            dst.UpdatedAt = src.UpdatedAt
            dst.UpdatedUserId = src.UpdatedUserId
            dst.UpdatedPgId = src.UpdatedPgId
            'Pharse2 Suzuki
            dst.TargetReferenceDateType = src.TargetReferenceDateType
            dst.TargetReferenceDate = src.TargetReferenceDate
            dst.InfoTypeCode = src.InfoTypeCode
            ' Phase2 2026/08/17 追加
            dst.OrderTime = src.OrderTime
            dst.SalesUnitPrice = src.SalesUnitPrice
            dst.UsageLocation = src.UsageLocation
            dst.ProductionCategory = src.ProductionCategory
            dst.ContainerNo = src.ContainerNo
            dst.OrderReason = src.OrderReason
            dst.CustomerLotNo = src.CustomerLotNo

            dst.DeliveryType = src.DeliveryType
            dst.ProductionMonthType = src.ProductionMonthType
            ' 2026/12/15 追加
#If CalenderType Then
            dst.CalenderType = src.CalenderType
            dst.ExpiryDate = src.ExpiryDate
            dst.EffectiveDate = src.EffectiveDate
#End If
            Return dst
        End Function

    End Class

    ''' <summary>
    ''' 製品マスタのキャッシュ用データクラス
    ''' </summary>
    Public Class ProductCacheData
        Public Property ProductCode As String
        Public Property CustomerItemNo As String
    End Class

End Namespace
