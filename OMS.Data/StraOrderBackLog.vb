
Imports System.Configuration
Imports System.Data
Imports System.Data.Odbc
Imports System.Globalization
Imports System.IO
Imports System.Runtime.InteropServices
Imports System.Runtime.Remoting.Metadata.W3cXsd2001
Imports System.Text
Imports System.Threading
Imports DocumentFormat.OpenXml.Drawing.Diagrams
Imports DocumentFormat.OpenXml.Spreadsheet
Imports Microsoft.VisualBasic.ApplicationServices
Imports OMS.Common
Imports Oracle.ManagedDataAccess.Client
' <summary>
' 受注残 関連
' </summary>
Namespace OMS.Data
    Public Class StraOrderBackLog

#Region "フィールド・コンストラクタ"
        Private ReadOnly _connectionString As String

        Public Sub New(connectionString As String)
            _connectionString = connectionString
        End Sub
#End Region

        ''' <summary>
        ''' UPDATE(受注残更新)
        ''' </summary>
        ''' <returns></returns>
        Public Function UpdateOrderBack(ud As Date, uid As String, pid As String) As String

            Dim sb As New StringBuilder()
            Dim errors = ""
#If True Then
            sb.AppendLine("MERGE INTO ORDERS ODR ")
            sb.AppendLine("USING  ")
            sb.AppendLine("(SELECT ")
            sb.AppendLine("    FCUSREQQTY, ")
            sb.AppendLine("    FSHPQTY, ")
            sb.AppendLine("    FODRREMQTY, ")
            sb.AppendLine("    FCUSTCD, ")
            sb.AppendLine("    FCUSTODRNO, ")
            sb.AppendLine("    FCUSTLINE, ")
            sb.AppendLine("    FUSRDTE3, ")
            sb.AppendLine("    FITEMNO ")
            sb.AppendLine(" FROM ")
            sb.AppendLine("    A_S_ODRREMQTY ")
            sb.AppendLine(" WHERE  ")
            sb.AppendLine("    FIMPPATN = 1 ")
            sb.AppendLine(") ASO ")
            sb.AppendLine("ON( ")
            sb.AppendLine("    ODR.ACTIVE_FLAG = 'Y'                      AND ")
            sb.AppendLine("    ODR.ORDER_TYPE  = 3                        AND ")
            sb.AppendLine("    ODR.STATUS = 'EXPORTED'                    AND ")
            sb.AppendLine("    ODR.CUSTOMER_CODE = ASO.FCUSTCD            AND ")
            sb.AppendLine("    ODR.CUSTOMER_ORDER_NO = ASO.FCUSTODRNO     AND ")
            sb.AppendLine("    ODR.CUSTOMER_ORDER_LINE_NO = ASO.FCUSTLINE AND ")
            sb.AppendLine("    ODR.PRE_DAILY_DELIVERY_DATE = ASO.FUSRDTE3 AND ")
            sb.AppendLine("    ODR.ITEM_NO = ASO.FITEMNO ")
            sb.AppendLine(") ")
            sb.AppendLine("WHEN MATCHED THEN  ")
            sb.AppendLine("UPDATE SET ")
            sb.AppendLine("    ODR.STRA_ORDER_QTY = ASO.FCUSREQQTY, ")
            sb.AppendLine("    ODR.STRA_SHIP_QTY = ASO.FSHPQTY, ")
            sb.AppendLine("    ODR.STRA_ORDER_BACKLOG = ASO.FODRREMQTY, ")
            sb.AppendLine("    ODR.UPDATED_AT = :p_ud, ")
            sb.AppendLine("    ODR.UPDATED_USER_ID = :p_uid, ")
            sb.AppendLine("    ODR.UPDATED_PG_ID = :p_pid ")
            'sb.AppendLine($"    ODR.UPDATED_AT = '{ud}', ")
            'sb.AppendLine($"    ODR.UPDATED_USER_ID = '{uid}', ")
            'sb.AppendLine($"    ODR.UPDATED_PG_ID = '{pid}' ")
#Else
            ' DEBUG 用 (更新なし)
            sb.AppendLine("SELECT  ")
            sb.AppendLine("    -- 結合キーの確認 ")
            sb.AppendLine("    ODR.CUSTOMER_CODE, ")
            sb.AppendLine("    ODR.CUSTOMER_ORDER_NO, ")
            sb.AppendLine("    ODR.CUSTOMER_ORDER_LINE_NO, ")
            sb.AppendLine("    ODR.PRE_DAILY_DELIVERY_DATE, ")
            sb.AppendLine("    ODR.ITEM_NO, ")
            sb.AppendLine("     ")
            sb.AppendLine("    -- 現在の ORDERS テーブル側の値（必要に応じて確認したいカラムを追加してください） ")
            sb.AppendLine("    ODR.ACTIVE_FLAG, ")
            sb.AppendLine("    ODR.ORDER_TYPE, ")
            sb.AppendLine("    ODR.STATUS, ")
            sb.AppendLine("     ")
            sb.AppendLine("    -- 更新元（A_S_ODRREMQTY）側の値 ")
            sb.AppendLine("    ASO.FCUSREQQTY AS NEW_FCUSREQQTY, ")
            sb.AppendLine("    ASO.FSHPQTY    AS NEW_FSHPQTY, ")
            sb.AppendLine("    ASO.FODRREMQTY AS NEW_FODRREMQTY ")
            sb.AppendLine("FROM  ")
            sb.AppendLine("    ORDERS ODR ")
            sb.AppendLine("INNER JOIN ( ")
            sb.AppendLine("    SELECT  ")
            sb.AppendLine("        FCUSREQQTY, FSHPQTY, FODRREMQTY,  ")
            sb.AppendLine("        FCUSTCD, FCUSTODRNO, FCUSTLINE, FUSRDTE3, FITEMNO  ")
            sb.AppendLine("    FROM  ")
            sb.AppendLine("        A_S_ODRREMQTY  ")
            sb.AppendLine("    WHERE  ")
            sb.AppendLine("        FIMPPATN = 1  ")
            sb.AppendLine(") ASO  ")
            sb.AppendLine("ON ( ")
            sb.AppendLine("    ODR.ACTIVE_FLAG = 'Y'  ")
            sb.AppendLine("    AND ODR.ORDER_TYPE = 3  ")
            sb.AppendLine("    AND ODR.STATUS = 'EXPORTED'  ")
            sb.AppendLine("    AND ODR.CUSTOMER_CODE = ASO.FCUSTCD  ")
            sb.AppendLine("    AND ODR.CUSTOMER_ORDER_NO = ASO.FCUSTODRNO  ")
            sb.AppendLine("    AND ODR.CUSTOMER_ORDER_LINE_NO = ASO.FCUSTLINE  ")
            sb.AppendLine("    AND ODR.PRE_DAILY_DELIVERY_DATE = ASO.FUSRDTE3  ")
            sb.AppendLine("    AND ODR.ITEM_NO = ASO.FITEMNO  ")
            sb.AppendLine(") ")
#End If
            Try
                Using conn As New OracleConnection(_connectionString)
                    Using cmd As New OracleCommand(sb.ToString(), conn)
                        cmd.BindByName = True                                           ' 名前でバインドする設定（必須）
                        cmd.Parameters.Add(":p_ud", OracleDbType.Date).Value = ud       ' ※TIMESTAMP型なら OracleDbType.TimeStamp
                        cmd.Parameters.Add(":p_uid", OracleDbType.Varchar2).Value = uid
                        cmd.Parameters.Add(":p_pid", OracleDbType.Varchar2).Value = pid
                        conn.Open()
                        Using tran As OracleTransaction = conn.BeginTransaction()
                            Dim cnt = cmd.ExecuteNonQuery()
                            tran.Commit()
                        End Using
                        conn.Close()
                    End Using
                End Using

            Catch ex As Exception
                errors = ex.Message
            End Try

            Return errors

        End Function

        ''' <summary>
        ''' UPDATE(受注残更新)
        ''' </summary>
        ''' <returns></returns>
        Public Function UpdateOrderBackZero(ud As Date, uid As String, pid As String) As String

            Dim sb As New StringBuilder()
            Dim errors = ""
#If True Then
            sb.AppendLine("UPDATE ORDERS ODR ")
            sb.AppendLine("SET ODR.STRA_ORDER_BACKLOG = 0, ")
            sb.AppendLine("    ODR.STATUS = 'SHIPPED', ")

            sb.AppendLine("    ODR.UPDATED_AT = :p_ud, ")
            sb.AppendLine("    ODR.UPDATED_USER_ID = :p_uid, ")
            sb.AppendLine("    ODR.UPDATED_PG_ID = :p_pid ")
            'sb.AppendLine($"    ODR.UPDATED_AT = '{ud}' , ")
            'sb.AppendLine($"    ODR.UPDATED_USER_ID = '{uid}' , ")
            'sb.AppendLine($"    ODR.UPDATED_PG_ID = '{pid}' ")
            sb.AppendLine("WHERE ODR.ACTIVE_FLAG = 'Y' ")
            sb.AppendLine("AND  ODR.ORDER_TYPE = 3 ")
            sb.AppendLine("AND  ODR.STATUS = 'EXPORTED' ")
            sb.AppendLine("AND NOT EXISTS ( ")
            sb.AppendLine("    SELECT 1 FROM A_S_ODRREMQTY ASO ")
            sb.AppendLine("    WHERE ASO.FIMPPATN = 1 ")
            sb.AppendLine("      AND ASO.FCUSTCD = ODR.CUSTOMER_CODE ")
            sb.AppendLine("      AND ASO.FCUSTODRNO = ODR.CUSTOMER_ORDER_NO ")
            sb.AppendLine("      AND ASO.FCUSTLINE = ODR.CUSTOMER_ORDER_LINE_NO ")
            sb.AppendLine("      AND ASO.FUSRDTE3 = ODR.PRE_DAILY_DELIVERY_DATE ")
            sb.AppendLine("      AND ASO.FITEMNO = ODR.ITEM_NO	")
            sb.AppendLine("    ) ")
#Else
            ' DEBUG 用 (更新なし)
            sb.AppendLine("SELECT ")
            sb.AppendLine("    -- 対象レコードのキー情報")
            sb.AppendLine("    ODR.CUSTOMER_CODE, ")
            sb.AppendLine("    ODR.CUSTOMER_ORDER_NO, ")
            sb.AppendLine("    ODR.CUSTOMER_ORDER_LINE_NO, ")
            sb.AppendLine("    ODR.PRE_DAILY_DELIVERY_DATE, ")
            sb.AppendLine("    ODR.ITEM_NO, ")
            sb.AppendLine("     ")
            sb.AppendLine("    -- 抽出条件のカラム確認 ")
            sb.AppendLine("    ODR.ACTIVE_FLAG, ")
            sb.AppendLine("    ODR.ORDER_TYPE, ")
            sb.AppendLine("    ODR.STATUS, ")
            sb.AppendLine("     ")
            sb.AppendLine("    -- 更新される予定のカラム（現在の値） ")
            sb.AppendLine("    ODR.STRA_ORDER_BACKLOG AS CURRENT_STRA_ORDER_BACKLOG, ")
            sb.AppendLine("    ODR.UPDATED_AT         AS CURRENT_UPDATED_AT ")
            sb.AppendLine("FROM  ")
            sb.AppendLine("    ORDERS ODR ")
            sb.AppendLine("WHERE  ")
            sb.AppendLine("    ODR.ACTIVE_FLAG = 'Y'  ")
            sb.AppendLine("    AND ODR.ORDER_TYPE = 3  ")
            sb.AppendLine("    AND ODR.STATUS = 'EXPORTED'  ")
            sb.AppendLine("    AND NOT EXISTS (  ")
            sb.AppendLine("        SELECT 1  ")
            sb.AppendLine("        FROM A_S_ODRREMQTY ASO  ")
            sb.AppendLine("        WHERE ASO.FIMPPATN = 1  ")
            sb.AppendLine("          AND ASO.FCUSTCD = ODR.CUSTOMER_CODE  ")
            sb.AppendLine("          AND ASO.FCUSTODRNO = ODR.CUSTOMER_ORDER_NO  ")
            sb.AppendLine("          AND ASO.FCUSTLINE = ODR.CUSTOMER_ORDER_LINE_NO  ")
            sb.AppendLine("          AND ASO.FUSRDTE3 = ODR.PRE_DAILY_DELIVERY_DATE  ")
            sb.AppendLine("          AND ASO.FITEMNO = ODR.ITEM_NO	 ")
            sb.AppendLine("    ) ")
#End If
            Try
                Using conn As New OracleConnection(_connectionString)
                    Using cmd As New OracleCommand(sb.ToString(), conn)
                        cmd.BindByName = True
                        cmd.Parameters.Add(":p_ud", OracleDbType.Date).Value = ud ' ※TIMESTAMP型なら OracleDbType.TimeStamp
                        cmd.Parameters.Add(":p_uid", OracleDbType.Varchar2).Value = uid
                        cmd.Parameters.Add(":p_pid", OracleDbType.Varchar2).Value = pid
                        conn.Open()
                        Using tran As OracleTransaction = conn.BeginTransaction()
                            Dim cnt = cmd.ExecuteNonQuery()
                            tran.Commit()
                        End Using
                        conn.Close()
                    End Using
                End Using

            Catch ex As Exception
                errors = ex.Message
            End Try

            Return errors
        End Function

        ' デバッグ用 確認コード
        ' DB 内容の ファイル保存
        Public Sub UpdateOrderBackToCsv(outputPath As String)
            Dim sql As String = "
            SELECT  
                -- 結合キーの確認 
                ODR.CUSTOMER_CODE, 
                ODR.CUSTOMER_ORDER_NO, 
                ODR.CUSTOMER_ORDER_LINE_NO, 
                ODR.PRE_DAILY_DELIVERY_DATE, 
                ODR.ITEM_NO, 
                 
                -- 現在の ORDERS テーブル側の値
                ODR.ACTIVE_FLAG, 
                ODR.ORDER_TYPE, 
                ODR.STATUS, 
                 
                -- 更新元（A_S_ODRREMQTY）側の値 
                ASO.FCUSREQQTY AS NEW_FCUSREQQTY, 
                ASO.FSHPQTY    AS NEW_FSHPQTY, 
                ASO.FODRREMQTY AS NEW_FODRREMQTY 
            FROM  
                ORDERS ODR 
            INNER JOIN ( 
                SELECT  
                    FCUSREQQTY, FSHPQTY, FODRREMQTY,  
                    FCUSTCD, FCUSTODRNO, FCUSTLINE, FUSRDTE3, FITEMNO  
                FROM  
                    A_S_ODRREMQTY  
                WHERE  
                    FIMPPATN = 1  
            ) ASO  
            ON ( 
                ODR.ACTIVE_FLAG = 'Y'  
                AND ODR.ORDER_TYPE = 3  
                AND ODR.STATUS = 'EXPORTED'  
                AND ODR.CUSTOMER_CODE = ASO.FCUSTCD  
                AND ODR.CUSTOMER_ORDER_NO = ASO.FCUSTODRNO  
                AND ODR.CUSTOMER_ORDER_LINE_NO = ASO.FCUSTLINE  
                AND ODR.PRE_DAILY_DELIVERY_DATE = ASO.FUSRDTE3  
                AND ODR.ITEM_NO = ASO.FITEMNO
            )"
            ExportSqlResultToCsv(sql, outputPath)
        End Sub

        ''' <summary>
        ''' UpdateOrderBackZeroをCSV出力
        ''' </summary>
        Public Sub UpdateOrderBackZeroToCsv(outputPath As String)
            Dim sql As String = "
            SELECT  
                -- 結合キーの確認 
                ODR.CUSTOMER_CODE, 
                ODR.CUSTOMER_ORDER_NO, 
                ODR.CUSTOMER_ORDER_LINE_NO, 
                ODR.PRE_DAILY_DELIVERY_DATE, 
                ODR.ITEM_NO, 
                 
                -- 現在の ORDERS テーブル側の値
                ODR.ACTIVE_FLAG, 
                ODR.ORDER_TYPE, 
                ODR.STATUS, 
                 
                -- 更新元（A_S_ODRREMQTY）側の値 
                ASO.FCUSREQQTY AS NEW_FCUSREQQTY, 
                ASO.FSHPQTY    AS NEW_FSHPQTY, 
                ASO.FODRREMQTY AS NEW_FODRREMQTY 
            FROM  
                ORDERS ODR 
            INNER JOIN ( 
                SELECT  
                    FCUSREQQTY, FSHPQTY, FODRREMQTY,  
                    FCUSTCD, FCUSTODRNO, FCUSTLINE, FUSRDTE3, FITEMNO  
                FROM  
                    A_S_ODRREMQTY  
                WHERE  
                    FIMPPATN = 1  
            ) ASO  
            ON ( 
                ODR.ACTIVE_FLAG = 'Y'  
                AND ODR.ORDER_TYPE = 3  
                AND ODR.STATUS = 'EXPORTED'  
                AND ODR.CUSTOMER_CODE = ASO.FCUSTCD  
                AND ODR.CUSTOMER_ORDER_NO = ASO.FCUSTODRNO  
                AND ODR.CUSTOMER_ORDER_LINE_NO = ASO.FCUSTLINE  
                AND ODR.PRE_DAILY_DELIVERY_DATE = ASO.FUSRDTE3  
                AND ODR.ITEM_NO = ASO.FITEMNO
            )"

            ExportSqlResultToCsv(sql, outputPath)
        End Sub

        ''' <summary>
        ''' 任意のSQLを実行してDataTable経由でCSVファイルに出力する共通メソッド
        ''' </summary>
        Public Sub ExportSqlResultToCsv(sql As String, outputPath As String)
            Dim dt As New DataTable()

            ' 1. Oracle DB から DataTable へ取得
            Using conn As New OracleConnection(_connectionString)
                Using cmd As New OracleCommand(sql, conn)
                    cmd.CommandTimeout = 60
                    Using adapter As New OracleDataAdapter(cmd)
                        adapter.Fill(dt)
                    End Using
                End Using
            End Using

            ' 2. 出力先ディレクトリが存在しない場合は自動作成
            Dim dirPath As String = Path.GetDirectoryName(outputPath)
            If Not String.IsNullOrEmpty(dirPath) AndAlso Not Directory.Exists(dirPath) Then
                Directory.CreateDirectory(dirPath)
            End If

            ' 3. Shift-JIS でCSV出力
            Dim enc As Encoding = Encoding.GetEncoding("Shift_JIS")
            Using sw As New StreamWriter(outputPath, False, enc)
                ' ヘッダー行
                Dim headers = dt.Columns.Cast(Of DataColumn)().Select(Function(col) col.ColumnName)
                sw.WriteLine(String.Join(",", headers))

                ' データ行
                For Each row As DataRow In dt.Rows
                    Dim fields = row.ItemArray.Select(Function(field) FormatCsvField(field))
                    sw.WriteLine(String.Join(",", fields))
                Next
            End Using
        End Sub

        ''' <summary>
        ''' 型に応じた書式整形とCSVエスケープ
        ''' </summary>
        Private Function FormatCsvField(field As Object) As String
            If field Is Nothing OrElse IsDBNull(field) Then
                Return ""
            End If

            Dim str As String
            If TypeOf field Is DateTime Then
                Dim d As DateTime = DirectCast(field, DateTime)
                str = If(d.TimeOfDay = TimeSpan.Zero, d.ToString("yyyy/MM/dd"), d.ToString("yyyy/MM/dd HH:mm:ss"))
            Else
                str = field.ToString()
            End If

            If str.Contains(",") OrElse str.Contains("""") OrElse str.Contains(vbCr) OrElse str.Contains(vbLf) Then
                str = """" & str.Replace("""", """""") & """"
            End If

            Return str
        End Function


    End Class
End Namespace