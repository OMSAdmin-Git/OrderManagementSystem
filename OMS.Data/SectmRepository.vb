
Imports System.Runtime.Remoting.Metadata.W3cXsd2001
Imports System.Text
Imports DocumentFormat.OpenXml.Wordprocessing
Imports OMS.Common
Imports OMS.Data.UsrDeffIdfRepository
Imports Oracle.ManagedDataAccess.Client
Imports DataTable = System.Data.DataTable

Namespace OMS.Data
    Public Class SectmRepository
        Private ReadOnly _connectionString As String

        Public Sub New(connectionString As String)
            _connectionString = connectionString
        End Sub
        ''' <summary>
        ''' 納期計算 (customerCodeより 出荷ルートマスター.上位部署 取得)
        ''' </summary>
        ''' <param name="customerCode"></param>
        ''' <returns></returns>
        Public Function GetUpSection(customerCode As String) As String
            Dim dtrs = GetSectm(customerCode)
            If (dtrs.Rows.Count <> 1) Then
                Return 0
            Else
                Dim dtr = ToClass(dtrs.Rows(0))
                Return dtr.UpSection
            End If

        End Function
        ''' <summary>
        ''' 納期計算 (customerCodeより 出荷ルートマスター.上位部署 取得)
        ''' </summary>
        ''' <param name="customerCode"></param>
        ''' <returns></returns>
        Public Function GetSectm(customerCode As String) As DataTable
            Dim dt As New DataTable()
            Using conn As New OracleConnection(_connectionString)
                conn.Open()
                Using tran As OracleTransaction = conn.BeginTransaction()
                    dt = GetSectm(conn, tran, customerCode)
                    tran.Commit()
                End Using
            End Using
            Return dt
        End Function

        ''' <summary>
        ''' 納期計算 (customerCodeより 出荷ルートマスター 取得)
        ''' </summary>
        ''' <param name="conn"></param>
        ''' <param name="tran"></param>
        ''' <param name="customerCode"></param>
        ''' <returns></returns>
        Public Function GetSectm(conn As OracleConnection, tran As OracleTransaction, customerCode As String) As DataTable

            Dim dt As New DataTable()
            Try

                Using cmd As New OracleCommand() With {.Connection = conn, .BindByName = True}
                    cmd.CommandText = "
                        SELECT 
                             fuppsect As ""AppSection""  
                        FROM sectm
                        WHERE fsectcd = :p_customerCode "
                    cmd.Parameters.Add(":p_customerCode", OracleDbType.Varchar2, 25).Value = SafeVarchar(customerCode, 25)
                    Using reader As OracleDataReader = cmd.ExecuteReader()
                        dt.Load(reader)
                    End Using
                End Using
            Catch ex As Exception
                Dim s = ex.Message
            End Try
            Return dt

        End Function
        ''' <summary>
        ''' SECTMテーブルからカレンダータイプ(FCALETYP)を取得します（複数ある場合は先頭1件）
        ''' </summary>
        ''' <param name="customerCode"></param>
        ''' <param name="shipStokLocation"></param>
        ''' <returns></returns>
        Public Function GetCalenderType(customerCode As String,
                                    shipStokLocation As String) As String
            Dim calType As String = "00001"
            Using conn As New OracleConnection(_connectionString)
                conn.Open()
                Using tran As OracleTransaction = conn.BeginTransaction()
                    calType = GetCalenderType(conn, tran, customerCode, shipStokLocation)
                End Using
            End Using
            Return calType
        End Function

        ''' <summary>
        ''' SECTMテーブルからカレンダータイプ(FCALETYP)を取得します（複数ある場合は先頭1件）
        ''' </summary>
        ''' <param name="conn">オープン済みのOracleConnection</param>
        ''' <param name="tran">Transaction</param>
        ''' <param name="customerCode">顧客コード</param>
        ''' <param name="shipStokLocation">出荷在庫場所</param>
        ''' <returns>取得したFCALETYP（該当なし、またはNULLの場合はNothing）</returns>
        Public Function GetCalenderType(conn As OracleConnection, tran As OracleTransaction,
                                    customerCode As String,
                                    shipStokLocation As String) As String

            ' 連結文字列の作成（Null安全のためIf演算子を使用）
            Dim sectCd As String = If(customerCode, String.Empty).Trim() & If(shipStokLocation, String.Empty).Trim()

            If String.IsNullOrEmpty(sectCd) Then
                Return Nothing
            End If

            ' 先頭1件のみ取得（Oracle 12c以降対応）
            Dim sql As String = "
            SELECT 
                FCALETYP 
            FROM 
                SECTM 
            WHERE 
                FSECTCD = :p_SectCd 
            FETCH FIRST 1 ROW ONLY
        "

            Using cmd As New OracleCommand(sql, conn)
                ' FSECTCD の定義(VARCHAR2(25))に合わせてサイズ指定
                cmd.Parameters.Add(":p_SectCd", OracleDbType.Varchar2, 25).Value = sectCd

                ' 先頭1行1列目のみを取得
                Dim result As Object = cmd.ExecuteScalar()

                If result IsNot Nothing AndAlso result IsNot DBNull.Value Then
                    Return result.ToString()
                End If
            End Using

            Return Nothing
        End Function

        ''' <summary>
        ''' ITEMMテーブルから失効日と基本在庫場所を取得します
        ''' </summary>
        ''' <param name="conn">オープン済みのOracleConnection</param>
        ''' <param name="tran">Transaction</param>
        ''' <param name="itemNo">検索対象の品目番号</param>
        ''' <param name="invalidDate">取得した失効日（NULLの場合はNothing）</param>
        ''' <param name="prmWhCd">取得した基本在庫場所（NULLの場合はNothing）</param>
        ''' <returns>レコードが見つかった場合はTrue、見つからない場合はFalse</returns>
        Public Function GetItemInfo(conn As OracleConnection, tran As OracleTransaction,
                                itemNo As String,
                                ByRef invalidDate As Date?,
                                ByRef prmWhCd As String) As Boolean
            ' 戻り値用変数の初期化
            invalidDate = Nothing
            prmWhCd = Nothing

            If String.IsNullOrEmpty(itemNo) Then
                Return False
            End If

            Dim sql As String = "
            SELECT 
                FINVALIDDTE, 
                FPRMWHCD 
            FROM 
                ITEMM 
            WHERE 
                FITEMSN = :p_ItemNo 
                OR FITEMLN = :p_ItemNo
            FETCH FIRST 1 ROW ONLY 
        "

            ' 同一パラメータ名を複数箇所で使用するため BindByName = True を設定
            Using cmd As New OracleCommand(sql, conn) With {.BindByName = True}
                ' FITEMSN / FITEMLN の桁数に合わせてサイズを指定してください（例: 45）
                cmd.Parameters.Add(":p_ItemNo", OracleDbType.Varchar2, 45).Value = itemNo.Trim()

                Using reader As OracleDataReader = cmd.ExecuteReader()
                    If reader.Read() Then
                        ' FINVALIDDTE (Date) の取得（DBNullチェック）
                        If Not reader.IsDBNull(0) Then
                            invalidDate = reader.GetDateTime(0)
                        End If

                        ' FPRMWHCD (VARCHAR2) の取得（DBNullチェック）
                        If Not reader.IsDBNull(1) Then
                            prmWhCd = reader.GetString(1)
                        End If

                        Return True
                    End If
                End Using
            End Using

            Return False
        End Function

        ''' <summary>
        ''' DataRow to class
        ''' R.sagisaka create
        ''' </summary>
        ''' <param name="dt"></param>
        ''' <returns></returns>
        Public Function ToClass(dt As DataRow) As Sectm

            Dim smr = New Sectm
            smr.UpSection = dt.Field(Of String)("AppSection")
            Return smr
        End Function
        ''' <summary>
        ''' DataTable to class
        ''' R.sagisaka create
        ''' </summary>
        ''' <param name="dt"></param>
        ''' <returns></returns>
        Public Function ToClass(dt As DataTable) As IEnumerable(Of Sectm)

            Dim osrs = New List(Of Sectm)()

            For Each dtRow In dt.Rows
                osrs.Add(ToClass(dtRow))
            Next

            Return osrs
        End Function

        ''' <summary>
        ''' 必要な項目のみ
        ''' </summary>
        Public Class Sectm
            Public Property UpSection As String     'FUPPSECT 上位部署 VARCHAR2(25)
        End Class

    End Class
End Namespace
