Imports System.Data
Imports System.Drawing.Drawing2D
Imports System.Reflection
Imports System.Security.Cryptography
Imports System.Text
Imports System.Threading
Imports System.Threading.Tasks
Imports System.Windows.Forms.VisualStyles.VisualStyleElement.StartPanel
Imports MySql.Data.MySqlClient
Imports MySqlConnector

Public Class Login

    Private ms_connection2 As String = ""

    Private CurrentDbServerName As String = ""
    Private CurrentDbServerIsAlternate As Boolean = False
    Private IsInitializingDbConnection As Boolean = False
    Private IsLoginProcessing As Boolean = False

    Private Const DB_MAX_ATTEMPTS As Integer = 3
    Private Const DB_DELAY_MS As Integer = 250
    Private Const DB_CONNECTION_TIMEOUT_SECONDS As Integer = 2
    Private Const DB_COMMAND_TIMEOUT_SECONDS As Integer = 30

    Private ReadOnly DbConnectionLock As New SemaphoreSlim(1, 1)

    Private Sub UpdateServerStatusLabel(ByVal isConnected As Boolean)
        Try
            'VALIDATION
            If lblServerStatus Is Nothing Then Exit Sub

            If lblServerStatus.InvokeRequired Then
                lblServerStatus.BeginInvoke(
                        New Action(Of Boolean)(AddressOf UpdateServerStatusLabel),
                        isConnected
                    )
                Exit Sub
            End If

            If isConnected Then
                lblServerStatus.Text = "Connected"
                lblServerStatus.ForeColor = Color.Green
            Else
                lblServerStatus.Text = "Not Connected"
                lblServerStatus.ForeColor = Color.Red
            End If

            lblServerStatus.Refresh()

        Catch
            'Do not interrupt login if label update fails.
        End Try
    End Sub

    Private Async Sub Login_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Try
            IsInitializingDbConnection = True

            UpdateServerStatusLabel(False)

            ' Restore the saved state of the checkbox
            cbRemember.Checked = My.Settings.RememberLogin

            If My.Settings.RememberLogin Then
                tbUsername.Text = My.Settings.LastUsername
                cbRemember.Checked = True
                tbPassword.Focus()
            Else
                cbRemember.Checked = False
                tbUsername.Clear()
            End If

            rbGeneral.Checked = True

            ' When opening the system:
            ' 1. Try My.Settings.Server 3 times.
            ' 2. If primary fails, automatically try My.Settings.Alternate_Server.
            Await ConfigureDatabaseConnectionAsync()

            If Not String.IsNullOrWhiteSpace(ms_connection2) Then
                UpdateServerStatusLabel(True)
            Else
                UpdateServerStatusLabel(False)
            End If

        Catch
            ms_connection2 = ""
            CurrentDbServerName = ""
            CurrentDbServerIsAlternate = False
            UpdateServerStatusLabel(False)

        Finally
            IsInitializingDbConnection = False

            If btnLogin IsNot Nothing Then
                btnLogin.Enabled = True
            End If
        End Try
    End Sub

    Private Sub GetDatabaseSettings(ByRef serverName As String,
                                    ByRef alternateServerName As String,
                                    ByRef databaseName As String,
                                    ByRef username As String,
                                    ByRef password As String)

        serverName = If(My.Settings.Server, "").Trim()
        alternateServerName = If(My.Settings.Alternate_Server, "").Trim()
        databaseName = If(My.Settings.Database, "").Trim()
        username = If(My.Settings.Username, "").Trim()
        password = If(My.Settings.Password, "")

    End Sub

    Private Async Function ConfigureDatabaseConnectionAsync() As Task
        Await DbConnectionLock.WaitAsync()

        Try
            Dim ms_server As String = ""
            Dim ms_alternateServer As String = ""
            Dim ms_database As String = ""
            Dim ms_username As String = ""
            Dim ms_password As String = ""

            GetDatabaseSettings(
                ms_server,
                ms_alternateServer,
                ms_database,
                ms_username,
                ms_password
            )

            ms_connection2 = ""
            CurrentDbServerName = ""
            CurrentDbServerIsAlternate = False
            UpdateServerStatusLabel(False)

            'VALIDATION
            If String.IsNullOrWhiteSpace(ms_database) Then
                Throw New Exception("Database name is empty.")
            End If

            If String.IsNullOrWhiteSpace(ms_username) Then
                Throw New Exception("Database username is empty.")
            End If

            If String.IsNullOrWhiteSpace(ms_server) AndAlso String.IsNullOrWhiteSpace(ms_alternateServer) Then
                Throw New Exception("Primary and alternate database servers are both empty.")
            End If

            '=========================================================
            ' 1. TRY PRIMARY SERVER FIRST - 3 ATTEMPTS
            '=========================================================
            If Not String.IsNullOrWhiteSpace(ms_server) Then
                Dim primaryConnectionString As String =
                    BuildMySqlConnectionString(
                        ms_server,
                        ms_database,
                        ms_username,
                        ms_password
                    )

                Dim connectedToPrimary As Boolean =
                    Await TestMySqlConnectionWithRetryAsync(
                        primaryConnectionString,
                        DB_MAX_ATTEMPTS,
                        DB_DELAY_MS
                    )

                If connectedToPrimary Then
                    ms_connection2 = primaryConnectionString
                    CurrentDbServerName = ms_server
                    CurrentDbServerIsAlternate = False
                    UpdateServerStatusLabel(True)
                    Exit Function
                End If
            End If

            '=========================================================
            ' 2. IF PRIMARY FAILED, TRY ALTERNATE SERVER - 3 ATTEMPTS
            '=========================================================
            If String.IsNullOrWhiteSpace(ms_alternateServer) Then
                UpdateServerStatusLabel(False)
                Throw New Exception("Primary server failed and alternate database server is empty.")
            End If

            Dim alternateConnectionString As String =
                BuildMySqlConnectionString(
                    ms_alternateServer,
                    ms_database,
                    ms_username,
                    ms_password
                )

            Dim connectedToAlternate As Boolean =
                Await TestMySqlConnectionWithRetryAsync(
                    alternateConnectionString,
                    DB_MAX_ATTEMPTS,
                    DB_DELAY_MS
                )

            If connectedToAlternate Then
                ms_connection2 = alternateConnectionString
                CurrentDbServerName = ms_alternateServer
                CurrentDbServerIsAlternate = True
                UpdateServerStatusLabel(True)
                Exit Function
            End If

            UpdateServerStatusLabel(False)
            Throw New Exception("Unable to connect to both primary and alternate database servers.")

        Finally
            DbConnectionLock.Release()
        End Try
    End Function

    Private Async Function ConfigureAlternateDatabaseConnectionOnlyAsync() As Task
        Await DbConnectionLock.WaitAsync()

        Try
            Dim ms_server As String = ""
            Dim ms_alternateServer As String = ""
            Dim ms_database As String = ""
            Dim ms_username As String = ""
            Dim ms_password As String = ""

            GetDatabaseSettings(
                ms_server,
                ms_alternateServer,
                ms_database,
                ms_username,
                ms_password
            )

            ms_connection2 = ""
            CurrentDbServerName = ""
            CurrentDbServerIsAlternate = False
            UpdateServerStatusLabel(False)

            'VALIDATION
            If String.IsNullOrWhiteSpace(ms_alternateServer) Then
                Throw New Exception("Alternate database server is empty.")
            End If

            If String.IsNullOrWhiteSpace(ms_database) Then
                Throw New Exception("Database name is empty.")
            End If

            If String.IsNullOrWhiteSpace(ms_username) Then
                Throw New Exception("Database username is empty.")
            End If

            Dim alternateConnectionString As String =
                BuildMySqlConnectionString(
                    ms_alternateServer,
                    ms_database,
                    ms_username,
                    ms_password
                )

            Dim connectedToAlternate As Boolean =
                Await TestMySqlConnectionWithRetryAsync(
                    alternateConnectionString,
                    DB_MAX_ATTEMPTS,
                    DB_DELAY_MS
                )

            If connectedToAlternate Then
                ms_connection2 = alternateConnectionString
                CurrentDbServerName = ms_alternateServer
                CurrentDbServerIsAlternate = True
                UpdateServerStatusLabel(True)
                Exit Function
            End If

            UpdateServerStatusLabel(False)
            Throw New Exception("Alternate database server failed.")

        Finally
            DbConnectionLock.Release()
        End Try
    End Function

    Private Async Function EnsureDatabaseConnectionAsync() As Task(Of Boolean)
        Try
            If String.IsNullOrWhiteSpace(ms_connection2) Then
                Await ConfigureDatabaseConnectionAsync()

                If Not String.IsNullOrWhiteSpace(ms_connection2) Then
                    UpdateServerStatusLabel(True)
                    Return True
                End If

                UpdateServerStatusLabel(False)
                Return False
            End If

            ' Check the currently active connection.
            Dim currentOk As Boolean =
                Await TestMySqlConnectionWithRetryAsync(ms_connection2, 1, 0)

            If currentOk Then
                UpdateServerStatusLabel(True)
                Return True
            End If

            UpdateServerStatusLabel(False)

            ' If currently using primary and it failed, try alternate only.
            If Not CurrentDbServerIsAlternate Then
                Await ConfigureAlternateDatabaseConnectionOnlyAsync()

                If Not String.IsNullOrWhiteSpace(ms_connection2) Then
                    UpdateServerStatusLabel(True)
                    Return True
                End If

                UpdateServerStatusLabel(False)
                Return False
            End If

            ' If currently using alternate and it failed, try primary again then alternate.
            Await ConfigureDatabaseConnectionAsync()

            If Not String.IsNullOrWhiteSpace(ms_connection2) Then
                UpdateServerStatusLabel(True)
                Return True
            End If

            UpdateServerStatusLabel(False)
            Return False

        Catch
            ms_connection2 = ""
            CurrentDbServerName = ""
            CurrentDbServerIsAlternate = False
            UpdateServerStatusLabel(False)
            Return False
        End Try
    End Function

    Private Function BuildMySqlConnectionString(ByVal serverName As String,
                                                ByVal databaseName As String,
                                                ByVal username As String,
                                                ByVal password As String) As String

        'VALIDATION
        If String.IsNullOrWhiteSpace(serverName) Then
            Throw New Exception("Database server is empty.")
        End If

        If String.IsNullOrWhiteSpace(databaseName) Then
            Throw New Exception("Database name is empty.")
        End If

        If String.IsNullOrWhiteSpace(username) Then
            Throw New Exception("Database username is empty.")
        End If

        Dim csb As New MySqlConnectionStringBuilder()

        csb.Server = serverName.Trim()
        csb.Database = databaseName.Trim()
        csb.UserID = username.Trim()
        csb.Password = If(password, "")
        csb.ConvertZeroDateTime = True
        csb.DefaultCommandTimeout = DB_COMMAND_TIMEOUT_SECONDS
        csb.ConnectionTimeout = DB_CONNECTION_TIMEOUT_SECONDS
        csb.CharacterSet = "latin1"

        Return csb.ConnectionString
    End Function

    Private Async Function TestMySqlConnectionWithRetryAsync(ByVal connectionString As String,
                                                             ByVal maxAttempts As Integer,
                                                             ByVal delayMilliseconds As Integer) As Task(Of Boolean)

        If String.IsNullOrWhiteSpace(connectionString) Then Return False
        If maxAttempts <= 0 Then maxAttempts = 1
        If delayMilliseconds < 0 Then delayMilliseconds = 0

        For attempt As Integer = 1 To maxAttempts
            Dim shouldDelay As Boolean = False

            Try
                Using conn As New MySqlConnection(connectionString)
                    Await conn.OpenAsync(CancellationToken.None)

                    If conn.State = ConnectionState.Open Then
                        Return True
                    End If
                End Using

            Catch
                shouldDelay = attempt < maxAttempts
            End Try

            If shouldDelay Then
                Await Task.Delay(delayMilliseconds)
            End If
        Next

        Return False
    End Function

    Private Function func_Encrypt(ByVal lcp_s_password As String) As String
        If lcp_s_password Is Nothing Then Return ""

        lcp_s_password = lcp_s_password.Trim()

        Dim result As New System.Text.StringBuilder()

        For i As Integer = 0 To lcp_s_password.Length - 1
            Dim code As Integer = AscW(lcp_s_password(i))
            Dim encryptedCode As Integer = 255 - (code + (i + 1))

            ' Keep within single-byte range like legacy/PHP behavior
            If encryptedCode < 0 Then encryptedCode = 0
            If encryptedCode > 255 Then encryptedCode = 255

            result.Append(Chr(encryptedCode))
        Next

        Return result.ToString()
    End Function

    Private Async Sub btnLogin_Click(sender As Object, e As EventArgs) Handles btnLogin.Click
        If IsLoginProcessing Then
            MessageBox.Show("Login is already processing.",
                            "Login",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information)
            Exit Sub
        End If

        'VALIDATION
        If rbGeneral Is Nothing OrElse rbLogin Is Nothing Then
            MessageBox.Show("Login mode controls are not available.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
            Exit Sub
        End If

        If rbGeneral.Checked = False AndAlso rbLogin.Checked = False Then
            MessageBox.Show("Please select a valid login mode.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim hostName As String = getPCName()

        Dim u As String = ""
        Dim p As String = ""
        Dim enc As String = ""

        If rbLogin.Checked Then
            'VALIDATION
            If tbUsername Is Nothing OrElse tbPassword Is Nothing Then
                MessageBox.Show("Username or password control is not available.",
                                "Validation",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Warning)
                Exit Sub
            End If

            u = tbUsername.Text.Trim()
            p = tbPassword.Text

            If String.IsNullOrWhiteSpace(u) Then
                MessageBox.Show("Please enter your username.",
                                "Missing Username",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Warning)
                tbUsername.Focus()
                Exit Sub
            End If

            If String.IsNullOrWhiteSpace(p) Then
                MessageBox.Show("Please enter your password.",
                                "Missing Password",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Warning)
                tbPassword.Focus()
                Exit Sub
            End If

            Try
                enc = func_Encrypt(p)
            Catch
                MessageBox.Show("Unable to process password.",
                                "Error",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Error)
                Exit Sub
            End Try

            If String.IsNullOrWhiteSpace(enc) Then
                MessageBox.Show("Password encryption failed.",
                                "Validation",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Warning)
                tbPassword.Clear()
                tbPassword.Focus()
                Exit Sub
            End If
        End If

        Try
            IsLoginProcessing = True

            If btnLogin IsNot Nothing Then
                btnLogin.Enabled = True
            End If

            Dim connectionOk As Boolean = Await EnsureDatabaseConnectionAsync()

            If Not connectionOk Then
                UpdateServerStatusLabel(False)

                MessageBox.Show("Unable to connect to the main server or alternate server.",
                                "Database Connection",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Error)
                Exit Sub
            End If

            UpdateServerStatusLabel(True)

            Dim loginOk As Boolean = False

            If rbGeneral.Checked = True AndAlso rbLogin.Checked = False Then
                loginOk = Await ExecuteWithServerFallbackAsync(
                    Function()
                        Return LoginAsGeneral(hostName)
                    End Function
                )
            Else
                loginOk = Await ExecuteWithServerFallbackAsync(
                    Function()
                        Return LoginWithCredentials(u, enc, hostName)
                    End Function
                )
            End If

            If Not loginOk Then
                Exit Sub
            End If

            MessageBox.Show("Login successful.",
                            "Success",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information)

            Dim frm As New Home()
            frm.Show()
            Me.Hide()

        Catch ex As MySqlException
            UpdateServerStatusLabel(False)

            MessageBox.Show("Database error while logging in. Please try again.",
                            "Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)

        Catch
            UpdateServerStatusLabel(False)

            MessageBox.Show("Error while logging in. Please try again.",
                            "Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)

        Finally
            IsLoginProcessing = False

            If btnLogin IsNot Nothing Then
                btnLogin.Enabled = True
            End If
        End Try
    End Sub

    Private Async Function ExecuteWithServerFallbackAsync(ByVal loginAction As Func(Of Boolean)) As Task(Of Boolean)
        Dim shouldTryAlternate As Boolean = False

        Try
            Return loginAction.Invoke()

        Catch ex As MySqlException
            If Not CurrentDbServerIsAlternate Then
                shouldTryAlternate = True
            Else
                UpdateServerStatusLabel(False)
                Throw
            End If
        End Try

        If shouldTryAlternate Then
            Await ConfigureAlternateDatabaseConnectionOnlyAsync()
            UpdateServerStatusLabel(True)

            Return loginAction.Invoke()
        End If

        Return False
    End Function

    Private Function LoginAsGeneral(ByVal hostName As String) As Boolean
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            UpdateServerStatusLabel(False)
            Throw New Exception("Connection string is not set.")
        End If

        Using conn As New MySqlConnection(ms_connection2)
            conn.Open()
            UpdateServerStatusLabel(True)

            Const sqlAuditGeneral As String =
                "INSERT INTO main_nlrc_db.mis_audit_login " &
                "(host_name, username, login_type, login_date) " &
                "VALUES (@host_name, @username, @login_type, CURRENT_TIMESTAMP);"

            Using cmdAudit As New MySqlCommand(sqlAuditGeneral, conn)
                cmdAudit.CommandTimeout = DB_COMMAND_TIMEOUT_SECONDS
                cmdAudit.Parameters.Add("@host_name", MySqlDbType.VarChar, 255).Value = hostName
                cmdAudit.Parameters.Add("@username", MySqlDbType.VarChar, 100).Value = "GENERAL"
                cmdAudit.Parameters.Add("@login_type", MySqlDbType.VarChar, 50).Value = "General"
                cmdAudit.ExecuteNonQuery()
            End Using
        End Using

        AppSession.Username = "GENERAL"
        AppSession.Pointer = 0
        AppSession.UAModule = "GENERAL"

        Return True
    End Function

    Private Function LoginWithCredentials(ByVal u As String,
                                          ByVal enc As String,
                                          ByVal hostName As String) As Boolean

        If String.IsNullOrWhiteSpace(ms_connection2) Then
            UpdateServerStatusLabel(False)
            Throw New Exception("Connection string is not set.")
        End If

        'VALIDATION
        If String.IsNullOrWhiteSpace(u) Then
            MessageBox.Show("Please enter your username.",
                            "Missing Username",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
            tbUsername.Focus()
            Return False
        End If

        If String.IsNullOrWhiteSpace(enc) Then
            MessageBox.Show("Password encryption failed.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
            tbPassword.Clear()
            tbPassword.Focus()
            Return False
        End If

        Const sql As String =
            "SELECT " &
            "    ua.pointer, " &
            "    ua.UAUsername, " &
            "    ua.UAPassword, " &
            "    CASE " &
            "        WHEN TRIM(IFNULL(ua.UAModule,'')) IN ('MIS','MIN','MIL','MIV','MIM') THEN TRIM(ua.UAModule) " &
            "        ELSE ( " &
            "            SELECT mu.module " &
            "            FROM main_nlrc_db.m_module_users mu " &
            "            WHERE mu.user_id = ua.pointer " &
            "              AND mu.module IN ('MIS','MIN','MIL','MIV','MIM') " &
            "            ORDER BY FIELD(mu.module, 'MIS','MIN','MIL','MIV','MIM') " &
            "            LIMIT 1 " &
            "        ) " &
            "    END AS EffectiveModule " &
            "FROM main_nlrc_db.M_UserAccounts ua " &
            "WHERE ua.UAUsername = @username " &
            "  AND ua.UAActive = 1 " &
            "  AND ( " &
            "        TRIM(IFNULL(ua.UAModule,'')) IN ('MIS','MIN','MIL','MIV','MIM') " &
            "        OR EXISTS ( " &
            "            SELECT 1 " &
            "            FROM main_nlrc_db.m_module_users mu " &
            "            WHERE mu.user_id = ua.pointer " &
            "              AND mu.module IN ('MIS','MIN','MIL','MIV','MIM') " &
            "        ) " &
            "      ) " &
            "LIMIT 1;"

        Using conn As New MySqlConnection(ms_connection2)
            conn.Open()
            UpdateServerStatusLabel(True)

            Using cmd As New MySqlCommand(sql, conn)
                cmd.CommandTimeout = DB_COMMAND_TIMEOUT_SECONDS
                cmd.Parameters.Add("@username", MySqlDbType.VarChar, 100).Value = u

                Using r As MySqlDataReader = cmd.ExecuteReader()
                    If Not r.Read() Then
                        MessageBox.Show("Invalid credentials or unauthorized module.",
                                        "Access denied",
                                        MessageBoxButtons.OK,
                                        MessageBoxIcon.Error)
                        tbPassword.Clear()
                        tbPassword.Focus()
                        Return False
                    End If

                    Dim dbPass As String = Convert.ToString(r("UAPassword"))

                    If enc <> dbPass Then
                        MessageBox.Show("Password incorrect.",
                                        "Access denied",
                                        MessageBoxButtons.OK,
                                        MessageBoxIcon.Error)
                        tbPassword.Clear()
                        tbPassword.Focus()
                        Return False
                    End If

                    If IsDBNull(r("pointer")) Then
                        MessageBox.Show("User pointer is missing.",
                                        "Access denied",
                                        MessageBoxButtons.OK,
                                        MessageBoxIcon.Error)
                        Return False
                    End If

                    AppSession.Username = Convert.ToString(r("UAUsername")).Trim()
                    AppSession.Pointer = Convert.ToInt32(r("pointer"))
                    AppSession.UAModule = Convert.ToString(r("EffectiveModule")).Trim()

                    If String.IsNullOrWhiteSpace(AppSession.UAModule) Then
                        MessageBox.Show("User module could not be resolved.",
                                        "Access denied",
                                        MessageBoxButtons.OK,
                                        MessageBoxIcon.Error)
                        tbPassword.Clear()
                        tbPassword.Focus()
                        Return False
                    End If
                End Using
            End Using

            Const sqlAuditLogin As String =
                "INSERT INTO main_nlrc_db.mis_audit_login " &
                "(host_name, username, login_type, login_date) " &
                "VALUES (@host_name, @username, @login_type, CURRENT_TIMESTAMP);"

            Using cmdAudit As New MySqlCommand(sqlAuditLogin, conn)
                cmdAudit.CommandTimeout = DB_COMMAND_TIMEOUT_SECONDS
                cmdAudit.Parameters.Add("@host_name", MySqlDbType.VarChar, 255).Value = hostName
                cmdAudit.Parameters.Add("@username", MySqlDbType.VarChar, 100).Value = AppSession.Username
                cmdAudit.Parameters.Add("@login_type", MySqlDbType.VarChar, 50).Value = "Login"
                cmdAudit.ExecuteNonQuery()
            End Using
        End Using

        Return True
    End Function

    Private Sub ShowDenied()
        MessageBox.Show("Invalid credentials or unauthorized module.",
                        "Access denied",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        tbPassword.Clear()
        tbPassword.Focus()
    End Sub

    Private Sub tbPassword_KeyDown(sender As Object, e As KeyEventArgs) Handles tbPassword.KeyDown
        If e.KeyCode = Keys.Enter Then
            btnLogin.PerformClick()
            e.SuppressKeyPress = True
        End If
    End Sub

    Private Sub cbRemember_CheckedChanged(sender As Object, e As EventArgs) Handles cbRemember.CheckedChanged
        My.Settings.RememberLogin = cbRemember.Checked

        If cbRemember.Checked AndAlso tbUsername.TextLength > 0 Then
            My.Settings.LastUsername = tbUsername.Text.Trim()
            tbPassword.Focus()
        End If

        My.Settings.Save()
    End Sub

    Private Sub rbGeneral_CheckedChanged(sender As Object, e As EventArgs) Handles rbGeneral.CheckedChanged
        Dim isGeneral As Boolean = rbGeneral.Checked

        tbUsername.ReadOnly = isGeneral
        tbPassword.ReadOnly = isGeneral

        If isGeneral Then
            tbUsername.Clear()
            tbPassword.Clear()
        End If
    End Sub

    Private Sub Login_FormClosing(sender As Object, e As FormClosingEventArgs) Handles Me.FormClosing
        If e.CloseReason = CloseReason.UserClosing Then
            Application.Exit()
        End If
    End Sub

    Function getPCName() As String
        Dim Computanem As String
        Computanem = Environment.MachineName

        Return Computanem
    End Function

End Class