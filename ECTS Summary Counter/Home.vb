Imports System.IO
Imports ClosedXML.Excel
Imports System.Data
Imports System.Data.Common
Imports System.Data.SqlClient
Imports System.Globalization
Imports System.Linq
Imports System.Runtime.InteropServices
Imports System.Text.RegularExpressions
Imports System.Windows.Forms.Button
Imports System.Windows.Forms.ComboBox
Imports System.Windows.Forms.VisualStyles
Imports System.Windows.Forms.VisualStyles.VisualStyleElement
Imports System.Windows.Forms.VisualStyles.VisualStyleElement.ToolBar
Imports System.Windows.Forms.VisualStyles.VisualStyleElement.TreeView
Imports System.Windows.Forms.VisualStyles.VisualStyleElement.Window
Imports Microsoft.Data.SqlClient
Imports MySql.Data.MySqlClient
Imports MySqlConnector
Imports WFButton = System.Windows.Forms.Button
Imports WinPanel = System.Windows.Forms.Panel




Public Class Home
    Public ms_connection2 As String = ""
    Public ms_connection3 As String = ""

    Private ms_activeServer As String = ""
    Private ms_activeServerIsAlternate As Boolean = False

    Private Const PRIMARY_SERVER_RETRY_LIMIT As Integer = 3
    Private Const CONNECTION_TIMEOUT_SECONDS As Integer = 2
    Private Const COMMAND_TIMEOUT_SECONDS As Integer = 30
    Private ActiveButton As WFButton = Nothing
    Private ActivePanel As WinPanel = Nothing
    Private isUpdatingCAARAB As Boolean = False
    Private isAltImage As Boolean = False
    Private clockTimer As New Timer()
    Private dbClockBase As DateTime
    Private localStart As DateTime

    Private _activeNavButton As WFButton = Nothing
    Private ReadOnly _originalBackColors As New Dictionary(Of WFButton, Color)()
    Private ReadOnly _originalForeColors As New Dictionary(Of WFButton, Color)()
    Private Const SC_CLOSE As Integer = &HF060
    Private Const SC_MAXIMIZE As Integer = &HF030
    Private Const MF_BYCOMMAND As Integer = &H0
    Private Const MF_GRAYED As Integer = &H1

    Private _industryRawLoader As RowIncrementalLoader = Nothing
    Private _othersRawLoader As RowIncrementalLoader = Nothing
    Private _seabasedRawLoader As RowIncrementalLoader = Nothing
    Private _landbasedRawLoader As RowIncrementalLoader = Nothing
    Private _localRawLoader As RowIncrementalLoader = Nothing
    Private _ofwRawLoader As RowIncrementalLoader = Nothing
    Private _spmRawLoader As RowIncrementalLoader = Nothing
    Private _gadRawLoader As RowIncrementalLoader = Nothing
    Private _complainantSearchLoader As RowIncrementalLoader = Nothing
    Private _respondentSearchLoader As RowIncrementalLoader = Nothing
    Private _caseRfaLoader As RowIncrementalLoader = Nothing
    Private _caaRawLoader As RowIncrementalLoader = Nothing

    <DllImport("user32.dll")>
    Private Shared Function GetSystemMenu(hWnd As IntPtr, bRevert As Boolean) As IntPtr
    End Function

    <DllImport("user32.dll")>
    Private Shared Function EnableMenuItem(hMenu As IntPtr, uIDEnableItem As Integer, uEnable As Integer) As Integer
    End Function

    Private Sub Home_Shown(sender As Object, e As EventArgs) Handles MyBase.Shown
        ' VALIDATION
        If Me.IsHandleCreated = False Then Exit Sub

        ' Disable maximize button on title bar
        Me.MaximizeBox = False

        Dim hMenu As IntPtr = GetSystemMenu(Me.Handle, False)
        If hMenu = IntPtr.Zero Then Exit Sub

        ' Disable Close button
        EnableMenuItem(hMenu, SC_CLOSE, MF_BYCOMMAND Or MF_GRAYED)

        ' Disable Maximize in system menu
        EnableMenuItem(hMenu, SC_MAXIMIZE, MF_BYCOMMAND Or MF_GRAYED)
    End Sub

    Private Sub TogglePanelFor(btn As WFButton, pnl As WinPanel)
        If ActiveButton Is btn Then
            pnl.Visible = False
            btn.BackColor = Color.Transparent
            ActiveButton = Nothing
            ActivePanel = Nothing
            Exit Sub
        End If

        If ActiveButton IsNot Nothing Then ActiveButton.BackColor = Color.Transparent
        If ActivePanel IsNot Nothing Then ActivePanel.Visible = False

        HideAllPanelsExcept(pnl)

        pnl.Visible = True
        btn.BackColor = Color.DodgerBlue

        ActiveButton = btn
        ActivePanel = pnl
    End Sub

    Private Sub ClearGrid(grid As DataGridView)
        ' Detach old binding + clear rows/columns safely
        grid.DataSource = Nothing
        grid.Rows.Clear()
        grid.Columns.Clear()
        grid.Refresh()
    End Sub

    Private Sub InitNavButtonToggle()
        Dim navButtons As WFButton() = {
        btnViewerUsage,
        btnRaffleChanges,
        btnRaffleandTransfer,
        btnCaseFiling,
        btnEditsDisposition,
        btnCausesofAction,
        btnIndustryClass,
        btnOtherCategories,
        btnSeabasedLandbased,
        btnLocalOFW,
        btnSPM,
        btnCAA,
        btnCaseBreakdown,
        btnWithMailing,
        btnITStaffPerformance,
        btnInternetUsage,
        btnCertificateofFinality,
        btnComplainant,
        btnDocket,
        btnRespondent,
        btnOnlineFramework,
        btnCaseBreakdown,
        btnGAD,
        btnCaseRFA,
        btnTicketingSystem,
        btnLoginHistory,
        btnSummaryReport,
        btnComplainantPosition,
        btnNLRCDevices
    }

        For Each b As WFButton In navButtons
            If b Is Nothing Then Continue For

            If Not _originalBackColors.ContainsKey(b) Then _originalBackColors(b) = b.BackColor
            If Not _originalForeColors.ContainsKey(b) Then _originalForeColors(b) = b.ForeColor

            RemoveHandler b.Click, AddressOf NavButton_Click ' prevent double-hook
            AddHandler b.Click, AddressOf NavButton_Click
        Next
    End Sub

    Private Sub SetActiveNavButton(clicked As WFButton)
        ' Restore previous
        If _activeNavButton IsNot Nothing AndAlso _activeNavButton IsNot clicked Then
            _activeNavButton.UseVisualStyleBackColor = False
            _activeNavButton.BackColor = _originalBackColors(_activeNavButton)
            _activeNavButton.ForeColor = _originalForeColors(_activeNavButton)
        End If

        ' Set new active
        _activeNavButton = clicked
        _activeNavButton.UseVisualStyleBackColor = False
        _activeNavButton.BackColor = Color.DodgerBlue
        _activeNavButton.ForeColor = Color.White
    End Sub

    ' Common click handler
    Private Sub NavButton_Click(sender As Object, e As EventArgs)
        Dim clicked As System.Windows.Forms.Button = TryCast(sender, System.Windows.Forms.Button)
        If clicked Is Nothing Then Exit Sub

        SetActiveNavButton(clicked)
    End Sub
    Private Sub Home_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        If String.Equals(AppSession.UAModule, "GENERAL", StringComparison.OrdinalIgnoreCase) Then
            Button1.Visible = False
            Button5.Visible = False
        End If

        If Not InitializeHomeConnectionWithFallback() Then
            Exit Sub
        End If

        cmbOtherRAB.DrawMode = DrawMode.OwnerDrawFixed
        cmbYear8.SelectedIndex = 0
        cmbYearSummary.SelectedIndex = 0
        cmbRaffleRAB.SelectedIndex = 0
        cmbDispositionStatus.SelectedIndex = 0
        cmbTicketingSystemStatus.SelectedIndex = 0

        LoadIndustryClassifications()
        LoadRaffleRAB()
        LoadITStaffRAB()
        StartDbRunningClock()
        LoadDocketTags()
        LoadSPMSalaryModes()
        SetupComplainantPositionInputPanel()

        BindRowCountLabel(dvgViewerUsage, lblViewerResult, "No of Rows: ")
        BindRowCountLabel(dvgRaffleChange, lblRaffleChangeResult, "No of Rows: ")
        BindRowCountLabel(dvgRaffleandTransfer, lblRaffleTranferResult, "No of Rows: ")
        BindRowCountLabel(dvgCaseFiling, lblCaseFilingResult, "No of Rows: ")
        BindRowCountLabel(dvgEditsandDisposition, lblEditResults, "No of Rows: ")
        BindRowCountLabel(dvgIndustryClass, lblIndustryResults, "No of Rows: ", lblIndustryTotalCase, "Total No of Cases: ")
        BindRowCountLabel(dvgOtherCategories, lblOtherResults, "No of Rows: ", lblDocketCases, "Total No of Cases: ")
        BindRowCountLabel(dvgSeabasedLandbased, lblSBLBResults, "No of Rows: ", lblSBLBCases, "Total No of Cases: ")
        BindRowCountLabel(dvgSalaryPaymentMethod, lblSPMResults, "No of Rows: ", lblSPMCases, "Total No of Cases: ")
        BindRowCountLabel(dvgDisposition, lblDispositionResults, "No of Rows: ", lblDispositionCases, "Total No of Cases: ")
        BindRowCountLabel(dvgCaseBreakdown, lblCasebreakdownResults, "No of Rows: ")
        BindRowCountLabel(dvgWithMailing, lblMailingResults, "No of Rows: ", lblMailingCases, "Total No of Cases: ")
        BindRowCountLabel(dvgCertificateofFinality, lblCOFResults, "No of Rows: ", lblCOFCases, "Total No of Cases: ")
        BindRowCountLabel(dvgComplainantSearch, lblComplaintResults, "No of Rows: ")
        BindRowCountLabel(dvgRespondentSearch, lblRespondentResults, "No of Rows: ")
        BindRowCountLabel(dvgInternetUsage, lblInternetResults, "No of Rows: ")
        BindRowCountLabel(dvgCauseandAction, lblCAAResults, "No of Rows: ", lblCAACases, "Total No of Cases: ")
        BindRowCountLabel(dvgLocalOFW, lblLocalOFWResults, "No of Rows: ", lblLocalOFWCases, "Total No of Cases: ")
        BindRowCountLabel(dvgCaseBreakdown, lblCasebreakdownResults, "No of Rows: ", lblCasebreakdownTotal, "Total: ")
        BindRowCountLabel(dvgTicketingSystem, lblTicketingResults, "No of Rows: ")
        BindRowCountLabel(dvgOnlineFrameworkActive, lblOnlineFrameworkActiveResult, "No of Rows: ")
        BindRowCountLabel(dvgOnlineFrameworkInactive, lblOnlineFrameworkInactiveResult, "No of Rows: ")

        InitNavButtonToggle()

        LoadCAAList()
        LoadCAARABChoices()

        RemoveHandler clbCAARAB.ItemCheck, AddressOf clbCAARAB_ItemCheck
        AddHandler clbCAARAB.ItemCheck, AddressOf clbCAARAB_ItemCheck

        _industryRawLoader = New RowIncrementalLoader(
        Me,
        dvgIndustryClass,
        lblIndustryResults,
        "No of Rows: ",
        lblIndustryTotalCase,
        "Total No of Cases: ",
        200,
        300
    )

        _othersRawLoader = New RowIncrementalLoader(
        Me,
        dvgOtherCategories,
        lblOtherResults,
        "No of Rows: ",
        lblDocketCases,
        "Total No of Cases: ",
        200,
        300
    )

        _seabasedRawLoader = New RowIncrementalLoader(
        Me,
        dvgSeabasedLandbased,
        lblSBLBResults,
        "No of Rows: ",
        Nothing,
        "",
        200,
        300
    )

        _landbasedRawLoader = New RowIncrementalLoader(
        Me,
        dvgSeabasedLandbased,
        lblSBLBResults,
        "No of Rows: ",
        Nothing,
        "",
        200,
        300
    )

        _localRawLoader = New RowIncrementalLoader(
        Me,
        dvgLocalOFW,
        lblLocalOFWResults,
        "No of Rows: ",
        Nothing,
        "",
        200,
        300
    )

        _ofwRawLoader = New RowIncrementalLoader(
        Me,
        dvgLocalOFW,
        lblLocalOFWResults,
        "No of Rows: ",
        Nothing,
        "",
        200,
        300
    )

        _spmRawLoader = New RowIncrementalLoader(
        Me,
        dvgSalaryPaymentMethod,
        lblSPMResults,
        "No of Rows: ",
        Nothing,
        "",
        200,
        300
    )

        _gadRawLoader = New RowIncrementalLoader(
        Me,
        dvgGenderAndDevelopment,
        lblGADResults,
        "No of Rows: ",
        Nothing,
        "",
        200,
        300
    )

        _complainantSearchLoader = New RowIncrementalLoader(
        Me,
        dvgComplainantSearch,
        lblComplaintResults,
        "Viewer Results: ",
        Nothing,
        "",
        200,
        300
    )

        _respondentSearchLoader = New RowIncrementalLoader(
        Me,
        dvgRespondentSearch,
        lblRespondentResults,
        "Viewer Results: ",
        Nothing,
        "",
        200,
        300
    )

        _caseRfaLoader = New RowIncrementalLoader(
        Me,
        dgvCaseRFA,
        lblCaseRFAResults,
        "Results: ",
        Nothing,
        "",
        200,
        300
    )

        _caaRawLoader = New RowIncrementalLoader(
        Me,
        dvgCauseandAction,
        lblCAAResults,
        "No of Rows: ",
        Nothing,
        "",
        200,
        300
    )
    End Sub

    Private Function InitializeHomeConnectionWithFallback() As Boolean
        Try
            '=========================================================
            ' 1. USE THE CONNECTION ALREADY SELECTED BY LOGIN.VB
            '=========================================================
            If Not String.IsNullOrWhiteSpace(AppSession.ActiveDbConnectionString) Then
                ms_connection2 = AppSession.ActiveDbConnectionString
                ms_activeServer = If(AppSession.ActiveDbServerName, "").Trim()
                ms_activeServerIsAlternate = AppSession.ActiveDbServerIsAlternate

                Return True
            End If

            '=========================================================
            ' 2. FALLBACK ONLY IF HOME WAS OPENED WITHOUT LOGIN SESSION
            '=========================================================
            Dim isProd As Boolean =
            String.Equals(My.Settings.Environment, "Production", StringComparison.OrdinalIgnoreCase) OrElse
            String.Equals(My.Settings.Environment, "PROD", StringComparison.OrdinalIgnoreCase)

            Dim primaryServer As String = If(isProd, My.Settings.Server, My.Settings.Server_test)
            Dim alternateServer As String = If(isProd, My.Settings.Alternate_Server, My.Settings.Alternate_Server_Test)

            Dim ms_database As String = If(isProd, My.Settings.Database, My.Settings.Database_test)
            Dim ms_username As String = If(isProd, My.Settings.Username, My.Settings.Username_test)
            Dim ms_password As String = If(isProd, My.Settings.Password, My.Settings.Password_test)

            primaryServer = If(primaryServer, "").Trim()
            alternateServer = If(alternateServer, "").Trim()
            ms_database = If(ms_database, "").Trim()
            ms_username = If(ms_username, "").Trim()
            ms_password = If(ms_password, "")

            'VALIDATION
            If String.IsNullOrWhiteSpace(ms_database) Then
                MessageBox.Show("Database setting is empty.",
                            "Connection Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)

                ClearHomeActiveConnection()
                Return False
            End If

            If String.IsNullOrWhiteSpace(ms_username) Then
                MessageBox.Show("Database username setting is empty.",
                            "Connection Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)

                ClearHomeActiveConnection()
                Return False
            End If

            If String.IsNullOrWhiteSpace(primaryServer) AndAlso String.IsNullOrWhiteSpace(alternateServer) Then
                MessageBox.Show("Primary and alternate server settings are empty.",
                            "Connection Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)

                ClearHomeActiveConnection()
                Return False
            End If

            '=========================================================
            ' 3. TRY PRIMARY SERVER FIRST - 3 ATTEMPTS
            '=========================================================
            If Not String.IsNullOrWhiteSpace(primaryServer) Then
                Dim primaryConnection As String =
                BuildHomeConnectionString(primaryServer, ms_database, ms_username, ms_password)

                Dim primaryError As String = ""

                For attempt As Integer = 1 To PRIMARY_SERVER_RETRY_LIMIT
                    If CanOpenConnection(primaryConnection, primaryError) Then
                        SetHomeActiveConnection(primaryConnection, primaryServer, False)
                        Return True
                    End If
                Next
            End If

            '=========================================================
            ' 4. IF PRIMARY FAILED, TRY ALTERNATE SERVER - 3 ATTEMPTS
            '=========================================================
            If String.IsNullOrWhiteSpace(alternateServer) Then
                MessageBox.Show("Unable to connect to the database server.",
                            "Connection Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)

                ClearHomeActiveConnection()
                Return False
            End If

            Dim alternateConnection As String =
            BuildHomeConnectionString(alternateServer, ms_database, ms_username, ms_password)

            Dim alternateError As String = ""

            For attempt As Integer = 1 To PRIMARY_SERVER_RETRY_LIMIT
                If CanOpenConnection(alternateConnection, alternateError) Then
                    SetHomeActiveConnection(alternateConnection, alternateServer, True)
                    Return True
                End If
            Next

            MessageBox.Show("Unable to connect to the database server.",
                        "Connection Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)

            ClearHomeActiveConnection()
            Return False

        Catch
            MessageBox.Show("Error while initializing database connection.",
                        "Connection Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)

            ClearHomeActiveConnection()
            Return False
        End Try
    End Function

    Private Sub SetHomeActiveConnection(ByVal connectionString As String,
                                    ByVal serverName As String,
                                    ByVal isAlternate As Boolean)

        ms_connection2 = If(connectionString, "").Trim()
        ms_activeServer = If(serverName, "").Trim()
        ms_activeServerIsAlternate = isAlternate

        AppSession.ActiveDbConnectionString = ms_connection2
        AppSession.ActiveDbServerName = ms_activeServer
        AppSession.ActiveDbServerIsAlternate = ms_activeServerIsAlternate
    End Sub

    Private Sub ClearHomeActiveConnection()
        ms_connection2 = ""
        ms_activeServer = ""
        ms_activeServerIsAlternate = False

        AppSession.ActiveDbConnectionString = ""
        AppSession.ActiveDbServerName = ""
        AppSession.ActiveDbServerIsAlternate = False
    End Sub

    Private Function BuildHomeConnectionString(ByVal serverName As String,
                                           ByVal databaseName As String,
                                           ByVal username As String,
                                           ByVal password As String) As String

        Return "Data Source='" & serverName & "';" &
           "Initial Catalog='" & databaseName & "';" &
           "User ID=" & username & ";" &
           "Password=" & password & ";" &
           "Convert Zero Datetime=True;" &
           "Default Command Timeout=" & COMMAND_TIMEOUT_SECONDS.ToString() & ";" &
           "Connection Timeout=" & CONNECTION_TIMEOUT_SECONDS.ToString() & ";" &
           "Charset=latin1;"
    End Function
    Private Function CanOpenConnection(ByVal connectionString As String,
                                   ByRef errorMessage As String) As Boolean
        Try
            If String.IsNullOrWhiteSpace(connectionString) Then
                errorMessage = "Connection string is empty."
                Return False
            End If

            Using conn As New MySqlConnection(connectionString)
                conn.Open()

                Using cmd As New MySqlCommand("SELECT 1;", conn)
                    cmd.CommandTimeout = COMMAND_TIMEOUT_SECONDS
                    cmd.ExecuteScalar()
                End Using
            End Using

            errorMessage = ""
            Return True

        Catch ex As Exception
            errorMessage = ex.Message
            Return False
        End Try
    End Function
    Private Function IsMINUser() As Boolean
        Return String.Equals(If(AppSession.UAModule, "").Trim(),
                         "MIN",
                         StringComparison.OrdinalIgnoreCase)
    End Function

    Private Function IsMILUser() As Boolean
        Return String.Equals(If(AppSession.UAModule, "").Trim(),
                         "MIL",
                         StringComparison.OrdinalIgnoreCase)
    End Function
    Private Function IsMIVUser() As Boolean
        Return String.Equals(If(AppSession.UAModule, "").Trim(),
                         "MIV",
                         StringComparison.OrdinalIgnoreCase)
    End Function

    Private Function IsMIMUser() As Boolean
        Return String.Equals(If(AppSession.UAModule, "").Trim(),
                         "MIM",
                         StringComparison.OrdinalIgnoreCase)
    End Function



    Private Sub LoadCAARABChoices()
        Dim dt As New DataTable()

        Dim sql As String =
"SELECT DISTINCT TRIM(org_code) AS org_code
 FROM ects_core.users
 WHERE org_code IS NOT NULL
   AND TRIM(org_code) <> ''
   AND UPPER(TRIM(org_code)) NOT IN ('FIRST','SECOND','THIRD','FOURTH','FIFTH','SIXTH','SEVENTH','EIGHTH')"

        If IsMINUser() Then
            sql &= "
   AND UPPER(TRIM(org_code)) = 'NCR'"
        ElseIf IsMILUser() Then
            sql &= "
   AND UPPER(TRIM(org_code)) IN ('CAR','RABI','SRABI','RABII','RABIII','RABIII-SO','RABIV','RABIV-BA','RABIV-RI','SRABIV','RABV','SRABV')"
        ElseIf IsMIVUser() Then
            sql &= "
   AND UPPER(TRIM(org_code)) IN ('RABVI','SRABVI','SRABVIA','RABVII','RABVII-EXT','NIRAB','SNIRAB','SRABVII','RABVIII')"
        ElseIf IsMIMUser() Then
            sql &= "
   AND UPPER(TRIM(org_code)) IN ('RABIX','SRABIX','RABX','RABX-BUK','SRABX','RABXI','RABXI-DC','RABXI-TC','RABXII','RABXII-KD','SRABXII','SRABXIIC','RABXIII')"
        End If

        sql &= "
 ORDER BY org_code ASC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn),
              da As New MySqlDataAdapter(cmd)

                conn.Open()
                da.Fill(dt)
            End Using

            If Not dt.Columns.Contains("org_code") Then
                Throw New Exception("Query did not return column 'org_code'.")
            End If

            clbCAARAB.BeginUpdate()
            clbCAARAB.Items.Clear()
            clbCAARAB.Items.Add("ALL", False)

            For Each row As DataRow In dt.Rows
                Dim rab As String = Convert.ToString(row("org_code")).Trim()
                If rab <> "" Then clbCAARAB.Items.Add(rab, False)
            Next

            clbCAARAB.EndUpdate()

        Catch ex As Exception
            MessageBox.Show("Error loading RAB list: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub clbCAARAB_ItemCheck(sender As Object, e As ItemCheckEventArgs)
        If isUpdatingCAARAB Then Return
        If e.Index < 0 Then Return

        Try
            isUpdatingCAARAB = True

            ' Index 0 = ALL
            If e.Index = 0 Then
                ' User toggled ALL
                Dim checkAll As Boolean = (e.NewValue = CheckState.Checked)
                For i As Integer = 1 To clbCAARAB.Items.Count - 1
                    clbCAARAB.SetItemChecked(i, checkAll)
                Next
                Return
            End If

            ' If any single item is being unchecked -> uncheck ALL
            If e.NewValue = CheckState.Unchecked Then
                If clbCAARAB.GetItemChecked(0) Then
                    clbCAARAB.SetItemChecked(0, False)
                End If
                Return
            End If

            ' If a single item is being checked, and now all items (1..n) are checked -> check ALL
            Dim allChecked As Boolean = True
            For i As Integer = 1 To clbCAARAB.Items.Count - 1
                If i = e.Index Then
                    If e.NewValue <> CheckState.Checked Then
                        allChecked = False
                        Exit For
                    End If
                Else
                    If Not clbCAARAB.GetItemChecked(i) Then
                        allChecked = False
                        Exit For
                    End If
                End If
            Next

            If allChecked Then
                clbCAARAB.SetItemChecked(0, True)
            End If

        Finally
            isUpdatingCAARAB = False
        End Try
    End Sub

    Private Sub LoadCAAList()
        Dim sql As String =
"SELECT action_cause_id as 'ID', action_cause_name as 'Name'
 FROM ects.param_action_causes;"

        Try
            ' Clear old data
            If dvgCAAList.DataSource IsNot Nothing Then dvgCAAList.DataSource = Nothing
            dvgCAAList.Rows.Clear()
            dvgCAAList.Columns.Clear()

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                Dim dt As New DataTable()

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgCAAList.DataSource = dt
                dvgCAAList.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgCAAList.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading CAA list: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub


    Private Sub LoadDocketTags()
        Dim sql As String =
"SELECT
    docket_tag_id,
    UPPER(TRIM(docket_tag_name)) AS docket_tag_name
 FROM ects.param_docket_tags
 WHERE docket_tag_id NOT IN (9, 10, 11)
 ORDER BY docket_tag_id;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                Dim dt As New DataTable()

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                'VALIDATION
                If Not dt.Columns.Contains("docket_tag_id") Then
                    Throw New Exception("Query did not return column 'docket_tag_id'.")
                End If

                If Not dt.Columns.Contains("docket_tag_name") Then
                    Throw New Exception("Query did not return column 'docket_tag_name'.")
                End If

                Dim hasAll As Boolean =
                dt.AsEnumerable().Any(Function(r)
                                          Dim idVal As Integer = 0
                                          Integer.TryParse(Convert.ToString(r("docket_tag_id")), idVal)

                                          Dim nameVal As String = Convert.ToString(r("docket_tag_name")).Trim()

                                          Return idVal = 0 OrElse
                                                 nameVal.Equals("ALL", StringComparison.OrdinalIgnoreCase)
                                      End Function)

                If Not hasAll Then
                    Dim allRow As DataRow = dt.NewRow()
                    allRow("docket_tag_id") = 0   ' 0 means ALL / no filtering
                    allRow("docket_tag_name") = "ALL"
                    dt.Rows.InsertAt(allRow, 0)
                End If

                cmbDocketTag.DataSource = Nothing
                cmbDocketTag.Items.Clear()

                cmbDocketTag.DisplayMember = "docket_tag_name"
                cmbDocketTag.ValueMember = "docket_tag_id"
                cmbDocketTag.DataSource = dt
                cmbDocketTag.SelectedIndex = 0
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading docket tags: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub
    Private Function GetDbCurrentTimestamp() As DateTime?
        Const sql As String = "SELECT CURRENT_TIMESTAMP();"

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            conn.Open()
            Dim val = cmd.ExecuteScalar()

            If val Is Nothing OrElse val Is DBNull.Value Then Return Nothing
            Return Convert.ToDateTime(val)
        End Using
    End Function

    Private Sub StartDbRunningClock()
        Dim dbNow = GetDbCurrentTimestamp()
        If Not dbNow.HasValue Then
            MessageBox.Show("Unable to read database time.", "Clock", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        dbClockBase = dbNow.Value
        localStart = DateTime.Now

        clockTimer.Interval = 1000 ' 1 second
        RemoveHandler clockTimer.Tick, AddressOf ClockTimer_Tick
        AddHandler clockTimer.Tick, AddressOf ClockTimer_Tick
        clockTimer.Start()

        ' show immediately
        ClockTimer_Tick(Nothing, EventArgs.Empty)
    End Sub

    Private Sub ClockTimer_Tick(sender As Object, e As EventArgs)
        Dim elapsed As TimeSpan = DateTime.Now - localStart
        Dim currentDbLikeTime As DateTime = dbClockBase.Add(elapsed)

        ' change lblDbClock to your label name
        Label11.Text = currentDbLikeTime.ToString("yyyy-MMMM-dd HH:mm")
    End Sub

    Private Sub BindOrgCodeCombo(cb As System.Windows.Forms.ComboBox,
                            source As DataTable,
                            Optional selectedIndex As Integer = 0)

        If cb Is Nothing Then Exit Sub
        If source Is Nothing Then Throw New Exception($"Source is NULL for combo: {cb.Name}")

        ' Make sure the expected column exists
        If Not source.Columns.Contains("org_code") Then
            Dim cols = String.Join(", ", source.Columns.Cast(Of DataColumn)().Select(Function(c) c.ColumnName))
            Throw New Exception($"Combo '{cb.Name}': DataTable has no column 'org_code'. Columns = [{cols}]")
        End If

        ' Give each combobox its own copy (prevents cross-binding issues)
        Dim dt As DataTable = source.Copy()

        Try
            ' Hard reset first
            cb.DataSource = Nothing
            cb.Items.Clear()

            ' IMPORTANT: assign DataSource first, then set Display/Value members
            cb.DataSource = dt
            cb.DisplayMember = "org_code"
            cb.ValueMember = "org_code"

            ' Select default
            If dt.Rows.Count = 0 Then
                cb.SelectedIndex = -1
            Else
                If selectedIndex < -1 Then selectedIndex = -1
                If selectedIndex >= dt.Rows.Count Then selectedIndex = 0
                cb.SelectedIndex = selectedIndex
            End If

        Catch ex As Exception
            ' Show which combobox failed and what it has
            Dim cols = String.Join(", ", dt.Columns.Cast(Of DataColumn)().Select(Function(c) c.ColumnName))
            Throw New Exception($"BindOrgCodeCombo FAILED on '{cb.Name}'. Columns=[{cols}]. {ex.Message}", ex)
        End Try
    End Sub

    Private Sub LoadRaffleRAB()
        Dim dt As New DataTable()

        Dim sql As String =
"SELECT DISTINCT TRIM(org_code) AS org_code
 FROM ects_core.users
 WHERE org_code IS NOT NULL
   AND TRIM(org_code) <> ''
   AND UPPER(TRIM(org_code)) NOT IN ('FIRST','SECOND','THIRD','FOURTH','FIFTH','SIXTH','SEVENTH','EIGHTH')"

        If IsMINUser() Then
            sql &= "
   AND UPPER(TRIM(org_code)) = 'NCR'"
        ElseIf IsMILUser() Then
            sql &= "
   AND UPPER(TRIM(org_code)) IN ('CAR','RABI','SRABI','RABII','RABIII','RABIII-SO','RABIV','RABIV-BA','RABIV-RI','SRABIV','RABV','SRABV')"
        ElseIf IsMIVUser() Then
            sql &= "
   AND UPPER(TRIM(org_code)) IN ('RABVI','SRABVI','SRABVIA', 'RABVII','RABVII-EXT','NIRAB','SNIRAB','SRABVII','RABVIII')"
        ElseIf IsMIMUser() Then
            sql &= "
   AND UPPER(TRIM(org_code)) IN ('RABIX','SRABIX','RABX','RABX-BUK','SRABX','RABXI','RABXI-DC','RABXI-TC','RABXII','RABXII-KD','SRABXII','SRABXIIC','RABXIII')"
        End If

        sql &= "
 ORDER BY org_code ASC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn),
              da As New MySqlDataAdapter(cmd)

                conn.Open()
                da.Fill(dt)
            End Using

            If Not dt.Columns.Contains("org_code") Then
                Throw New Exception("Query did not return column 'org_code'.")
            End If

            Dim dtCombo As DataTable = dt.Clone()

            Dim allRow As DataRow = dtCombo.NewRow()
            allRow("org_code") = "ALL"
            dtCombo.Rows.Add(allRow)

            For Each row As DataRow In dt.Rows
                dtCombo.ImportRow(row)
            Next

            BindOrgCodeCombo(cmbRaffleRAB, dtCombo, 0)
            BindOrgCodeCombo(cmbViewerRAB, dtCombo, 0)
            BindOrgCodeCombo(cmbRABDuration, dtCombo, 0)
            BindOrgCodeCombo(cmbRABEdits, dtCombo, 0)
            BindOrgCodeCombo(cmbOtherRAB, dtCombo, 0)
            BindOrgCodeCombo(cmbIndustryRAB, dtCombo, 0)
            BindOrgCodeCombo(cmbOnlineFrameworkRAB, dtCombo, 0)
            BindOrgCodeCombo(cmbDispositionRAB, dtCombo, 0)
            BindOrgCodeCombo(cmbCaseBreakdownRAB, dtCombo, 0)
            BindOrgCodeCombo(cmbInternetRAB, dtCombo, 0)
            BindOrgCodeCombo(cmbSBLBRAB, dtCombo, 0)
            BindOrgCodeCombo(cmbMailingRAB, dtCombo, 0)
            BindOrgCodeCombo(cmbCOFRAB1, dtCombo, 0)
            BindOrgCodeCombo(cmbLocalOFWRAB, dtCombo, 0)
            BindOrgCodeCombo(cmbCaseRFARAB, dtCombo, 0)
            BindOrgCodeCombo(cmbSPMRAB, dtCombo, 0)
            BindOrgCodeCombo(cmbGADRAB, dtCombo, 0)
            BindOrgCodeCombo(cmbSummaryReportRAB, dtCombo, 0)
            BindOrgCodeCombo(cmbComplainantPositionRAB, dtCombo, 0)

        Catch ex As Exception
            MessageBox.Show("Error loading RAB list: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub btnViewerUsageGenerate_Click(sender As Object, e As EventArgs) Handles btnViewerUsageGenerate.Click
        Dim controllerName As String =
        If(btnViewerUsageGenerate.Name.StartsWith("btn"),
           btnViewerUsageGenerate.Name.Substring(3),
           btnViewerUsageGenerate.Name)

        Dim routeName As String = ""
        Dim paramsValue As String = ""

        Try
            If rbLoginCount IsNot Nothing AndAlso rbLoginCount.Checked Then
                routeName = rbLoginCount.Name & " / " & btnViewerUsageGenerate.Name

                LoadLoginCount()

                Dim resultCount As Integer = GetViewerUsageResultCountForAudit()
                paramsValue = BuildViewerUsageAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Generate",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbMonthlyCount IsNot Nothing AndAlso rbMonthlyCount.Checked Then
                routeName = rbMonthlyCount.Name & " / " & btnViewerUsageGenerate.Name

                LoadMonthlyCount()

                Dim resultCount As Integer = GetViewerUsageResultCountForAudit()
                paramsValue = BuildViewerUsageAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Generate",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            routeName = btnViewerUsageGenerate.Name
            paramsValue = BuildViewerUsageAuditParams(0)

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Generate",
            routeName,
            paramsValue,
            "FAILED",
            "Please select a report option first."
        )

            MessageBox.Show("Please select a report option first.",
                "No Selection",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information)

        Catch ex As Exception
            If String.IsNullOrWhiteSpace(routeName) Then
                routeName = btnViewerUsageGenerate.Name
            End If

            If String.IsNullOrWhiteSpace(paramsValue) Then
                paramsValue = BuildViewerUsageAuditParams(0)
            End If

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Generate",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error generating viewer usage report: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function BuildViewerUsageAuditParams(Optional resultCount As Integer = 0) As String
        Dim yearText As String = ""
        Dim rabText As String = ""
        Dim reportType As String = ""

        If cmbYearSummary IsNot Nothing Then
            yearText = If(cmbYearSummary.Text, "").Trim()
        End If

        If cmbViewerRAB IsNot Nothing Then
            rabText = If(cmbViewerRAB.Text, "").Trim()
        End If

        If rbLoginCount IsNot Nothing AndAlso rbLoginCount.Checked Then
            reportType = rbLoginCount.Name
        ElseIf rbMonthlyCount IsNot Nothing AndAlso rbMonthlyCount.Checked Then
            reportType = rbMonthlyCount.Name
        End If

        Return "ReportType=" & reportType &
           "; Year=" & yearText &
           "; RAB=" & rabText &
           "; ResultCount=" & resultCount.ToString()
    End Function

    Private Function GetViewerUsageResultCountForAudit() As Integer
        If dvgViewerUsage Is Nothing Then Return 0

        If TypeOf dvgViewerUsage.DataSource Is DataTable Then
            Return DirectCast(dvgViewerUsage.DataSource, DataTable).Rows.Count
        End If

        If TypeOf dvgViewerUsage.DataSource Is DataView Then
            Return DirectCast(dvgViewerUsage.DataSource, DataView).Count
        End If

        Dim rowCount As Integer = 0

        For Each row As DataGridViewRow In dvgViewerUsage.Rows
            If Not row.IsNewRow Then rowCount += 1
        Next

        Return rowCount
    End Function

    Private Sub LoadLoginCount()
        ClearGrid(dvgViewerUsage)
        UpdateGridRowCountLabel(dvgViewerUsage, lblViewerResult, "Viewer Results: ")

        ' --- Validate year from cmbYearSummary ---
        If String.IsNullOrWhiteSpace(cmbYearSummary.Text) Then
            MessageBox.Show("Please select a year first.",
                    "Missing Year",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim yearSummary As Integer
        If Not Integer.TryParse(cmbYearSummary.Text.Trim(), yearSummary) Then
            MessageBox.Show("Invalid year value. Please check your selection.",
                    "Invalid Year",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
            Exit Sub
        End If

        ' ✅ Branch filter: ALL = no filter
        Dim branch As String = If(cmbViewerRAB?.Text, "").Trim()
        If branch.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then branch = ""

        Dim sql As String =
"SELECT
    YEAR(VARecordedOn) AS `Year`,
    VABranch AS `RAB`,
    VAHostName AS `PC Name`,
    VAMacAddress AS `Mac Address`,
    VAIPAddress AS `IP Address`,
    COUNT(*) AS LoginCount
FROM main_nlrc_db.viewer_audit_trail
WHERE YEAR(VARecordedOn) = @YearSummary
  AND (@Branch = '' OR VABranch = @Branch)
GROUP BY
    YEAR(VARecordedOn),
    VABranch,
    VAHostName,
    VAMacAddress,
    VAIPAddress
ORDER BY
    `Year` DESC,
    `RAB` ASC,
    `PC Name` ASC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@YearSummary", MySqlDbType.Int32).Value = yearSummary
                cmd.Parameters.Add("@Branch", MySqlDbType.VarChar).Value = branch

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgViewerUsage.DataSource = dt
                dvgViewerUsage.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgViewerUsage.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                If dvgViewerUsage.Columns.Contains("Year") Then
                    dvgViewerUsage.Columns("Year").Visible = False
                End If

                UpdateGridRowCountLabel(dvgViewerUsage, lblViewerResult, "Viewer Results: ")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading login counts: " & ex.Message,
                    "Database Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub dvgSummary_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dvgViewerUsage.CellClick
        Try
            'VALIDATION
            If e Is Nothing Then Exit Sub
            If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub
            If dvgViewerUsage Is Nothing Then Exit Sub
            If dvgViewerUsage.Rows.Count = 0 Then Exit Sub
            If e.RowIndex >= dvgViewerUsage.Rows.Count Then Exit Sub
            If e.ColumnIndex >= dvgViewerUsage.Columns.Count Then Exit Sub

            Dim clickedColName As String = dvgViewerUsage.Columns(e.ColumnIndex).Name
            If Not String.Equals(clickedColName, "LoginCount", StringComparison.OrdinalIgnoreCase) Then Exit Sub

            'VALIDATION: required columns
            If Not dvgViewerUsage.Columns.Contains("PC Name") Then
                MessageBox.Show("Column 'PC Name' was not found.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            If Not dvgViewerUsage.Columns.Contains("Mac Address") Then
                MessageBox.Show("Column 'Mac Address' was not found.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            If Not dvgViewerUsage.Columns.Contains("IP Address") Then
                MessageBox.Show("Column 'IP Address' was not found.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            If Not dvgViewerUsage.Columns.Contains("Year") Then
                MessageBox.Show("Column 'Year' was not found.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            If Not dvgViewerUsage.Columns.Contains("RAB") Then
                MessageBox.Show("Column 'RAB' was not found.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim row As DataGridViewRow = dvgViewerUsage.Rows(e.RowIndex)
            If row Is Nothing OrElse row.IsNewRow Then Exit Sub

            Dim hostName As String = If(row.Cells("PC Name").Value, "").ToString().Trim()
            Dim macAddress As String = If(row.Cells("Mac Address").Value, "").ToString().Trim()
            Dim ipAddress As String = If(row.Cells("IP Address").Value, "").ToString().Trim()
            Dim rab As String = If(row.Cells("RAB").Value, "").ToString().Trim()

            Dim selectedYear As Integer = 0
            Integer.TryParse(If(row.Cells("Year").Value, "0").ToString(), selectedYear)

            'VALIDATION
            If selectedYear <= 0 Then
                MessageBox.Show("Invalid year.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            If String.IsNullOrWhiteSpace(hostName) Then
                MessageBox.Show("PC Name is empty.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            ShowViewerLoginTimestamps(selectedYear, rab, hostName, macAddress, ipAddress)

        Catch ex As Exception
            MessageBox.Show("Error opening login timestamps: " & ex.Message,
                    "Viewer Audit Trail",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub ShowViewerLoginTimestamps(yearSummary As Integer,
                                      rab As String,
                                      hostName As String,
                                      macAddress As String,
                                      ipAddress As String)
        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Connection string is not set.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If yearSummary <= 0 Then
            MessageBox.Show("Invalid year.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If String.IsNullOrWhiteSpace(hostName) Then
            MessageBox.Show("PC Name is required.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim sql As String =
"SELECT
    VARecordedOn AS `Login Timestamp`
FROM main_nlrc_db.viewer_audit_trail
WHERE YEAR(VARecordedOn) = @YearSummary
  AND (@RAB = '' OR VABranch = @RAB)
  AND VAHostName = @HostName
  AND (@MacAddress = '' OR VAMacAddress = @MacAddress)
  AND (@IPAddress = '' OR VAIPAddress = @IPAddress)
ORDER BY VARecordedOn DESC;"

        Try
            Dim dt As New DataTable()

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@YearSummary", MySqlDbType.Int32).Value = yearSummary
                cmd.Parameters.Add("@RAB", MySqlDbType.VarChar).Value = If(rab, "").Trim()
                cmd.Parameters.Add("@HostName", MySqlDbType.VarChar).Value = hostName.Trim()
                cmd.Parameters.Add("@MacAddress", MySqlDbType.VarChar).Value = If(macAddress, "").Trim()
                cmd.Parameters.Add("@IPAddress", MySqlDbType.VarChar).Value = If(ipAddress, "").Trim()

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using
            End Using

            Dim frm As New Form()
            frm.Text = "Login Timestamps - " & hostName
            frm.StartPosition = FormStartPosition.CenterParent
            frm.Size = New Size(700, 500)
            frm.MinimumSize = New Size(600, 400)

            Dim lblInfo As New Label()
            lblInfo.AutoSize = False
            lblInfo.Dock = DockStyle.Top
            lblInfo.Height = 60
            lblInfo.Padding = New Padding(10)
            lblInfo.Font = New Font("Tahoma", 9.0F, FontStyle.Regular)
            lblInfo.Text = "RAB: " & rab &
               "    PC Name: " & hostName &
               Environment.NewLine &
               "MAC: " & macAddress &
               "    IP: " & ipAddress

            Dim dgv As New DataGridView()
            dgv.Name = "dvgLoginTimestamps"
            dgv.Dock = DockStyle.Fill
            dgv.ReadOnly = True
            dgv.AllowUserToAddRows = False
            dgv.AllowUserToDeleteRows = False
            dgv.RowHeadersVisible = False
            dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect
            dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            dgv.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            dgv.DataSource = dt

            If dgv.Columns.Contains("Login Timestamp") Then
                dgv.Columns("Login Timestamp").DefaultCellStyle.Format = "yyyy-MM-dd HH:mm:ss"
            End If

            Dim pnlBottom As New Panel()
            pnlBottom.Dock = DockStyle.Bottom
            pnlBottom.Height = 50

            Dim btnClose As New System.Windows.Forms.Button()
            btnClose.Text = "Close"
            btnClose.Width = 100
            btnClose.Height = 30
            btnClose.Left = frm.ClientSize.Width - 120
            btnClose.Top = 10
            btnClose.Anchor = AnchorStyles.Top Or AnchorStyles.Right
            AddHandler btnClose.Click, Sub(s, e2) frm.Close()

            pnlBottom.Controls.Add(btnClose)

            frm.Controls.Add(dgv)
            frm.Controls.Add(lblInfo)
            frm.Controls.Add(pnlBottom)

            frm.ShowDialog(Me)

        Catch ex As Exception
            MessageBox.Show("Error loading login timestamps: " & ex.Message,
                    "Database Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub LoadMonthlyCount()
        ClearGrid(dvgViewerUsage)
        UpdateGridRowCountLabel(dvgViewerUsage, lblViewerResult, "Viewer Results: ")

        ' --- Validate year from cmbYearSummary ---
        If String.IsNullOrWhiteSpace(cmbYearSummary.Text) Then
            MessageBox.Show("Please select a year first.",
                    "Missing Year",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim yearSummary As Integer
        If Not Integer.TryParse(cmbYearSummary.Text.Trim(), yearSummary) Then
            MessageBox.Show("Invalid year value. Please check your selection.",
                    "Invalid Year",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim sql As String =
    "SELECT 
        VABranch,
        SUM(CASE WHEN MONTH(VARecordedOn) = 1  THEN 1 ELSE 0 END) AS `Jan`,
        SUM(CASE WHEN MONTH(VARecordedOn) = 2  THEN 1 ELSE 0 END) AS `Feb`,
        SUM(CASE WHEN MONTH(VARecordedOn) = 3  THEN 1 ELSE 0 END) AS `Mar`,
        SUM(CASE WHEN MONTH(VARecordedOn) = 4  THEN 1 ELSE 0 END) AS `Apr`,
        SUM(CASE WHEN MONTH(VARecordedOn) = 5  THEN 1 ELSE 0 END) AS `May`,
        SUM(CASE WHEN MONTH(VARecordedOn) = 6  THEN 1 ELSE 0 END) AS `Jun`,
        SUM(CASE WHEN MONTH(VARecordedOn) = 7  THEN 1 ELSE 0 END) AS `Jul`,
        SUM(CASE WHEN MONTH(VARecordedOn) = 8  THEN 1 ELSE 0 END) AS `Aug`,
        SUM(CASE WHEN MONTH(VARecordedOn) = 9  THEN 1 ELSE 0 END) AS `Sep`,
        SUM(CASE WHEN MONTH(VARecordedOn) = 10 THEN 1 ELSE 0 END) AS `Oct`,
        SUM(CASE WHEN MONTH(VARecordedOn) = 11 THEN 1 ELSE 0 END) AS `Nov`,
        SUM(CASE WHEN MONTH(VARecordedOn) = 12 THEN 1 ELSE 0 END) AS `Dec`,
        COUNT(*) AS `Total`
    FROM main_nlrc_db.viewer_audit_trail
    WHERE YEAR(VARecordedOn) = @YearSummary
    GROUP BY VABranch
    ORDER BY VABranch;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@YearSummary", MySqlDbType.Int32).Value = yearSummary

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgViewerUsage.DataSource = dt
                dvgViewerUsage.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgViewerUsage.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                UpdateGridRowCountLabel(dvgViewerUsage, lblViewerResult, "Viewer Results: ")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading monthly login counts: " & ex.Message,
                    "Database Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub btnViewerUsageSearch_Click(sender As Object, e As EventArgs) Handles btnViewerUsageSearch.Click
        Dim controllerName As String =
        If(btnViewerUsageSearch.Name.StartsWith("btn"),
           btnViewerUsageSearch.Name.Substring(3),
           btnViewerUsageSearch.Name)

        Dim routeName As String = NameOf(btnViewerUsageSearch_Click).Replace("_Click", "")
        Dim paramsValue As String = "Keyword=" & If(tbUsageSearch.Text, "").Trim()

        Try
            UpdateGridRowCountLabel(dvgViewerUsage, lblViewerResult, "Viewer Results: ")
            ClearGrid(dvgViewerUsage)

            ' --- Year from cmbYearSummary ---
            Dim yearText As String = If(cmbYearSummary.Text, "").Trim()
            Dim selectedYear As Integer

            If Not Integer.TryParse(yearText, selectedYear) OrElse selectedYear < 1900 OrElse selectedYear > 3000 Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "Please select a valid year."
            )

                MessageBox.Show("Please select a valid year.",
                            "Invalid Year",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            ' --- Keyword from tbUsageSearch ---
            Dim keyword As String = If(tbUsageSearch.Text, "").Trim()

            Dim sql As String =
"SELECT *
FROM main_nlrc_db.viewer_audit_trail
WHERE VARecordedOn >= MAKEDATE(@YearSummary, 1)
  AND VARecordedOn <  DATE_ADD(MAKEDATE(@YearSummary, 1), INTERVAL 1 YEAR)
  AND (@kw = '' OR VAInfo LIKE CONCAT('%', @kw, '%'))
ORDER BY VARecordedOn DESC;"

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@YearSummary", MySqlDbType.Int32).Value = selectedYear
                cmd.Parameters.Add("@kw", MySqlDbType.VarChar).Value = keyword

                Dim dt As New DataTable()

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgViewerUsage.DataSource = dt
                dvgViewerUsage.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgViewerUsage.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                UpdateGridRowCountLabel(dvgViewerUsage, lblViewerResult, "Viewer Results: ")
            End Using

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "SUCCESS",
            ""
        )

        Catch ex As Exception
            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading usage results: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function GetLoginDetails(yearSummary As Integer, rab As String, pcName As String, mac As String, ip As String) As DataTable
        Dim sql As String =
        "SELECT
            VARecordedOn,
            VABranch,
            VAHostName,
            VAMacAddress,
            VAIPAddress
        FROM main_nlrc_db.viewer_audit_trail
        WHERE YEAR(VARecordedOn) = @YearSummary
          AND (@Branch = '' OR VABranch = @Branch)
          AND VAHostName = @PCName
          AND VAMacAddress = @Mac
          AND VAIPAddress = @IP
        ORDER BY VARecordedOn ASC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.AddWithValue("@YearSummary", yearSummary)
            cmd.Parameters.AddWithValue("@Branch", If(rab, "").Trim())
            cmd.Parameters.AddWithValue("@PCName", pcName)
            cmd.Parameters.AddWithValue("@Mac", mac)
            cmd.Parameters.AddWithValue("@IP", ip)

            Dim da As New MySqlDataAdapter(cmd)
            conn.Open()
            da.Fill(dt)
        End Using

        Return dt
    End Function

    Private Sub ShowDataGridPopup(dt As DataTable, title As String)
        Dim popup As New Form()
        popup.Text = title
        popup.StartPosition = FormStartPosition.CenterScreen
        popup.Size = New Size(1000, 600)

        Dim grid As New DataGridView()
        grid.Dock = DockStyle.Fill
        grid.ReadOnly = True
        grid.AllowUserToAddRows = False
        grid.AllowUserToDeleteRows = False
        grid.RowHeadersVisible = False
        grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
        grid.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
        grid.DataSource = dt

        popup.Controls.Add(grid)
        popup.ShowDialog()
    End Sub

    Private Sub dvgLoad1_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dvgOtherCategories.CellClick
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub
        If dvgOtherCategories Is Nothing Then Exit Sub

        ' Only react on TotalContract column
        If dvgOtherCategories.Columns(e.ColumnIndex).Name <> "TotalContract" Then Exit Sub
        If Not dvgOtherCategories.Columns.Contains("RAB") Then Exit Sub

        ' RAB from clicked row
        Dim orgCode As String = Convert.ToString(dvgOtherCategories.Rows(e.RowIndex).Cells("RAB").Value).Trim()
        Dim orgFilter As String = If(orgCode.Equals("TOTAL", StringComparison.OrdinalIgnoreCase), "", orgCode)

        ' If no cases, stop
        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(dvgOtherCategories.Rows(e.RowIndex).Cells("TotalContract").Value), cnt)
        If cnt <= 0 Then
            MessageBox.Show("No cases to display for this row.",
                    "No Data",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information)
            Exit Sub
        End If

        ' --- Date range from DateTimePickers ---
        Dim dateFrom As DateTime = dtpOtherCategoriesFROM.Value.Date
        Dim dateToExclusive As DateTime = dtpOtherCategoriesTO.Value.Date.AddDays(1)

        If dateToExclusive <= dateFrom Then
            MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                    "Invalid Date Range",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
            Exit Sub
        End If

        '=========================================================
        ' Docket Tag mode
        ' - ALL => no tag filter
        ' - specific tag => filter by docket_tag_id
        '=========================================================
        If cmbDocketTag Is Nothing Then
            MessageBox.Show("cmbDocketTag not found.",
                    "Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim tagCaption As String = If(cmbDocketTag.Text, "").Trim()
        Dim isAllTag As Boolean = tagCaption.Equals("ALL", StringComparison.OrdinalIgnoreCase)

        Dim dt As DataTable
        Dim titleOrg As String = If(orgFilter = "", "ALL RAB", orgFilter)

        If isAllTag Then
            dt = GetLaborContractCaseDetailsByDate_AllTags(orgFilter, dateFrom, dateToExclusive)

            ShowDataGridPopup(
        dt,
        $"Cases (ALL TAGS) - {titleOrg} | {dateFrom:yyyy-MM-dd} to {dateToExclusive.AddDays(-1):yyyy-MM-dd}"
    )
        Else
            ' Validate docket tag
            If cmbDocketTag.SelectedValue Is Nothing OrElse Not IsNumeric(cmbDocketTag.SelectedValue) Then
                MessageBox.Show("Please select a valid docket tag first.",
                        "Missing Docket Tag",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim docketTagId As Integer = CInt(cmbDocketTag.SelectedValue)

            dt = GetLaborContractCaseDetailsByDate(orgFilter, docketTagId, dateFrom, dateToExclusive)

            ShowDataGridPopup(
        dt,
        $"Cases (Tag {docketTagId} - {tagCaption}) - {titleOrg} | {dateFrom:yyyy-MM-dd} to {dateToExclusive.AddDays(-1):yyyy-MM-dd}"
    )
        End If
    End Sub

    Private Function GetLaborContractCaseDetailsByDate_AllTags(orgCode As String,
                                                           dateFrom As DateTime,
                                                           dateToExclusive As DateTime) As DataTable

        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            Throw New Exception("Connection string is not set.")
        End If

        Dim orgFilter As String = If(orgCode, "").Trim()
        If orgFilter.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgFilter = ""
        orgFilter = orgFilter.ToUpperInvariant()

        Dim sql As String =
"SELECT DISTINCT
    d.org_code AS `RAB`,
    d.docket_number AS `Docket Number`,
    IFNULL(tg.docket_tag_names, '') AS `Docket Tag`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Filed Date`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IFNULL(u.mname,''))) AS `Arbiter`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id

LEFT JOIN ects_core.users u
    ON u.user_id = c.process_by

LEFT JOIN (
    SELECT
        dt.docket_id,
        GROUP_CONCAT(
            DISTINCT UPPER(TRIM(pdtg.docket_tag_name))
            ORDER BY UPPER(TRIM(pdtg.docket_tag_name))
            SEPARATOR ' / '
        ) AS docket_tag_names
    FROM ects.docket_tags dt
    JOIN ects.param_docket_tags pdtg
        ON pdtg.docket_tag_id = dt.docket_tag_id
    WHERE dt.docket_tag_id NOT IN (9,10,11)
    GROUP BY dt.docket_id
) tg
    ON tg.docket_id = d.docket_id

WHERE
    c.case_type_code = 'CASE'
    AND c.filed_date >= @DateFrom
    AND c.filed_date < @DateToExclusive
    AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
    AND EXISTS (
        SELECT 1
        FROM ects.docket_tags dtAny
        WHERE dtAny.docket_id = d.docket_id
          AND dtAny.docket_tag_id NOT IN (9,10,11)
    )
    {RAB_MODULE_FILTER}

ORDER BY d.docket_number;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand()

            cmd.Connection = conn

            Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
            Dim rabModuleClause As String = ""
            AddRABListParameters(cmd, allowedRABs, rabModuleClause)

            sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
            cmd.CommandText = sql

            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
            cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgFilter

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function

    Private Function GetLaborContractCaseDetailsByDate(orgCode As String,
                                                   docketTagId As Integer,
                                                   dateFrom As DateTime,
                                                   dateToExclusive As DateTime) As DataTable

        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            Throw New Exception("Connection string is not set.")
        End If

        If docketTagId <= 0 Then
            Throw New Exception("DocketTagId is required.")
        End If

        Dim orgFilter As String = If(orgCode, "").Trim()
        If orgFilter.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgFilter = ""
        orgFilter = orgFilter.ToUpperInvariant()

        Dim sql As String =
"SELECT DISTINCT
    d.org_code AS `RAB`,
    d.docket_number AS `Docket Number`,
    IFNULL(tg.docket_tag_names, '') AS `Docket Tag`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Filed Date`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IFNULL(u.mname,''))) AS `Arbiter`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id

LEFT JOIN ects_core.users u
    ON u.user_id = c.process_by

LEFT JOIN (
    SELECT
        dt.docket_id,
        GROUP_CONCAT(
            DISTINCT UPPER(TRIM(pdtg.docket_tag_name))
            ORDER BY UPPER(TRIM(pdtg.docket_tag_name))
            SEPARATOR ' / '
        ) AS docket_tag_names
    FROM ects.docket_tags dt
    JOIN ects.param_docket_tags pdtg
        ON pdtg.docket_tag_id = dt.docket_tag_id
    WHERE dt.docket_tag_id NOT IN (9,10,11)
    GROUP BY dt.docket_id
) tg
    ON tg.docket_id = d.docket_id

WHERE
    c.case_type_code = 'CASE'
    AND c.filed_date >= @DateFrom
    AND c.filed_date < @DateToExclusive
    AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
    AND EXISTS (
        SELECT 1
        FROM ects.docket_tags dt
        WHERE dt.docket_id = d.docket_id
          AND dt.docket_tag_id = @DocketTagId
          AND dt.docket_tag_id NOT IN (9,10,11)
    )
    {RAB_MODULE_FILTER}

ORDER BY d.docket_number;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand()

            cmd.Connection = conn

            Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
            Dim rabModuleClause As String = ""
            AddRABListParameters(cmd, allowedRABs, rabModuleClause)

            sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
            cmd.CommandText = sql

            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
            cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgFilter
            cmd.Parameters.Add("@DocketTagId", MySqlDbType.Int32).Value = docketTagId

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function

    Private Sub dvgLoad_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dvgOtherCategories.CellClick
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        Dim col As DataGridViewColumn = dvgOtherCategories.Columns(e.ColumnIndex)
        If col Is Nothing Then Exit Sub

        ' Must be the tagged-count column
        If Not String.Equals(col.Name, "LaborContract", StringComparison.OrdinalIgnoreCase) Then Exit Sub

        ' if count is 0, don't open
        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(dvgOtherCategories.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        ' must have these fields
        If Not dvgOtherCategories.Columns.Contains("RAB") OrElse Not dvgOtherCategories.Columns.Contains("ArbiterId") Then
            MessageBox.Show("Missing required columns (RAB / ArbiterId).", "Missing Columns",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim orgCode As String = Convert.ToString(dvgOtherCategories.Rows(e.RowIndex).Cells("RAB").Value).Trim()

        Dim arbiterId As Integer = 0
        Integer.TryParse(Convert.ToString(dvgOtherCategories.Rows(e.RowIndex).Cells("ArbiterId").Value), arbiterId)
        If arbiterId <= 0 Then Exit Sub

        Dim arbiterName As String = ""
        If dvgOtherCategories.Columns.Contains("Arbiter") Then
            arbiterName = Convert.ToString(dvgOtherCategories.Rows(e.RowIndex).Cells("Arbiter").Value).Trim()
        End If

        ' ✅ Date filters from DateTimePickers
        Dim dateFrom As DateTime = dtpOtherCategoriesFROM.Value.Date
        Dim dateToExclusive As DateTime = dtpOtherCategoriesTO.Value.Date.AddDays(1)

        If dateToExclusive <= dateFrom Then
            MessageBox.Show("Invalid date range.", "Invalid Filters",
                    MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        '=========================================================
        ' Docket tag mode
        ' - ALL => no tag filter
        ' - specific tag => use tag filter
        '=========================================================
        Dim tagId As Integer = 0
        Dim isAllTag As Boolean = False
        Dim tagCaption As String = ""

        If cmbDocketTag Is Nothing Then
            MessageBox.Show("cmbDocketTag not found.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        tagCaption = If(cmbDocketTag.Text, "").Trim()

        If tagCaption.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then
            isAllTag = True
        Else
            If cmbDocketTag.SelectedValue Is Nothing OrElse Not Integer.TryParse(cmbDocketTag.SelectedValue.ToString(), tagId) Then
                MessageBox.Show("Please select a valid docket tag.", "Invalid Tag",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If
        End If

        Dim dtDetails As DataTable

        If isAllTag Then
            dtDetails = GetLaborContractCaseDetails_AllTags(orgCode, arbiterId, dateFrom, dateToExclusive)
            Dim titleArb As String = If(arbiterName = "", $"ArbiterId={arbiterId}", arbiterName)
            ShowDataGridPopup(dtDetails, $"Cases | {orgCode} | {titleArb} | ALL TAGS")
        Else
            dtDetails = GetLaborContractCaseDetails1(orgCode, arbiterId, tagId, dateFrom, dateToExclusive)
            Dim titleArb As String = If(arbiterName = "", $"ArbiterId={arbiterId}", arbiterName)
            ShowDataGridPopup(dtDetails, $"Cases | {orgCode} | {titleArb} | Tag {tagId} ({tagCaption})")
        End If
    End Sub

    Private Function GetLaborContractCaseDetails_AllTags(orgCode As String,
                                                     arbiterId As Integer,
                                                     dateFrom As DateTime,
                                                     dateToExclusive As DateTime) As DataTable

        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            Throw New Exception("Connection string is not set.")
        End If

        If arbiterId <= 0 Then
            Throw New Exception("ArbiterId is required.")
        End If

        Dim orgFilter As String = If(orgCode, "").Trim()
        If orgFilter.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgFilter = ""
        orgFilter = orgFilter.ToUpperInvariant()

        Dim sql As String =
"SELECT DISTINCT
    d.org_code AS `RAB`,
    UPPER(CONCAT(
        eu.lname, ', ', eu.fname,
        IF(eu.mname IS NULL OR eu.mname = '', '', CONCAT(' ', eu.mname))
    )) AS `Arbiter`,
    d.docket_number AS `Docket No`,
    IFNULL(tg.docket_tag_names, '') AS `Docket Tag`,
    c.case_title AS `Case Title`,
    DATE_FORMAT(d.created_date, '%Y-%m-%d %H:%i:%s') AS `Created Date`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Filed Date`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Status`
FROM ects.cases c
JOIN ects.dockets d
    ON c.docket_id = d.docket_id

LEFT JOIN ects_core.users eu
    ON eu.user_id = c.process_by

LEFT JOIN (
    SELECT
        dt.docket_id,
        GROUP_CONCAT(
            DISTINCT UPPER(TRIM(pdtg.docket_tag_name))
            ORDER BY UPPER(TRIM(pdtg.docket_tag_name))
            SEPARATOR ' / '
        ) AS docket_tag_names
    FROM ects.docket_tags dt
    JOIN ects.param_docket_tags pdtg
        ON pdtg.docket_tag_id = dt.docket_tag_id
    WHERE dt.docket_tag_id NOT IN (9,10,11)
    GROUP BY dt.docket_id
) tg
    ON tg.docket_id = d.docket_id

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MinID
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) xm ON bb.docket_id = xm.docket_id AND bb.disposition_id = xm.MinID
) dd
    ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    c.case_type_code = 'CASE'
    AND c.process_by IS NOT NULL
    AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
    AND c.process_by = @ArbiterId
    AND c.filed_date >= @DateFrom
    AND c.filed_date < @DateToExclusive
    AND EXISTS (
        SELECT 1
        FROM ects.docket_tags dtAny
        WHERE dtAny.docket_id = d.docket_id
          AND dtAny.docket_tag_id NOT IN (9,10,11)
    )
    {RAB_MODULE_FILTER}

ORDER BY d.created_date DESC;"

        Dim dtResult As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand()

            cmd.Connection = conn

            Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
            Dim rabModuleClause As String = ""
            AddRABListParameters(cmd, allowedRABs, rabModuleClause)

            sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
            cmd.CommandText = sql

            cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgFilter
            cmd.Parameters.Add("@ArbiterId", MySqlDbType.Int32).Value = arbiterId
            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dtResult)
            End Using
        End Using

        Return dtResult
    End Function



    Private Sub DataGridView1_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dvgDisposition.CellClick
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        Dim header As String = Convert.ToString(dvgDisposition.Columns(e.ColumnIndex).HeaderText).Trim()

        Dim clickable As String() = {"No of Cases", "Updated", "Total cases", "AUpdated", "ATotal cases"}
        If Not clickable.Any(Function(h) String.Equals(h, header, StringComparison.OrdinalIgnoreCase)) Then Exit Sub

        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(dvgDisposition.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        Dim dateFrom As Date = dtpDispositionFROM.Value.Date
        Dim dateTo As Date = dtpDispositionTO.Value.Date
        If dateTo < dateFrom Then
            MessageBox.Show("Invalid date range.", "Invalid Filters", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If
        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' Normalize orgCode (ALL -> "")
        Dim orgCode As String = If(cmbDispositionRAB?.Text, "").Trim()
        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""

        ' --- DISPOSITION SUMMARY: No of Cases ---
        If String.Equals(header, "No of Cases", StringComparison.OrdinalIgnoreCase) Then
            Dim yr As Integer = 0
            Integer.TryParse(Convert.ToString(dvgDisposition.Rows(e.RowIndex).Cells("Year").Value), yr)

            Dim disp As String = Convert.ToString(dvgDisposition.Rows(e.RowIndex).Cells("Disposition Type").Value)
            If yr <= 0 OrElse String.IsNullOrWhiteSpace(disp) Then Exit Sub

            ' If combo is ALL, and row has RAB column, use it
            If orgCode = "" AndAlso dvgDisposition.Columns.Contains("RAB") Then
                orgCode = Convert.ToString(dvgDisposition.Rows(e.RowIndex).Cells("RAB").Value).Trim()
            End If

            Dim dtDetails As DataTable = GetDispositionCaseDetails(orgCode, yr, disp, dateFrom, dateToExclusive)
            ShowDataGridPopup(dtDetails, $"Cases | {orgCode} | {yr} | {disp}")
            Exit Sub
        End If

        ' --- ARBITER GRID: AUpdated / ATotal cases ---
        If String.Equals(header, "AUpdated", StringComparison.OrdinalIgnoreCase) OrElse
       String.Equals(header, "ATotal cases", StringComparison.OrdinalIgnoreCase) Then

            Dim rabRow As String = ""
            If dvgDisposition.Columns.Contains("RAB") Then
                rabRow = Convert.ToString(dvgDisposition.Rows(e.RowIndex).Cells("RAB").Value).Trim()
            End If

            ' If combo is ALL, drilldown should follow the row's RAB
            If orgCode = "" Then orgCode = rabRow
            If orgCode = "" Then Exit Sub

            Dim fullName As String = Convert.ToString(dvgDisposition.Rows(e.RowIndex).Cells("Full Name").Value).Trim()
            If fullName = "" Then Exit Sub

            ' Prefer ID if available (from your LoadDispositionArbiterCount fix)
            Dim arbiterUserId As Integer = 0
            If dvgDisposition.Columns.Contains("ArbiterUserId") Then
                Integer.TryParse(Convert.ToString(dvgDisposition.Rows(e.RowIndex).Cells("ArbiterUserId").Value), arbiterUserId)
            End If

            Dim dt As DataTable
            If String.Equals(header, "AUpdated", StringComparison.OrdinalIgnoreCase) Then
                dt = GetArbiterUpdatedDetails(arbiterUserId, fullName, orgCode, dateFrom, dateToExclusive)
                ShowDataGridPopup(dt, $"Updated Details | {orgCode} | {fullName}")
            Else
                dt = GetArbiterTotalCasesDetails(arbiterUserId, fullName, orgCode, dateFrom, dateToExclusive)
                ShowDataGridPopup(dt, $"Total Cases | {orgCode} | {fullName}")
            End If

            Exit Sub
        End If

        ' --- RAB DOCKET TYPE GRID: Updated / Total cases ---
        If String.Equals(header, "Updated", StringComparison.OrdinalIgnoreCase) OrElse
       String.Equals(header, "Total cases", StringComparison.OrdinalIgnoreCase) Then

            Dim rab As String = Convert.ToString(dvgDisposition.Rows(e.RowIndex).Cells("RAB").Value).Trim()
            Dim docketType As String = Convert.ToString(dvgDisposition.Rows(e.RowIndex).Cells("Docket Type").Value).Trim()
            If rab = "" OrElse docketType = "" Then Exit Sub

            Dim dt As DataTable
            If String.Equals(header, "Updated", StringComparison.OrdinalIgnoreCase) Then
                dt = GetUpdatedDocketDetails(rab, docketType, dateFrom, dateToExclusive)
                ShowDataGridPopup(dt, $"Updated Details | {rab} | {docketType}")
            Else
                dt = GetTotalCaseDetails(rab, docketType, dateFrom, dateToExclusive)
                ShowDataGridPopup(dt, $"Total Case Details | {rab} | {docketType}")
            End If

            Exit Sub
        End If
    End Sub

    Private Function GetDispositionCaseDetails(orgCode As String,
                                           yr As Integer,
                                           dispType As String,
                                           dateFrom As DateTime,
                                           dateToExclusive As DateTime) As DataTable

        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            Throw New Exception("Connection string is not set.")
        End If

        If yr <= 0 Then
            Throw New Exception("Year is required.")
        End If

        If String.IsNullOrWhiteSpace(dispType) Then
            Throw New Exception("Disposition type is required.")
        End If

        Dim orgFilter As String = If(orgCode, "").Trim()
        If orgFilter.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgFilter = ""
        orgFilter = orgFilter.ToUpperInvariant()

        Dim sql As String =
"SELECT DISTINCT
    d.docket_id AS `Docket ID`,
    d.docket_number AS `Docket Number`,
    IFNULL(tg.docket_tag_names, '') AS `Docket Tag`,
    DATE_FORMAT(d.created_date, '%Y-%m-%d %H:%i:%s') AS `Created Date`,
    c.case_title AS `Case Title`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IFNULL(u.mname,''))) AS `Labor Arbiter`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition Type`,
    dd.no_of_males AS `No. of Males`,
    dd.no_of_females AS `No. of Females`,
    dd.won_by AS `Won By`,
    dd.amount_awarded AS `Amount Awarded`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id
JOIN ects_core.users u
    ON u.user_id = c.process_by

LEFT JOIN (
    SELECT
        dt.docket_id,
        GROUP_CONCAT(
            DISTINCT UPPER(TRIM(pdtg.docket_tag_name))
            ORDER BY UPPER(TRIM(pdtg.docket_tag_name))  
            SEPARATOR ' / '
        ) AS docket_tag_names
    FROM ects.docket_tags dt
    JOIN ects.param_docket_tags pdtg
        ON pdtg.docket_tag_id = dt.docket_tag_id
    WHERE dt.docket_tag_id NOT IN (9,10,11)
    GROUP BY dt.docket_id
) tg
    ON tg.docket_id = d.docket_id

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    JOIN (
        SELECT docket_id, MAX(disposition_id) AS disposition_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) xm
      ON bb.docket_id = xm.docket_id
     AND bb.disposition_id = xm.disposition_id
) dd
    ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
    AND c.case_type_code = 'CASE'
    AND c.process_by IS NOT NULL
    AND YEAR(c.filed_date) = @YearClicked
    AND IFNULL(pdt.disposition_type, 'Pending') = @DispType
    AND c.filed_date >= @DateFrom
    AND c.filed_date < @DateToExclusive
    {RAB_MODULE_FILTER}

ORDER BY d.created_date DESC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand()

            cmd.Connection = conn

            Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
            Dim rabModuleClause As String = ""
            AddRABListParameters(cmd, allowedRABs, rabModuleClause)

            sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
            cmd.CommandText = sql

            cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgFilter
            cmd.Parameters.Add("@YearClicked", MySqlDbType.Int32).Value = yr
            cmd.Parameters.Add("@DispType", MySqlDbType.VarChar).Value = dispType.Trim()
            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function

    Private Function GetLaborContractCaseDetails1(orgCode As String,
                                              arbiterId As Integer,
                                              tagId As Integer,
                                              dateFrom As DateTime,
                                              dateToExclusive As DateTime) As DataTable

        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            Throw New Exception("Connection string is not set.")
        End If

        If arbiterId <= 0 Then
            Throw New Exception("ArbiterId is required.")
        End If

        If tagId <= 0 Then
            Throw New Exception("TagId is required.")
        End If

        Dim orgFilter As String = If(orgCode, "").Trim()
        If orgFilter.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgFilter = ""
        orgFilter = orgFilter.ToUpperInvariant()

        Dim sql As String =
"SELECT
    d.org_code AS `RAB`,
    UPPER(CONCAT(
        eu.lname, ', ', eu.fname,
        IF(eu.mname IS NULL OR eu.mname = '', '', CONCAT(' ', eu.mname))
    )) AS `Arbiter`,
    d.docket_number AS `Docket No`,
    c.case_id AS `Case ID`,
    c.case_title AS `Case Title`,
    DATE_FORMAT(d.created_date, '%Y-%m-%d %H:%i:%s') AS `Created Date`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Filed Date`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Status`
FROM ects.cases c
JOIN ects.dockets d
    ON c.docket_id = d.docket_id

LEFT JOIN ects_core.users eu
    ON eu.user_id = c.process_by

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    INNER JOIN (
        SELECT docket_id, MAX(disposition_id) AS MaxID
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) xm
      ON bb.docket_id = xm.docket_id
     AND bb.disposition_id = xm.MaxID
) dd
    ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    c.case_type_code = 'CASE'
    AND c.process_by IS NOT NULL
    AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
    AND c.process_by = @ArbiterId
    AND c.filed_date >= @DateFrom
    AND c.filed_date < @DateToExclusive
    AND EXISTS (
        SELECT 1
        FROM ects.docket_tags dt
        WHERE dt.docket_id = d.docket_id
          AND dt.docket_tag_id = @TagId
    )
    {RAB_MODULE_FILTER}

ORDER BY d.created_date DESC;"

        Dim dtResult As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand()

            cmd.Connection = conn

            Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
            Dim rabModuleClause As String = ""
            AddRABListParameters(cmd, allowedRABs, rabModuleClause)

            sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
            cmd.CommandText = sql

            cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgFilter
            cmd.Parameters.Add("@ArbiterId", MySqlDbType.Int32).Value = arbiterId
            cmd.Parameters.Add("@TagId", MySqlDbType.Int32).Value = tagId
            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dtResult)
            End Using
        End Using

        Return dtResult
    End Function

    Private Function GetArbiterUpdatedDetails(arbiterUserId As Integer,
                                         fullName As String,
                                         orgCode As String,
                                         dateFrom As DateTime,
                                         dateToExclusive As DateTime) As DataTable

        Dim sql As String =
"SELECT DISTINCT
    d.docket_number AS `Docket Number`,
    DATE_FORMAT(d.created_date, '%Y-%m-%d %H:%i:%s') AS `Created Date`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Date Filed`,
    DATE_FORMAT(dd.date_disposed, '%Y-%m-%d %H:%i:%s') AS `Date Disposed`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Status`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IFNULL(u.mname,''))) AS `Labor Arbiter`,
    dd.won_by AS `Won By`,
    dd.amount_awarded AS `Amount Awarded`
FROM ects.cases c
JOIN ects.dockets d
  ON d.docket_id = c.docket_id

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    JOIN (
        SELECT docket_id, MAX(disposition_id) AS disposition_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) xm
      ON bb.docket_id = xm.docket_id
     AND bb.disposition_id = xm.disposition_id
) dd
  ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
  ON pdt.disposition_type_id = dd.disposition_type_id

JOIN ects_core.users u
  ON u.user_id = c.process_by

JOIN ects_core.user_roles ur
  ON ur.user_id = u.user_id

WHERE
    c.case_type_code = 'CASE'
    AND c.process_by IS NOT NULL
    AND ur.role_code = 'LABOR_ARBITER'
    AND u.status = 'STATUS_ACTIVE'
    AND d.org_code = @OrgCode

    -- AUpdated logic from your summary
    AND c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToExclusive
    AND dd.date_disposed IS NOT NULL

    -- Arbiter filter: prefer ID, else robust name match
    AND (
        (@ArbiterUserId <> 0 AND c.process_by = @ArbiterUserId)
        OR
        (@ArbiterUserId = 0 AND UPPER(TRIM(CONCAT(u.lname, ', ', u.fname))) = UPPER(TRIM(@FullName)))
    )

ORDER BY dd.date_disposed DESC, d.created_date DESC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode
            cmd.Parameters.Add("@ArbiterUserId", MySqlDbType.Int32).Value = arbiterUserId
            cmd.Parameters.Add("@FullName", MySqlDbType.VarChar).Value = fullName
            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function

    Private Function GetArbiterTotalCasesDetails(arbiterUserId As Integer,
                                            fullName As String,
                                            orgCode As String,
                                            dateFrom As DateTime,
                                            dateToExclusive As DateTime) As DataTable

        Dim sql As String =
"SELECT DISTINCT
    d.docket_number AS `Docket Number`,
    DATE_FORMAT(d.created_date, '%Y-%m-%d %H:%i:%s') AS `Created Date`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Date Filed`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Status`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IFNULL(u.mname,''))) AS `Labor Arbiter`,
    dd.won_by AS `Won By`,
    dd.amount_awarded AS `Amount Awarded`
FROM ects.cases c
JOIN ects.dockets d
  ON d.docket_id = c.docket_id

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    JOIN (
        SELECT docket_id, MAX(disposition_id) AS disposition_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) xm
      ON bb.docket_id = xm.docket_id
     AND bb.disposition_id = xm.disposition_id
) dd
  ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
  ON pdt.disposition_type_id = dd.disposition_type_id

JOIN ects_core.users u
  ON u.user_id = c.process_by
JOIN ects_core.user_roles ur
  ON ur.user_id = u.user_id

WHERE
    c.case_type_code = 'CASE'
    AND c.process_by IS NOT NULL
    AND ur.role_code = 'LABOR_ARBITER'
    AND u.status = 'STATUS_ACTIVE'
    AND d.org_code = @OrgCode

    -- TotalCases logic from your summary
    AND c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToExclusive

    AND (
        (@ArbiterUserId <> 0 AND c.process_by = @ArbiterUserId)
        OR
        (@ArbiterUserId = 0 AND UPPER(TRIM(CONCAT(u.lname, ', ', u.fname))) = UPPER(TRIM(@FullName)))
    )

ORDER BY d.created_date DESC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode
            cmd.Parameters.Add("@ArbiterUserId", MySqlDbType.Int32).Value = arbiterUserId
            cmd.Parameters.Add("@FullName", MySqlDbType.VarChar).Value = fullName
            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function


    Private Sub ComboBoxes_DrawItem(sender As Object, e As DrawItemEventArgs) _
    Handles cmbOtherRAB.DrawItem

        ' Always draw the background first
        e.DrawBackground()

        ' Cast sender explicitly to the WinForms ComboBox type
        Dim cb As System.Windows.Forms.ComboBox = DirectCast(sender, System.Windows.Forms.ComboBox)

        ' If no valid item index, just exit
        If e.Index < 0 Then
            Return
        End If

        ' Get the display text for this item
        Dim text As String = cb.GetItemText(cb.Items(e.Index))

        ' Center the text horizontally and vertically
        Dim flags As TextFormatFlags =
            TextFormatFlags.HorizontalCenter Or
            TextFormatFlags.VerticalCenter Or
            TextFormatFlags.SingleLine

        TextRenderer.DrawText(e.Graphics, text, cb.Font, e.Bounds, cb.ForeColor, flags)

        ' Draw focus rectangle if needed
        e.DrawFocusRectangle()
    End Sub



    Private Sub DataGridView1_TotalCases_CellClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        Dim col = dvgDisposition.Columns(e.ColumnIndex)
        If col Is Nothing OrElse Not String.Equals(col.HeaderText, "Updated", StringComparison.OrdinalIgnoreCase) Then Exit Sub

        ' If updated = 0, do nothing
        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(dvgDisposition.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        ' Read row filters
        Dim rab As String = Convert.ToString(dvgDisposition.Rows(e.RowIndex).Cells("RAB").Value).Trim()
        Dim docketType As String = Convert.ToString(dvgDisposition.Rows(e.RowIndex).Cells("Docket Type").Value).Trim()

        If rab = "" OrElse docketType = "" Then Exit Sub

        ' --- Date range from DateTimePickers ---
        Dim dateFrom As Date = dtpDispositionFROM.Value.Date
        Dim dateTo As Date = dtpDispositionTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("Invalid date range.", "Invalid Filters",
                    MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        ' Inclusive TO-day handling
        Dim dateToExclusive As Date = dateTo.AddDays(1)

        Dim dt As DataTable = GetUpdatedDocketDetails(rab, docketType, dateFrom, dateToExclusive)

        ShowDataGridPopup(dt, $"Updated Details | {rab} | {docketType}")
    End Sub


    Private Function GetUpdatedDocketDetails(rab As String,
                                        docketType As String,
                                        dateFrom As DateTime,
                                        dateToExclusive As DateTime) As DataTable

        Dim sql As String =
"SELECT DISTINCT
    d.docket_number AS `Docket Number`,
    DATE_FORMAT(d.created_date, '%Y-%m-%d %H:%i:%s') AS `Created Date`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IFNULL(u.mname,''))) AS `Arbiter`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Status`,
    dd.won_by AS `Won By`,
    dd.amount_awarded AS `Amount Awarded`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id

LEFT JOIN ects_core.users u
    ON u.user_id = c.process_by

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    INNER JOIN (
        SELECT docket_id, MAX(disposition_id) AS disposition_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) xm
        ON bb.docket_id = xm.docket_id
       AND bb.disposition_id = xm.disposition_id
) dd
    ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    c.process_by IS NOT NULL
    AND c.case_type_code = 'CASE'
    AND d.org_code = @RAB
    AND d.docket_type_code = @DocketType
    AND dd.date_disposed IS NOT NULL
    AND c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToExclusive
ORDER BY d.created_date DESC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.Add("@RAB", MySqlDbType.VarChar).Value = rab
            cmd.Parameters.Add("@DocketType", MySqlDbType.VarChar).Value = docketType
            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function

    Private Sub DataGridView1_Updated_CellClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        Dim clickedHeader As String = dvgDisposition.Columns(e.ColumnIndex).HeaderText

        If clickedHeader <> "Updated" AndAlso clickedHeader <> "Total cases" Then Exit Sub

        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(dvgDisposition.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        Dim rab As String = Convert.ToString(dvgDisposition.Rows(e.RowIndex).Cells("RAB").Value).Trim()
        Dim docketType As String = Convert.ToString(dvgDisposition.Rows(e.RowIndex).Cells("Docket Type").Value).Trim()
        If rab = "" OrElse docketType = "" Then Exit Sub

        ' --- Date range from DateTimePickers ---
        Dim dateFrom As Date = dtpDispositionFROM.Value.Date
        Dim dateTo As Date = dtpDispositionTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("Invalid date range.", "Invalid Filters",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dateToExclusive As Date = dateTo.AddDays(1)

        Dim dt As DataTable

        If clickedHeader = "Updated" Then
            dt = GetUpdatedDocketDetails(rab, docketType, dateFrom, dateToExclusive)
            ShowDataGridPopup(dt, $"Updated Details | {rab} | {docketType}")
        Else
            dt = GetTotalCaseDetails(rab, docketType, dateFrom, dateToExclusive)
            ShowDataGridPopup(dt, $"Total Case Details | {rab} | {docketType}")
        End If
    End Sub

    Private Function GetTotalCaseDetails(rab As String,
                                    docketType As String,
                                    dateFrom As DateTime,
                                    dateToExclusive As DateTime) As DataTable

        Dim sql As String =
"SELECT DISTINCT
    d.docket_number AS `Docket Number`,
    DATE_FORMAT(d.created_date, '%Y-%m-%d %H:%i:%s') AS `Created Date`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IFNULL(u.mname,''))) AS `Arbiter`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Status`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id

LEFT JOIN ects_core.users u
    ON u.user_id = c.process_by

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition AS bb
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MaxDate
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) xm
        ON bb.docket_id = xm.docket_id
       AND bb.disposition_id = xm.MaxDate
) AS dd
    ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    c.process_by IS NOT NULL
    AND c.case_type_code = 'CASE'
    AND d.org_code = @RAB
    AND d.docket_type_code = @DocketType
    AND c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToExclusive
ORDER BY d.created_date DESC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.Add("@RAB", MySqlDbType.VarChar).Value = rab
            cmd.Parameters.Add("@DocketType", MySqlDbType.VarChar).Value = docketType
            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function

    Private Sub dvgSBLB_CellClick_Main(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub
        If dvgSeabasedLandbased.DataSource Is Nothing Then Exit Sub

        Dim mode As String = Convert.ToString(dvgSeabasedLandbased.Tag)
        Dim clickedHeader As String = Convert.ToString(dvgSeabasedLandbased.Columns(e.ColumnIndex).HeaderText).Trim()

        Dim deployCode As String = ""

        If String.Equals(mode, "DISPOSITION", StringComparison.OrdinalIgnoreCase) Then
            If String.Equals(clickedHeader, "ASeabased", StringComparison.OrdinalIgnoreCase) Then
                deployCode = "SB"
            ElseIf String.Equals(clickedHeader, "ALandbased", StringComparison.OrdinalIgnoreCase) Then
                deployCode = "LB"
            Else
                Exit Sub
            End If
        Else
            ' COUNT mode (Seabased/Landbased)
            If String.Equals(clickedHeader, "Seabased", StringComparison.OrdinalIgnoreCase) Then
                deployCode = "SB"
            ElseIf String.Equals(clickedHeader, "Landbased", StringComparison.OrdinalIgnoreCase) Then
                deployCode = "LB"
            Else
                Exit Sub
            End If
        End If

        ' Count check
        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(dvgSeabasedLandbased.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        ' Read RAB
        Dim rab As String = ""
        If dvgSeabasedLandbased.Columns.Contains("RAB") Then
            rab = Convert.ToString(dvgSeabasedLandbased.Rows(e.RowIndex).Cells("RAB").Value).Trim()
        End If
        If rab = "" Then Exit Sub

        ' ArbiterId only for DISPOSITION mode
        Dim arbiterId As Integer = 0
        If String.Equals(mode, "DISPOSITION", StringComparison.OrdinalIgnoreCase) Then
            If dvgSeabasedLandbased.Columns.Contains("ArbiterId") Then
                Integer.TryParse(Convert.ToString(dvgSeabasedLandbased.Rows(e.RowIndex).Cells("ArbiterId").Value), arbiterId)
            End If
            If arbiterId <= 0 Then
                MessageBox.Show("ArbiterId is missing from the result. Add ArbiterId in the SELECT (hidden column).",
                            "Missing ArbiterId", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Exit Sub
            End If
        End If

        ' --- Date filters from DateTimePickers ---
        Dim dateFrom As Date = dtpSBLBFROM.Value.Date
        Dim dateTo As Date = dtpSBLBTO.Value.Date
        If dateTo < dateFrom Then
            MessageBox.Show("Invalid date range.", "Invalid Filters",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        ' Make TO inclusive (if filed_date has time)
        Dim dateToInclusive As Date = dateTo.AddDays(1)

        Dim dtDetails As DataTable

        If String.Equals(mode, "DISPOSITION", StringComparison.OrdinalIgnoreCase) Then
            dtDetails = GetSeaLandDispositionDetailsByArbiter(rab, arbiterId, deployCode, dateFrom, dateToInclusive)
            ShowDataGridPopup(dtDetails, $"OFW {clickedHeader} | {rab}")
        Else
            dtDetails = GetSeaLandDetailsByRAB(rab, deployCode, dateFrom, dateToInclusive)
            ShowDataGridPopup(dtDetails, $"OFW {clickedHeader} | {rab}")
        End If
    End Sub


    Private Function GetSeaLandDetailsByRAB(
    rab As String,
    deployCode As String, ' SB / LB
    dateFrom As Date,
    dateToInclusive As Date
) As DataTable

        Dim sql As String =
"SELECT DISTINCT
    d.docket_number AS `Docket Number`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IFNULL(u.mname,''))) AS `Arbiter`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Created Date`,
    pe.deploy_nature_code AS `Deployment Nature Code`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Status`
FROM ects.cases c
JOIN ects.dockets d
  ON d.docket_id = c.docket_id
JOIN ects_core.users u
  ON u.user_id = c.process_by

JOIN ects.case_parties cp
  ON cp.case_id = c.case_id
 AND cp.case_party_type LIKE 'P%'

JOIN ects.party_employments pe
  ON pe.party_id = cp.party_id
 AND pe.deploy_nature_code = @DeployCode

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    JOIN (
        SELECT docket_id, MAX(disposition_id) AS max_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
      ON x.docket_id = bb.docket_id
     AND x.max_id    = bb.disposition_id
) dd
  ON dd.docket_id = d.docket_id
LEFT JOIN ects.param_disposition_types pdt
  ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    d.org_code = @RAB
    AND c.case_type_code = 'CASE'
    AND c.process_by IS NOT NULL
    AND c.employment_type_flag = 'OFW'
    AND c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToInclusive
ORDER BY d.docket_number;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.Add("@RAB", MySqlDbType.VarChar).Value = rab
            cmd.Parameters.Add("@DeployCode", MySqlDbType.VarChar).Value = deployCode
            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToInclusive", MySqlDbType.DateTime).Value = dateToInclusive

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function

    Private Function GetSeaLandDispositionDetailsByArbiter(
    rab As String,
    arbiterId As Integer,
    deployCode As String, ' SB/LB
    dateFrom As Date,
    dateToInclusive As Date
) As DataTable

        Dim sql As String =
"SELECT DISTINCT
    d.docket_number AS `Docket Number`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Created Date`,
    pe.deploy_nature_code AS `Deployment Nature Code`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Status`
FROM ects.cases c
JOIN ects.dockets d
  ON d.docket_id = c.docket_id

JOIN ects.case_parties cp
  ON cp.case_id = c.case_id
 AND cp.case_party_type LIKE 'P%'

JOIN ects.party_employments pe
  ON pe.party_id = cp.party_id
 AND pe.deploy_nature_code = @DeployCode

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    JOIN (
        SELECT docket_id, MAX(disposition_id) AS max_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
      ON x.docket_id = bb.docket_id
     AND x.max_id    = bb.disposition_id
) dd
  ON dd.docket_id = d.docket_id
LEFT JOIN ects.param_disposition_types pdt
  ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    d.org_code = @RAB
    AND c.case_type_code = 'CASE'
    AND c.process_by IS NOT NULL
    AND c.process_by = @ArbiterId
    AND c.employment_type_flag = 'OFW'
    AND c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToInclusive
ORDER BY d.docket_number;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.Add("@RAB", MySqlDbType.VarChar).Value = rab
            cmd.Parameters.Add("@ArbiterId", MySqlDbType.Int32).Value = arbiterId
            cmd.Parameters.Add("@DeployCode", MySqlDbType.VarChar).Value = deployCode
            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToInclusive", MySqlDbType.DateTime).Value = dateToInclusive

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function


    '=========================================================
    ' 3) MAKE CELLS LOOK/BEHAVE CLICKABLE (optional but recommended)
    '    Call after setting DataSource (inside btnSeaCount_Click)
    '=========================================================
    Private Sub MakeSeaLandColumnsClickable()
        If dvgSeabasedLandbased Is Nothing OrElse dvgSeabasedLandbased.Columns.Count = 0 Then Exit Sub

        For Each colName In New String() {"Seabased", "Landbased"}
            If dvgSeabasedLandbased.Columns.Contains(colName) Then
                dvgSeabasedLandbased.Columns(colName).DefaultCellStyle.ForeColor = Color.Blue
                dvgSeabasedLandbased.Columns(colName).DefaultCellStyle.Font =
                New Font(dvgSeabasedLandbased.Font, FontStyle.Underline)
            End If
        Next

        dvgSeabasedLandbased.Cursor = Cursors.Hand
    End Sub

    Private Sub MakeSeaLandDispositionColumnsClickable()
        If dvgSeabasedLandbased Is Nothing OrElse dvgSeabasedLandbased.Columns.Count = 0 Then Exit Sub

        For Each colName In New String() {"ASeabased", "ALandbased"}
            If dvgSeabasedLandbased.Columns.Contains(colName) Then
                dvgSeabasedLandbased.Columns(colName).DefaultCellStyle.ForeColor = Color.Blue
                dvgSeabasedLandbased.Columns(colName).DefaultCellStyle.Font =
                New Font(dvgSeabasedLandbased.Font, FontStyle.Underline)
            End If
        Next

        dvgSeabasedLandbased.Cursor = Cursors.Hand
    End Sub

    Private Function GetCellValueByHeader(dgv As DataGridView, rowIndex As Integer, headerText As String) As Object
        Dim col = dgv.Columns.Cast(Of DataGridViewColumn)().
        FirstOrDefault(Function(c) String.Equals(c.HeaderText.Trim(),
                                                 headerText.Trim(),
                                                 StringComparison.OrdinalIgnoreCase))

        If col Is Nothing Then Return Nothing
        Return dgv.Rows(rowIndex).Cells(col.Index).Value
    End Function

    Private Sub dvgConstruction_CaseCounts_CellClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        Dim grid = DirectCast(sender, DataGridView)
        Dim clickedCol = grid.Columns(e.ColumnIndex)

        Dim isTotalClicked As Boolean =
        String.Equals(clickedCol.Name, "TotalDocketCases", StringComparison.OrdinalIgnoreCase) OrElse
        String.Equals(clickedCol.DataPropertyName, "TotalDocketCases", StringComparison.OrdinalIgnoreCase) OrElse
        String.Equals(clickedCol.HeaderText, "TotalDocketCases", StringComparison.OrdinalIgnoreCase)

        Dim isATotalClicked As Boolean =
        String.Equals(clickedCol.Name, "ATotalDocketCases", StringComparison.OrdinalIgnoreCase) OrElse
        String.Equals(clickedCol.DataPropertyName, "ATotalDocketCases", StringComparison.OrdinalIgnoreCase) OrElse
        String.Equals(clickedCol.HeaderText, "ATotalDocketCases", StringComparison.OrdinalIgnoreCase)

        If Not isTotalClicked AndAlso Not isATotalClicked Then Exit Sub

        Dim rab As String = ""
        If grid.Columns.Contains("RAB") Then
            rab = Convert.ToString(grid.Rows(e.RowIndex).Cells("RAB").Value).Trim()
        End If
        If String.IsNullOrWhiteSpace(rab) Then Exit Sub

        Dim dateFrom As DateTime = dtpIndustryClassFROM.Value.Date
        Dim dateToExclusive As DateTime = dtpIndustryClassTO.Value.Date.AddDays(1)
        If dateToExclusive <= dateFrom Then Exit Sub

        Dim dt As DataTable

        If isATotalClicked Then
            Dim arbiterId As Integer = 0
            If grid.Columns.Contains("ArbiterId") Then
                Integer.TryParse(Convert.ToString(grid.Rows(e.RowIndex).Cells("ArbiterId").Value), arbiterId)
            End If
            If arbiterId <= 0 Then Exit Sub

            dt = GetIndustryRABCaseDetails_ByArbiterId(rab, arbiterId, GetSelectedIndustryId(), dateFrom, dateToExclusive)
            ShowDataGridPopup(dt, $"Industry Cases | {rab} | ArbiterID={arbiterId}")

        Else
            Dim industryId As Integer = 0
            If grid.Columns.Contains("IndustryId") Then
                Integer.TryParse(Convert.ToString(grid.Rows(e.RowIndex).Cells("IndustryId").Value), industryId)
            End If
            If industryId <= 0 Then Exit Sub

            dt = GetIndustryRABCaseDetails(rab, industryId, dateFrom, dateToExclusive)
            ShowDataGridPopup(dt, $"Industry Cases | {rab} | IndustryID={industryId}")
        End If
    End Sub


    ' ============================
    ' 3) DETAILS QUERY FUNCTION
    '    (Docket Number | Arbiter | Date Created | Status)
    ' ============================
    Private Function GetIndustryRABCaseDetails(rab As String,
                                           industryId As Integer,
                                           dateFrom As DateTime,
                                           dateToExclusive As DateTime) As DataTable

        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            Throw New Exception("Connection string is not set.")
        End If

        If industryId <= 0 Then
            Throw New Exception("IndustryId is required.")
        End If

        Dim rabFilter As String = If(rab, "").Trim()
        If rabFilter.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then rabFilter = ""
        rabFilter = rabFilter.ToUpperInvariant()

        Dim sql As String =
"SELECT DISTINCT
    d.org_code AS `RAB`,
    d.docket_number AS `Docket Number`,
    c.case_id AS `Case ID`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Filed Date`,
    pic.industry_classification_name AS `Industry Class`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IFNULL(u.mname,''))) AS `Labor Arbiter`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`,
    IFNULL(dd.date_disposed, 'Pending') AS `Date disposed`,
    dd.amount_awarded AS `Amount awarded`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id

JOIN ects.case_parties cpC
    ON cpC.case_id = c.case_id
   AND cpC.case_party_type LIKE 'C%'

JOIN ects.party_companies pc
    ON pc.party_id = cpC.party_id

JOIN ects.param_industry_classifications pic
    ON pic.industry_classification_id = pc.industry_classification_id

LEFT JOIN ects_core.users u
    ON u.user_id = c.process_by

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MinID
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
        ON x.docket_id = bb.docket_id
       AND x.MinID    = bb.disposition_id
) dd
    ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    c.case_type_code = 'CASE'
    AND (@RAB = '' OR UPPER(TRIM(d.org_code)) = @RAB)
    AND pc.industry_classification_id = @IndustryId
    AND c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToExclusive
    {RAB_MODULE_FILTER}

ORDER BY c.filed_date ASC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand()

            cmd.Connection = conn

            Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
            Dim rabModuleClause As String = ""
            AddRABListParameters(cmd, allowedRABs, rabModuleClause)

            sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
            cmd.CommandText = sql

            cmd.Parameters.Add("@RAB", MySqlDbType.VarChar).Value = rabFilter
            cmd.Parameters.Add("@IndustryId", MySqlDbType.Int32).Value = industryId
            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function

    Private Function GetIndustryRABCaseDetails_ByArbiterId(rab As String,
                                                       arbiterId As Integer,
                                                       industryId As Integer,
                                                       dateFrom As DateTime,
                                                       dateToExclusive As DateTime) As DataTable

        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            Throw New Exception("Connection string is not set.")
        End If

        If arbiterId <= 0 Then
            Throw New Exception("ArbiterId is required.")
        End If

        Dim rabFilter As String = If(rab, "").Trim()
        If rabFilter.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then rabFilter = ""
        rabFilter = rabFilter.ToUpperInvariant()

        Dim sql As String =
"SELECT DISTINCT
    d.org_code AS `RAB`,
    d.docket_number AS `Docket Number`,
    c.case_id AS `Case ID`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Filed Date`,
    pic.industry_classification_name AS `Industry Class`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IFNULL(u.mname,''))) AS `Labor Arbiter`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`,
    IFNULL(dd.date_disposed, 'Pending') AS `Date disposed`,
    dd.amount_awarded AS `Amount awarded`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id

JOIN ects.case_parties cpC
    ON cpC.case_id = c.case_id
   AND cpC.case_party_type LIKE 'C%'

JOIN ects.party_companies pc
    ON pc.party_id = cpC.party_id

JOIN ects.param_industry_classifications pic
    ON pic.industry_classification_id = pc.industry_classification_id

JOIN ects_core.users u
    ON u.user_id = c.process_by

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MinID
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
        ON x.docket_id = bb.docket_id
       AND x.MinID    = bb.disposition_id
) dd
    ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    c.case_type_code = 'CASE'
    AND (@RAB = '' OR UPPER(TRIM(d.org_code)) = @RAB)
    AND u.user_id = @ArbiterId
    AND (@IndustryId = 0 OR pc.industry_classification_id = @IndustryId)
    AND c.filed_date >= @DateFrom
    AND c.filed_date < @DateToExclusive
    {RAB_MODULE_FILTER}

ORDER BY c.filed_date ASC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand()

            cmd.Connection = conn

            Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
            Dim rabModuleClause As String = ""
            AddRABListParameters(cmd, allowedRABs, rabModuleClause)

            sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
            cmd.CommandText = sql

            cmd.Parameters.Add("@RAB", MySqlDbType.VarChar).Value = rabFilter
            cmd.Parameters.Add("@ArbiterId", MySqlDbType.Int32).Value = arbiterId
            cmd.Parameters.Add("@IndustryId", MySqlDbType.Int32).Value = industryId
            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function
    Private Function GetSelectedOrgCode() As String
        If cmbIndustryRAB Is Nothing Then Return ""
        If cmbIndustryRAB.Items IsNot Nothing AndAlso cmbIndustryRAB.Items.Count = 0 Then Return ""
        Dim t As String = If(cmbIndustryRAB.Text, "").Trim()
        If String.IsNullOrWhiteSpace(t) Then Return ""
        Return t
    End Function

    Private Function GetSelectedIndustryId() As Integer
        If cmbIndustryClass Is Nothing Then Return 0
        If cmbIndustryClass.Items IsNot Nothing AndAlso cmbIndustryClass.Items.Count = 0 Then Return 0

        ' If nothing selected or text is blank -> ALL industries
        Dim txt As String = If(cmbIndustryClass.Text, "").Trim()
        If String.IsNullOrWhiteSpace(txt) Then Return 0

        ' Preferred: SelectedValue is the ID
        Dim id As Integer = 0
        If cmbIndustryClass.SelectedValue IsNot Nothing AndAlso Integer.TryParse(cmbIndustryClass.SelectedValue.ToString(), id) Then
            Return id
        End If

        ' Fallback: if the text itself is numeric
        If Integer.TryParse(txt, id) Then Return id

        ' Otherwise no safe ID (treat as ALL)
        Return 0
    End Function

    Private Sub dvgConstruction_NoCases_CellClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        Dim grid = DirectCast(sender, DataGridView)
        Dim col = grid.Columns(e.ColumnIndex)

        ' Trigger only when clicking "No of Cases"
        Dim isNoCases As Boolean =
        String.Equals(col.HeaderText, "No of Cases", StringComparison.OrdinalIgnoreCase) OrElse
        String.Equals(col.Name, "No of Cases", StringComparison.OrdinalIgnoreCase) OrElse
        String.Equals(col.DataPropertyName, "No of Cases", StringComparison.OrdinalIgnoreCase) OrElse
        String.Equals(col.DataPropertyName, "No_of_Cases", StringComparison.OrdinalIgnoreCase)

        If Not isNoCases Then Exit Sub

        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(grid.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        ' ✅ Get values from the clicked row
        Dim rab As String = Convert.ToString(grid.Rows(e.RowIndex).Cells("RAB").Value).Trim()
        Dim industry As String = Convert.ToString(grid.Rows(e.RowIndex).Cells("Industry Class").Value).Trim()

        If String.IsNullOrWhiteSpace(rab) Then Exit Sub
        If String.IsNullOrWhiteSpace(industry) Then Exit Sub

        ' --- Date range from DateTimePickers ---
        Dim dateFrom As DateTime = dtpIndustryClassFROM.Value.Date
        Dim dateTo As DateTime = dtpIndustryClassTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("Invalid date range (TO earlier than FROM).",
                        "Invalid Filters", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dateToExclusive As DateTime = dateTo.AddDays(1)

        ' If you still want the combobox to further narrow (optional):
        Dim orgFilter As String = If(cmbIndustryRAB?.Text, "").Trim()
        If orgFilter.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgFilter = ""

        ' ✅ Use row RAB as the main filter; allow combobox ALL or same RAB
        ' If combobox has a specific RAB different from the row, you can honor combobox or ignore it.
        ' Here: honor row first.
        Dim dtDetails As DataTable = GetConstructionCaseDetails_ByRabIndustry(rab, industry, dateFrom, dateToExclusive)

        ShowDataGridPopup(dtDetails, $"Cases | {rab} | {industry}")
    End Sub

    Private Function GetConstructionCaseDetails_ByRabIndustry(rab As String,
                                                          industryName As String,
                                                          dateFrom As DateTime,
                                                          dateToExclusive As DateTime) As DataTable

        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            Throw New Exception("Connection string is not set.")
        End If

        If String.IsNullOrWhiteSpace(industryName) Then
            Throw New Exception("Industry name is required.")
        End If

        Dim rabFilter As String = If(rab, "").Trim()
        If rabFilter.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then rabFilter = ""
        rabFilter = rabFilter.ToUpperInvariant()

        Dim sql As String =
"SELECT DISTINCT
    d.docket_id AS `Docket ID`,
    d.docket_number AS `Docket Number`,
    c.case_id AS `Case ID`,
    c.case_title AS `Case Title`,
    c.filed_date AS `Filed Date`,
    d.org_code AS `RAB`,
    CONCAT(u.lname, ', ', u.fname) AS `Labor Arbiter`,
    pic.industry_classification_name AS `Industry Class`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`,
    IFNULL(dd.date_disposed, 'Pending')     AS `Date disposed`,
    dd.amount_awarded                       AS `Amount awarded`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id

JOIN ects.case_parties cp
    ON cp.case_id = c.case_id
   AND cp.case_party_type LIKE 'C%'

JOIN ects.parties p
    ON p.party_id = cp.party_id

LEFT JOIN ects.party_companies pc
    ON pc.party_id = p.party_id

LEFT JOIN ects.param_industry_classifications pic
    ON pic.industry_classification_id = pc.industry_classification_id

LEFT JOIN ects_core.users u
    ON u.user_id = c.process_by

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MinID
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
        ON x.docket_id = bb.docket_id
       AND x.MinID    = bb.disposition_id
) dd
    ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    c.case_type_code = 'CASE'
    AND c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToExclusive
    AND (@RAB = '' OR UPPER(TRIM(d.org_code)) = @RAB)
    AND pic.industry_classification_name = @IndustryName
    {RAB_MODULE_FILTER}

ORDER BY d.docket_number;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand()

            cmd.Connection = conn

            Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
            Dim rabModuleClause As String = ""
            AddRABListParameters(cmd, allowedRABs, rabModuleClause)

            sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
            cmd.CommandText = sql

            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
            cmd.Parameters.Add("@RAB", MySqlDbType.VarChar).Value = rabFilter
            cmd.Parameters.Add("@IndustryName", MySqlDbType.VarChar).Value = industryName.Trim()

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function

    Private Sub dvgConstruction_Disposition_CellClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        Dim grid = DirectCast(sender, DataGridView)
        Dim col = grid.Columns(e.ColumnIndex)

        Dim isNoDisp As Boolean =
        String.Equals(col.HeaderText, "No of Disposition", StringComparison.OrdinalIgnoreCase) OrElse
        String.Equals(col.Name, "No of Disposition", StringComparison.OrdinalIgnoreCase) OrElse
        String.Equals(col.DataPropertyName, "No of Disposition", StringComparison.OrdinalIgnoreCase)

        If Not isNoDisp Then Exit Sub

        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(grid.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        Dim yr As Integer = 0
        Integer.TryParse(Convert.ToString(grid.Rows(e.RowIndex).Cells("Year").Value), yr)
        If yr <= 0 Then Exit Sub

        Dim dispType As String = Convert.ToString(grid.Rows(e.RowIndex).Cells("Disposition type").Value).Trim()
        If String.IsNullOrWhiteSpace(dispType) Then dispType = "Pending"

        Dim dateFrom As DateTime = dtpIndustryClassFROM.Value.Date
        Dim dateTo As DateTime = dtpIndustryClassTO.Value.Date
        If dateTo < dateFrom Then
            MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                        "Invalid Date Range", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If
        Dim dateToExclusive As DateTime = dateTo.AddDays(1)

        Dim dtDetails As DataTable = GetConstructionDispositionDetails(yr, dispType, dateFrom, dateToExclusive)
        ShowDataGridPopup(dtDetails, $"Disposition Details | {yr} | {dispType}")
    End Sub


    Private Function GetConstructionDispositionDetails(yr As Integer,
                                                   dispType As String,
                                                   dateFrom As DateTime,
                                                   dateToExclusive As DateTime) As DataTable

        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            Throw New Exception("Connection string is not set.")
        End If

        If String.IsNullOrWhiteSpace(dispType) Then
            Throw New Exception("Disposition type is required.")
        End If

        Dim orgCode As String = If(GetSelectedOrgCode(), "").Trim()
        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""
        orgCode = orgCode.Trim().ToUpperInvariant()

        Dim industryId As Integer = GetSelectedIndustryId() ' 0 = ALL

        Dim sql As String =
"SELECT DISTINCT
    base.docket_id AS `Docket ID`,
    base.docket_number AS `Docket Number`,
    base.org_code AS `RAB`,
    UPPER(CONCAT(u.lname, ', ', u.fname)) AS `Arbiter`,
    DATE_FORMAT(base.filed_date, '%Y-%m-%d %H:%i:%s') AS `Filed Date`,
    base.`Disposition type` AS `Disposition type`,
    IFNULL(dd.date_disposed, 'Pending') AS `Date disposed`,
    dd.amount_awarded AS `Amount awarded`
FROM (
    SELECT
        d.docket_id,
        d.docket_number,
        d.org_code,
        c.process_by,
        c.filed_date,
        IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`,
        dd.disposition_type_id
    FROM ects.cases c
    JOIN ects.dockets d
        ON d.docket_id = c.docket_id

    JOIN ects.case_parties cp
        ON cp.case_id = c.case_id
       AND cp.case_party_type LIKE 'C%'

    JOIN ects.parties p
        ON p.party_id = cp.party_id

    LEFT JOIN ects.party_companies pc
        ON pc.party_id = p.party_id

    LEFT JOIN ects.param_industry_classifications pic
        ON pic.industry_classification_id = pc.industry_classification_id

    LEFT JOIN (
        SELECT bb.*
        FROM ects.docket_disposition bb
        INNER JOIN (
            SELECT docket_id, MIN(disposition_id) AS MinID
            FROM ects.docket_disposition
            GROUP BY docket_id
        ) x
            ON x.docket_id = bb.docket_id
           AND x.MinID    = bb.disposition_id
    ) dd
        ON dd.docket_id = d.docket_id

    LEFT JOIN ects.param_disposition_types pdt
        ON pdt.disposition_type_id = dd.disposition_type_id

    WHERE
        c.case_type_code = 'CASE'
        AND c.filed_date >= @DateFrom
        AND c.filed_date <  @DateToExclusive
        AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
        AND (@IndustryId = 0 OR pc.industry_classification_id = @IndustryId)
        {RAB_MODULE_FILTER}

) base

LEFT JOIN ects_core.users u
    ON u.user_id = base.process_by

LEFT JOIN ects.docket_disposition dd
    ON dd.docket_id = base.docket_id
   AND dd.disposition_type_id = base.disposition_type_id

WHERE
    YEAR(base.filed_date) = @YearClicked
    AND base.`Disposition type` = @DispType

ORDER BY base.docket_number;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand()

            cmd.Connection = conn

            Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
            Dim rabModuleClause As String = ""
            AddRABListParametersForAlias(cmd, allowedRABs, rabModuleClause, "d.org_code")

            sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
            cmd.CommandText = sql

            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
            cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode
            cmd.Parameters.Add("@IndustryId", MySqlDbType.Int32).Value = industryId
            cmd.Parameters.Add("@YearClicked", MySqlDbType.Int32).Value = yr
            cmd.Parameters.Add("@DispType", MySqlDbType.VarChar).Value = dispType.Trim()

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function

    Private Sub LoadSPMSalaryModes()
        Dim dt As New DataTable()
        Dim sql As String = "SELECT salary_payment FROM ects.param_salary_payment_modes ORDER BY salary_payment;"

        Try
            Using con As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, con),
              da As New MySqlDataAdapter(cmd)

                con.Open()
                da.Fill(dt)
            End Using

            'VALIDATION
            If Not dt.Columns.Contains("salary_payment") Then
                Throw New Exception("Query did not return column 'salary_payment'.")
            End If

            Dim hasAll As Boolean =
            dt.AsEnumerable().Any(Function(r)
                                      Dim v As String = Convert.ToString(r("salary_payment")).Trim()
                                      Return v.Equals("ALL", StringComparison.OrdinalIgnoreCase)
                                  End Function)

            If Not hasAll Then
                Dim r As DataRow = dt.NewRow()
                r("salary_payment") = "ALL"
                dt.Rows.InsertAt(r, 0)
            End If

            cmbSPMSalaryMode.DataSource = Nothing
            cmbSPMSalaryMode.Items.Clear()

            cmbSPMSalaryMode.DisplayMember = "salary_payment"
            cmbSPMSalaryMode.ValueMember = "salary_payment"
            cmbSPMSalaryMode.DataSource = dt

            cmbSPMSalaryMode.SelectedIndex = 0

        Catch ex As Exception
            MessageBox.Show("Error loading salary modes: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub btnSPMRawData_Click(sender As Object, e As EventArgs)
        UpdateGridRowCountLabel(dvgSalaryPaymentMethod, lblSPMResults, "Viewer Results: ")
        ClearGrid(dvgSalaryPaymentMethod)

        ' --- Read FROM/TO dates from DateTimePickers ---
        Dim dateFrom As Date = dtpSPMFROM.Value.Date
        Dim dateTo As Date = dtpSPMTO.Value.Date

        ' --- Validate range ---
        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' Build date range: [DateFrom, DateToExclusive)
        ' (makes TO date inclusive even if filed_date has time)
        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' Salary payment filter (blank = ALL)
        Dim salaryPayment As String = If(cmbSPMSalaryMode?.Text, "").Trim()

        ' RAB filter (blank = ALL)
        Dim rab As String = If(cmbSPMRAB?.Text, "").Trim()
        If rab.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then rab = ""

        Dim sql As String =
"SELECT
    DISTINCT
    d.docket_number AS `Docket_number`,
    c.case_type_code AS `Case type`,
    c.case_title AS `Case title`,
    d.org_code AS `Rab`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Date_Filed`,
    DATE_FORMAT(c.filed_date, '%Y') AS `Year Filed`,
    DATE_FORMAT(c.filed_date, '%m') AS `Month Filed`,
    DATE_FORMAT(c.filed_date, '%d') AS `Day Filed`,
    IFNULL(dd.no_of_males, 0) AS `No of males benefitted`,
    IFNULL(dd.no_of_females, 0) AS `No of females benefitted`,
    (SELECT COUNT(*)
     FROM case_parties
     WHERE case_id = c.case_id AND case_party_type LIKE 'P%') AS `Requesting Party count`,
    IFNULL(dd.date_disposed, 'Pending') AS `Date disposed`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`,
    IFNULL(dd.amount_awarded, 'NA') AS `Amount awarded`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IF(u.mname = '' OR u.mname IS NULL, '', u.mname))) AS `LA`,
    cac.actioni AS `Nature of case`,
    part.perioni AS `Company name`,
    IFNULL(partt.perioni, 'NA') AS `Industry class`,
    pinfo.full_names      AS `Names`,
    pinfo.positions       AS `Positions`,
    pinfo.salary_payments AS `Salary payments`,
    pinfo.salary_rates    AS `Salary rates`
FROM cases c
JOIN dockets d
    ON d.docket_id = c.docket_id
JOIN ects_core.users u
    ON u.user_id = c.process_by

LEFT JOIN (
    SELECT bb.*
    FROM docket_disposition AS bb
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MaxDate
        FROM docket_disposition
        GROUP BY docket_id
    ) xm ON bb.docket_id = xm.docket_id AND bb.disposition_id = xm.MaxDate
) AS dd
    ON dd.docket_id = d.docket_id
LEFT JOIN param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

LEFT JOIN (
    SELECT
        aaa.case_id,
        GROUP_CONCAT(DISTINCT
            IF(bbb.others_flag = 'Y',
               CONCAT(bbb.action_cause_name, ' - ', aaa.action_cause_others),
               bbb.action_cause_name
            )
            SEPARATOR '|'
        ) AS actioni
    FROM case_action_causes AS aaa
    LEFT JOIN param_action_causes AS bbb
        ON aaa.action_cause_id = bbb.action_cause_id
    GROUP BY aaa.case_id
) AS cac
    ON c.case_id = cac.case_id

LEFT JOIN (
    SELECT cpp.case_id,
           GROUP_CONCAT(ppp.company_name SEPARATOR ' | ') AS perioni
    FROM parties AS ppp
    JOIN case_parties AS cpp
      ON cpp.party_id = ppp.party_id
    GROUP BY cpp.case_id
) AS part
    ON part.case_id = c.case_id

LEFT JOIN (
    SELECT cpp.case_id,
           GROUP_CONCAT(pic.industry_classification_name SEPARATOR ' | ') AS perioni
    FROM party_companies AS pppc
    JOIN case_parties AS cpp
      ON cpp.party_id = pppc.party_id
    LEFT JOIN param_industry_classifications AS pic
      ON pppc.industry_classification_id = pic.industry_classification_id
    GROUP BY cpp.case_id
) AS partt
    ON partt.case_id = c.case_id

LEFT JOIN (
    SELECT
        cp.case_id,
        GROUP_CONCAT(
          DISTINCT TRIM(CONCAT(
            IFNULL(p.last_name, ''), ', ',
            IFNULL(p.first_name, ''),
            IF(p.middle_name IS NULL OR p.middle_name = '', '', CONCAT(' ', p.middle_name))
          ))
          ORDER BY p.last_name, p.first_name
          SEPARATOR ' | '
        ) AS full_names,
        GROUP_CONCAT(DISTINCT p.position ORDER BY p.position SEPARATOR ' | ') AS positions,
        GROUP_CONCAT(DISTINCT spm.salary_payment ORDER BY spm.salary_payment SEPARATOR ' | ') AS salary_payments,
        GROUP_CONCAT(DISTINCT pe.salary_rate ORDER BY pe.salary_rate SEPARATOR ' | ') AS salary_rates
    FROM case_parties cp
    JOIN parties p
      ON p.party_id = cp.party_id
    JOIN party_employments pe
      ON pe.party_id = cp.party_id
    JOIN param_salary_payment_modes spm
      ON spm.salary_payment_mode_id = pe.salary_payment_id
    WHERE cp.case_party_type LIKE 'P%'
      AND (@SalaryPayment = '' OR spm.salary_payment = @SalaryPayment)
    GROUP BY cp.case_id
) pinfo
  ON pinfo.case_id = c.case_id

WHERE c.case_type_code = 'CASE'
  AND c.filed_date >= @DateFrom
  AND c.filed_date <  @DateToExclusive
  AND c.process_by IS NOT NULL
  AND (@RAB = '' OR d.org_code = @RAB)
  AND pinfo.case_id IS NOT NULL
ORDER BY c.filed_date, d.docket_number;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@SalaryPayment", MySqlDbType.VarChar).Value = salaryPayment
                cmd.Parameters.Add("@RAB", MySqlDbType.VarChar).Value = rab

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgSalaryPaymentMethod.DataSource = dt
                dvgSalaryPaymentMethod.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgSalaryPaymentMethod.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                UpdateGridRowCountLabel(dvgSalaryPaymentMethod, lblSPMResults, "Viewer Results: ")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading SPM raw data: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub


    Private Sub btnSPMCount_Click(sender As Object, e As EventArgs)
        UpdateGridRowCountLabel(dvgSalaryPaymentMethod, lblSPMResults, "Viewer Results: ", lblSPMCases, "Total No of Cases: ")
        ClearGrid(dvgSalaryPaymentMethod)

        ' --- Read FROM/TO dates from DateTimePickers ---
        Dim dateFrom As Date = dtpSPMFROM.Value.Date
        Dim dateTo As Date = dtpSPMTO.Value.Date

        ' --- Validate range ---
        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' Build date range: [DateFrom, DateToExclusive)
        ' (makes TO date inclusive even if filed_date has time)
        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' Optional org filter (blank = ALL)
        Dim orgCode As String = If(cmbSPMRAB?.Text, "").Trim()

        ' Counts cases per Salary Payment
        Dim sql As String =
"SELECT
    spm.salary_payment AS `Salary Payment`,
    COUNT(DISTINCT c.case_id) AS `No of Cases`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id

/* only include cases that have at least one P% party with a salary payment mode */
JOIN ects.case_parties cp
    ON cp.case_id = c.case_id
   AND cp.case_party_type LIKE 'P%'

JOIN ects.party_employments pe
    ON pe.party_id = cp.party_id

JOIN ects.param_salary_payment_modes spm
    ON spm.salary_payment_mode_id = pe.salary_payment_id

WHERE
    c.case_type_code = 'CASE'
    AND c.process_by IS NOT NULL
    AND c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToExclusive
    AND (@OrgCode = '' OR d.org_code = @OrgCode)

GROUP BY
    spm.salary_payment
ORDER BY
    `No of Cases` DESC,
    spm.salary_payment ASC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgSalaryPaymentMethod.DataSource = dt
                dvgSalaryPaymentMethod.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgSalaryPaymentMethod.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                RemoveHandler dvgSalaryPaymentMethod.CellClick, AddressOf dvgSPM_NoCases_CellClick
                AddHandler dvgSalaryPaymentMethod.CellClick, AddressOf dvgSPM_NoCases_CellClick

                UpdateGridRowCountLabel(dvgSalaryPaymentMethod, lblSPMResults, "Viewer Results: ", lblSPMCases, "Total No of Cases: ")

            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading SPM count: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub dvgSPM_NoCases_CellClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        ' Trigger only when clicking the "No of Cases" column (case-insensitive)
        Dim clickedCol As DataGridViewColumn = dvgSalaryPaymentMethod.Columns(e.ColumnIndex)
        If Not String.Equals(clickedCol.HeaderText.Trim(), "No of Cases", StringComparison.OrdinalIgnoreCase) AndAlso
       Not String.Equals(clickedCol.Name.Trim(), "No of Cases", StringComparison.OrdinalIgnoreCase) Then
            Exit Sub
        End If

        ' Read count; if 0 do nothing
        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(dvgSalaryPaymentMethod.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        ' Read Salary Payment from the clicked row
        Dim salaryPayment As String = ""
        If dvgSalaryPaymentMethod.Columns.Contains("Salary Payment") Then
            salaryPayment = Convert.ToString(dvgSalaryPaymentMethod.Rows(e.RowIndex).Cells("Salary Payment").Value).Trim()
        Else
            salaryPayment = Convert.ToString(dvgSalaryPaymentMethod.Rows(e.RowIndex).Cells(0).Value).Trim()
        End If
        If salaryPayment = "" Then Exit Sub

        ' --- Date range from DateTimePickers ---
        Dim dateFrom As Date = dtpSPMFROM.Value.Date
        Dim dateTo As Date = dtpSPMTO.Value.Date
        If dateTo < dateFrom Then
            MessageBox.Show("Invalid date range.", "Invalid Filters",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        ' [DateFrom, DateToExclusive) inclusive-to-day handling
        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' Optional RAB filter (blank = ALL)
        Dim rab As String = If(cmbSPMRAB?.Text, "").Trim()

        ' Load detail table
        Dim dt As DataTable = GetSPMCaseDetails_BySalaryPayment(rab, salaryPayment, dateFrom, dateToExclusive)

        ' Show popup
        ShowDataGridPopup(dt, $"SPM Cases | {salaryPayment}" & If(rab <> "", $" | {rab}", ""))
    End Sub


    '=========================================================
    ' DETAILS QUERY (matches the logic of your SPM raw filter)
    ' - Filters by Salary Payment (required)
    ' - Filters by RAB if provided
    ' - Filters by month/year range
    '=========================================================
    Private Function GetSPMCaseDetails_BySalaryPayment(
    rab As String,
    salaryPayment As String,
    dateFrom As DateTime,
    dateToExclusive As DateTime
) As DataTable

        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            Throw New Exception("Connection string is not set.")
        End If

        If String.IsNullOrWhiteSpace(salaryPayment) Then
            Throw New Exception("Salary payment is required.")
        End If

        Dim rabFilter As String = If(rab, "").Trim()
        If rabFilter.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then rabFilter = ""
        rabFilter = rabFilter.ToUpperInvariant()

        Dim sql As String =
"SELECT DISTINCT
    d.docket_number AS `Docket Number`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IF(u.mname = '' OR u.mname IS NULL, '', u.mname))) AS `Arbiter`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Status`,
    DATE_FORMAT(d.created_date, '%Y-%m-%d %H:%i:%s') AS `Created Date`,
    d.org_code AS `RAB`,
    spm.salary_payment AS `Salary Payment`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id
JOIN ects_core.users u
    ON u.user_id = c.process_by

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition AS bb
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MaxDate
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) xm
        ON bb.docket_id = xm.docket_id
       AND bb.disposition_id = xm.MaxDate
) AS dd
    ON dd.docket_id = d.docket_id
LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

JOIN ects.case_parties cp
    ON cp.case_id = c.case_id
   AND cp.case_party_type LIKE 'P%'
JOIN ects.party_employments pe
    ON pe.party_id = cp.party_id
JOIN ects.param_salary_payment_modes spm
    ON spm.salary_payment_mode_id = pe.salary_payment_id

WHERE
    c.case_type_code = 'CASE'
    AND c.process_by IS NOT NULL
    AND spm.salary_payment = @SalaryPayment
    AND (@RAB = '' OR UPPER(TRIM(d.org_code)) = @RAB)
    AND c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToExclusive
    {RAB_MODULE_FILTER}
ORDER BY d.docket_number;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand()

            cmd.Connection = conn

            Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
            Dim rabModuleClause As String = ""
            AddRABListParameters(cmd, allowedRABs, rabModuleClause)

            sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
            cmd.CommandText = sql

            cmd.Parameters.Add("@SalaryPayment", MySqlDbType.VarChar).Value = salaryPayment.Trim()
            cmd.Parameters.Add("@RAB", MySqlDbType.VarChar).Value = rabFilter
            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function

    Private Async Sub btnRespondentData_Click(sender As Object, e As EventArgs) Handles btnRespondentData.Click
        Dim controllerName As String =
        If(btnRespondentData.Name.StartsWith("btn"),
           btnRespondentData.Name.Substring(3),
           btnRespondentData.Name)

        Dim routeName As String = NameOf(btnRespondentData_Click).Replace("_Click", "")

        Try
            If dvgRespondentSearch Is Nothing Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                "CompanyName=" & If(tbCompanyName.Text, "").Trim(),
                "FAILED",
                "Respondent search grid is not initialized."
            )

                MessageBox.Show("Respondent search grid is not initialized.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            If String.IsNullOrWhiteSpace(ms_connection2) Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                "CompanyName=" & If(tbCompanyName.Text, "").Trim(),
                "FAILED",
                "Database connection string is missing."
            )

                MessageBox.Show("Database connection string is missing.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            If _respondentSearchLoader Is Nothing Then
                Throw New Exception("Respondent search loader is not initialized.")
            End If

            If _respondentSearchLoader.IsLoading Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                "CompanyName=" & If(tbCompanyName.Text, "").Trim(),
                "FAILED",
                "Respondent search loader is still loading."
            )

                Exit Sub
            End If

            _respondentSearchLoader.Reset()

            Dim companyText As String = If(tbCompanyName.Text, "").Trim()

            If companyText = "" Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                "CompanyName=" & companyText,
                "FAILED",
                "Please enter a company name (or part of it) before searching."
            )

                MessageBox.Show("Please enter a company name (or part of it) before searching.",
                            "Missing Company Name",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim dtFinal As DataTable = Await Task.Run(Function()
                                                          Dim sql As String =
"SELECT 
    DISTINCT 
    d.docket_number AS `Docket number`,
    c.case_type_code AS `Case type`,
    c.case_title AS `Case title`,
    dd.amount_awarded AS `Judgement award`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Filed Date`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IF(u.mname = '' OR u.mname IS NULL, '', u.mname))) AS `LA`,
    p.company_name AS `Company`,
    (
        SELECT COUNT(party_id)
        FROM ects.case_parties
        WHERE case_id = c.case_id 
          AND case_party_type LIKE 'P%'
    ) AS `Requesting Party count`,
    IFNULL(dd.date_disposed, 'Pending') AS `Date disposed`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`

FROM ects.cases c 
JOIN ects.dockets d 
    ON d.docket_id = c.docket_id

JOIN ects_core.users u 
    ON u.user_id = c.process_by

JOIN ects.case_parties cp 
    ON cp.case_id = c.case_id
   AND cp.case_party_type LIKE 'C%'

JOIN ects.parties p 
    ON p.party_id = cp.party_id

LEFT JOIN ects.party_employments pem 
    ON pem.party_id = cp.party_id

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition AS bb
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MinID
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) xm
        ON bb.docket_id = xm.docket_id
       AND bb.disposition_id = xm.MinID
) AS dd
    ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    c.process_by IS NOT NULL
    AND d.org_code IS NOT NULL
    AND d.docket_number IS NOT NULL
    AND c.filed_date >= '2019-05-01'
    AND p.company_name LIKE @CompanyName

GROUP BY d.docket_id
ORDER BY c.filed_date ASC;"

                                                          Dim dt As New DataTable()

                                                          Using conn As New MySqlConnection(ms_connection2),
                                                            cmd As New MySqlCommand(sql, conn)

                                                              cmd.CommandTimeout = 0
                                                              cmd.Parameters.Add("@CompanyName", MySqlDbType.VarChar).Value = "%" & companyText & "%"

                                                              Using da As New MySqlDataAdapter(cmd)
                                                                  conn.Open()
                                                                  da.Fill(dt)
                                                              End Using
                                                          End Using

                                                          Return dt
                                                      End Function)

            _respondentSearchLoader.Start(dtFinal, "Loading company data...")

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            "CompanyName=" & companyText &
            "; ResultCount=" & dtFinal.Rows.Count.ToString(),
            "SUCCESS",
            ""
        )

            RemoveHandler dvgRespondentSearch.CellClick, AddressOf dvgComplainant_Counts_CellClick
            AddHandler dvgRespondentSearch.CellClick, AddressOf dvgComplainant_Counts_CellClick

        Catch ex As Exception
            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            "CompanyName=" & If(tbCompanyName.Text, "").Trim(),
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading company data: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub btnRespondentFilter_Click(sender As Object, e As EventArgs) Handles btnRespondentFilter.Click
        If dvgRespondentSearch.DataSource Is Nothing Then
            MessageBox.Show("No data to filter. Please load respondent data first.",
                        "No Data", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Exit Sub
        End If

        Dim dt As DataTable = TryCast(dvgRespondentSearch.DataSource, DataTable)
        If dt Is Nothing Then
            MessageBox.Show("Unexpected data source type. Expected DataTable.",
                        "Filter Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dateFrom As Date = dtpRespondentFROM.Value.Date
        Dim dateTo As Date = dtpRespondentTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        ' Make TO inclusive
        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' Ensure Filed Date column exists
        Dim filedColName As String = "Filed Date"
        If Not dt.Columns.Contains(filedColName) Then
            MessageBox.Show($"Missing column '{filedColName}'. Please confirm the grid has a Filed Date column.",
                        "Missing Column", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        ' Filter using DataView (use #MM/dd/yyyy# format)
        Dim fromStr As String = dateFrom.ToString("MM/dd/yyyy")
        Dim toStr As String = dateToExclusive.ToString("MM/dd/yyyy")

        Dim dv As DataView = dt.DefaultView
        dv.RowFilter = $"[{filedColName}] >= #{fromStr}# AND [{filedColName}] < #{toStr}#"

        dvgRespondentSearch.DataSource = dv.ToTable()

        dvgRespondentSearch.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
        dvgRespondentSearch.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

        UpdateGridRowCountLabel(dvgRespondentSearch, lblRespondentResults, "Viewer Results: ")
    End Sub

    Private Async Sub btnComplainantSearch_Click(sender As Object, e As EventArgs) Handles btnComplainantSearch.Click
        Dim controllerName As String =
        If(btnComplainantSearch.Name.StartsWith("btn"),
           btnComplainantSearch.Name.Substring(3),
           btnComplainantSearch.Name)

        Dim routeName As String = NameOf(btnComplainantSearch_Click).Replace("_Click", "")

        Try
            If dvgComplainantSearch Is Nothing Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                "FirstName=" & If(tbComplainantFirstName.Text, "").Trim() &
                "; MiddleName=" & If(tbComplainantMiddleName.Text, "").Trim() &
                "; LastName=" & If(tbComplainantLastName.Text, "").Trim(),
                "FAILED",
                "Complainant search grid is not initialized."
            )

                MessageBox.Show("Complainant search grid is not initialized.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            If String.IsNullOrWhiteSpace(ms_connection2) Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                "FirstName=" & If(tbComplainantFirstName.Text, "").Trim() &
                "; MiddleName=" & If(tbComplainantMiddleName.Text, "").Trim() &
                "; LastName=" & If(tbComplainantLastName.Text, "").Trim(),
                "FAILED",
                "Database connection string is missing."
            )

                MessageBox.Show("Database connection string is missing.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            If _complainantSearchLoader Is Nothing Then
                Throw New Exception("Complainant search loader is not initialized.")
            End If

            If _complainantSearchLoader.IsLoading Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                "FirstName=" & If(tbComplainantFirstName.Text, "").Trim() &
                "; MiddleName=" & If(tbComplainantMiddleName.Text, "").Trim() &
                "; LastName=" & If(tbComplainantLastName.Text, "").Trim(),
                "FAILED",
                "Complainant search loader is still loading."
            )

                Exit Sub
            End If

            _complainantSearchLoader.Reset()

            Dim fn As String = If(tbComplainantFirstName.Text, "").Trim()
            Dim mn As String = If(tbComplainantMiddleName.Text, "").Trim()
            Dim ln As String = If(tbComplainantLastName.Text, "").Trim()

            If fn = "" AndAlso mn = "" AndAlso ln = "" Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                "FirstName=" & fn &
                "; MiddleName=" & mn &
                "; LastName=" & ln,
                "FAILED",
                "Please enter at least one name field (First/Middle/Last)."
            )

                MessageBox.Show("Please enter at least one name field (First/Middle/Last).",
                            "Missing Name",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim dtFinal As DataTable = Await Task.Run(Function()
                                                          Dim sql As String =
"SELECT
    c.case_type_code AS `Case type`,
    dk.org_code AS `RAB`,
    dk.docket_number AS `Docket Number`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IF(u.mname = '' OR u.mname IS NULL, '', u.mname))) AS `Labor Arbiter`,
    IFNULL(disp.amount_awarded, '') AS `Judgement award`,
    c.filed_date AS `Filed Date`,
    c.case_title AS `Case Title`,
    c.employment_type_flag AS `Employment Type`,
    IFNULL(rsp.respondent_count, 0) AS `No of Respondents`,
    IFNULL(cmpc.complainant_count, 0) AS `No of Complainants`,
    CASE
      WHEN LOCATE(' et al', LOWER(c.case_title)) > 0
        THEN TRIM(SUBSTRING(c.case_title, 1, LOCATE(' et al', LOWER(c.case_title)) - 1))
      ELSE
        TRIM(SUBSTRING_INDEX(c.case_title, ' VS ', 1))
    END AS `Main Complainant`,
    IFNULL(disp.disposition_type, 'Pending') AS `Status`
FROM ects.cases c
JOIN ects.dockets dk
    ON dk.docket_id = c.docket_id
JOIN ects_core.users u
    ON u.user_id = c.process_by

LEFT JOIN (
    SELECT
        cp.case_id,
        GROUP_CONCAT(DISTINCT p.company_name SEPARATOR ' | ') AS respondent_names,
        COUNT(DISTINCT cp.party_id) AS respondent_count
    FROM ects.case_parties cp
    JOIN ects.parties p
        ON p.party_id = cp.party_id
    WHERE cp.case_party_type LIKE 'C%'
    GROUP BY cp.case_id
) rsp
    ON rsp.case_id = c.case_id

LEFT JOIN (
    SELECT
        cp.case_id,
        COUNT(DISTINCT cp.party_id) AS complainant_count
    FROM ects.case_parties cp
    WHERE cp.case_party_type LIKE 'P%'
    GROUP BY cp.case_id
) cmpc
    ON cmpc.case_id = c.case_id

LEFT JOIN (
    SELECT
        d.docket_id,
        d.amount_awarded,
        pdt.disposition_type
    FROM ects.docket_disposition d
    JOIN (
        SELECT docket_id, MAX(disposition_id) AS max_disp_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
      ON x.docket_id = d.docket_id
     AND x.max_disp_id = d.disposition_id
    LEFT JOIN ects.param_disposition_types pdt
        ON pdt.disposition_type_id = d.disposition_type_id
) disp
    ON disp.docket_id = c.docket_id

WHERE
    c.filed_date >= '2019-05-01'
    AND EXISTS (
        SELECT 1
        FROM ects.case_parties cpP
        JOIN ects.parties pp
            ON pp.party_id = cpP.party_id
        WHERE cpP.case_id = c.case_id
          AND cpP.case_party_type LIKE 'P%'
          AND (@FN = '' OR pp.first_name LIKE CONCAT(@FN, '%'))
          AND (@MN = '' OR pp.middle_name LIKE CONCAT(@MN, '%'))
          AND (@LN = '' OR pp.last_name LIKE CONCAT(@LN, '%'))
    )
ORDER BY c.filed_date DESC, dk.docket_number;"

                                                          Dim dt As New DataTable()

                                                          Using conn As New MySqlConnection(ms_connection2),
                                                            cmd As New MySqlCommand(sql, conn)

                                                              cmd.CommandTimeout = 0
                                                              cmd.Parameters.Add("@FN", MySqlDbType.VarChar).Value = fn
                                                              cmd.Parameters.Add("@MN", MySqlDbType.VarChar).Value = mn
                                                              cmd.Parameters.Add("@LN", MySqlDbType.VarChar).Value = ln

                                                              Using da As New MySqlDataAdapter(cmd)
                                                                  conn.Open()
                                                                  da.Fill(dt)
                                                              End Using
                                                          End Using

                                                          Return dt
                                                      End Function)

            _complainantSearchLoader.Start(dtFinal, "Loading complainant data...")

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            "FirstName=" & fn &
            "; MiddleName=" & mn &
            "; LastName=" & ln &
            "; ResultCount=" & dtFinal.Rows.Count.ToString(),
            "SUCCESS",
            ""
        )

            MakeColumnsClickable(dvgComplainantSearch, "No. of Respondents", "No. of Complainants")
            RemoveHandler dvgComplainantSearch.CellClick, AddressOf dvgComplainant_Counts_CellClick
            AddHandler dvgComplainantSearch.CellClick, AddressOf dvgComplainant_Counts_CellClick

        Catch ex As Exception
            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            "FirstName=" & If(tbComplainantFirstName.Text, "").Trim() &
            "; MiddleName=" & If(tbComplainantMiddleName.Text, "").Trim() &
            "; LastName=" & If(tbComplainantLastName.Text, "").Trim(),
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading complainant data: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub dvgComplainant_Counts_CellClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        Dim grid = DirectCast(sender, DataGridView)
        Dim header As String = Convert.ToString(grid.Columns(e.ColumnIndex).HeaderText).Trim()

        ' Only these 2 columns are clickable
        Dim isRespondents As Boolean = String.Equals(header, "No. of Respondents", StringComparison.OrdinalIgnoreCase) _
                                   OrElse String.Equals(header, "No of Respondents", StringComparison.OrdinalIgnoreCase)

        Dim isComplainants As Boolean = String.Equals(header, "No. of Complainants", StringComparison.OrdinalIgnoreCase) _
                                    OrElse String.Equals(header, "No of Complainants", StringComparison.OrdinalIgnoreCase)

        If Not isRespondents AndAlso Not isComplainants Then Exit Sub

        ' If clicked count <= 0, do nothing
        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(grid.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        ' Get docket number from selected row
        If Not grid.Columns.Contains("Docket Number") Then
            MessageBox.Show("Missing column 'Docket Number' in dvgComplainant.", "Missing Column",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim docketNo As String = Convert.ToString(grid.Rows(e.RowIndex).Cells("Docket Number").Value).Trim()
        If docketNo = "" Then Exit Sub

        Dim dt As DataTable
        If isRespondents Then
            dt = GetRespondentsByDocket(docketNo)
            ShowDataGridPopup(dt, $"Respondents | {docketNo}")
        Else
            dt = GetComplainantsByDocket(docketNo)
            ShowDataGridPopup(dt, $"Complainants | {docketNo}")
        End If
    End Sub

    Private Function GetRespondentsByDocket(docketNo As String) As DataTable
        Dim sql As String =
"SELECT
    pp.company_name AS `Respondent`,
    IFNULL(GROUP_CONCAT(DISTINCT ct.contact_info SEPARATOR ' | '), '') AS `Contact`
FROM ects.dockets dk
JOIN ects.cases c
    ON c.docket_id = dk.docket_id
JOIN ects.case_parties cp_p
    ON cp_p.case_id = c.case_id
   AND cp_p.case_party_type LIKE 'C%'
JOIN ects.parties pp
    ON pp.party_id = cp_p.party_id
LEFT JOIN ects.party_contacts ct
    ON ct.party_id = pp.party_id
WHERE
    dk.docket_number = @DocketNumber
    AND c.case_type_code = 'CASE'
GROUP BY
    pp.party_id, pp.company_name
ORDER BY
    pp.company_name;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.Add("@DocketNumber", MySqlDbType.VarChar).Value = docketNo

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function

    Private Function GetComplainantsByDocket(docketNo As String) As DataTable
        Dim sql As String =
"SELECT
    TRIM(CONCAT_WS(' ',
        pp.first_name,
        NULLIF(pp.middle_name,''),
        pp.last_name
    )) AS `Complainant`,
    IFNULL(GROUP_CONCAT(DISTINCT ct.contact_info SEPARATOR ' | '), '') AS `Contact`
FROM ects.dockets dk
JOIN ects.cases c
    ON c.docket_id = dk.docket_id
JOIN ects.case_parties cp_p
    ON cp_p.case_id = c.case_id
   AND cp_p.case_party_type LIKE 'P%'
JOIN ects.parties pp
    ON pp.party_id = cp_p.party_id
LEFT JOIN ects.party_contacts ct
    ON ct.party_id = pp.party_id
WHERE
    dk.docket_number = @DocketNumber
    AND c.case_type_code = 'CASE'
GROUP BY
    pp.party_id, pp.first_name, pp.middle_name, pp.last_name
ORDER BY
    pp.last_name, pp.first_name;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.Add("@DocketNumber", MySqlDbType.VarChar).Value = docketNo

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function

    Private Sub btnComplainantFilter_Click(sender As Object, e As EventArgs) Handles btnComplainantFilter.Click

        If dvgComplainantSearch.DataSource Is Nothing Then
            MessageBox.Show("No data to filter. Please search first.",
                        "No Data", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Exit Sub
        End If

        Dim dateFrom As Date = dtpComplainantFROM.Value.Date
        Dim dateTo As Date = dtpComplainantTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        ' Inclusive range for whole day
        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' Build DataView and apply RowFilter
        Dim dt As DataTable = Nothing

        If TypeOf dvgComplainantSearch.DataSource Is DataTable Then
            dt = DirectCast(dvgComplainantSearch.DataSource, DataTable)
        ElseIf TypeOf dvgComplainantSearch.DataSource Is DataView Then
            dt = DirectCast(dvgComplainantSearch.DataSource, DataView).Table
        End If

        If dt Is Nothing Then
            MessageBox.Show("Unsupported data source type in dvgComplainant.",
                        "Filter Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        If Not dt.Columns.Contains("Filed Date") Then
            MessageBox.Show("Column 'Filed Date' was not found in the grid.",
                        "Missing Column", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        ' Ensure DateTime parsing works even if the column is string
        ' RowFilter uses #MM/dd/yyyy# format
        Dim fromStr As String = dateFrom.ToString("MM/dd/yyyy")
        Dim toStr As String = dateToExclusive.ToString("MM/dd/yyyy")

        Dim dv As New DataView(dt)
        dv.RowFilter = String.Format("[Filed Date] >= #{0}# AND [Filed Date] < #{1}#", fromStr, toStr)

        dvgComplainantSearch.DataSource = dv
        dvgComplainantSearch.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells

        UpdateGridRowCountLabel(dvgComplainantSearch, lblComplaintResults, "Viewer Results: ")
    End Sub

    Private Sub btnMonthlyRABCaseBreakdown_Click(sender As Object, e As EventArgs) Handles btnMonthlyRABCaseBreakdown.Click
        Dim controllerName As String =
        If(btnMonthlyRABCaseBreakdown.Name.StartsWith("btn"),
           btnMonthlyRABCaseBreakdown.Name.Substring(3),
           btnMonthlyRABCaseBreakdown.Name)

        Dim routeName As String = NameOf(btnMonthlyRABCaseBreakdown_Click).Replace("_Click", "")
        Dim paramsValue As String = BuildMonthlyRABCaseBreakdownAuditParams(0)

        Try
            UpdateGridRowCountLabel(dvgCaseBreakdown, lblCasebreakdownResults, "Viewer Results: ")
            ClearGrid(dvgCaseBreakdown)

            ' --- Get and validate year from cmbYear8 ---
            If String.IsNullOrWhiteSpace(cmbYear8.Text) Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "Please select a year."
            )

                MessageBox.Show("Please select a year.", "Missing Year",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim yearFilter As Integer

            If Not Integer.TryParse(cmbYear8.Text, yearFilter) Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "Invalid year selected."
            )

                MessageBox.Show("Invalid year selected.", "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
                Exit Sub
            End If

            Dim sql As String =
"SELECT
    org_code                         AS `RAB`,
    case_year                        AS `Year`,
    SUM(CASE WHEN case_month = 1  THEN case_count ELSE 0 END) AS `Jan`,
    SUM(CASE WHEN case_month = 2  THEN case_count ELSE 0 END) AS `Feb`,
    SUM(CASE WHEN case_month = 3  THEN case_count ELSE 0 END) AS `Mar`,
    SUM(CASE WHEN case_month = 4  THEN case_count ELSE 0 END) AS `Apr`,
    SUM(CASE WHEN case_month = 5  THEN case_count ELSE 0 END) AS `May`,
    SUM(CASE WHEN case_month = 6  THEN case_count ELSE 0 END) AS `Jun`,
    SUM(CASE WHEN case_month = 7  THEN case_count ELSE 0 END) AS `Jul`,
    SUM(CASE WHEN case_month = 8  THEN case_count ELSE 0 END) AS `Aug`,
    SUM(CASE WHEN case_month = 9  THEN case_count ELSE 0 END) AS `Sep`,
    SUM(CASE WHEN case_month = 10 THEN case_count ELSE 0 END) AS `Oct`,
    SUM(CASE WHEN case_month = 11 THEN case_count ELSE 0 END) AS `Nov`,
    SUM(CASE WHEN case_month = 12 THEN case_count ELSE 0 END) AS `Dec`,
    SUM(case_count)                  AS `Total`
FROM ects.VW_tblcases
WHERE
    case_type_code = 'CASE'
    AND case_year = @YearFilter
GROUP BY
    org_code,
    case_year
ORDER BY
    org_code,
    case_year;"

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@YearFilter", MySqlDbType.Int32).Value = yearFilter

                Dim dt As New DataTable()

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgCaseBreakdown.DataSource = dt
                dvgCaseBreakdown.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells

                paramsValue = BuildMonthlyRABCaseBreakdownAuditParams(dt.Rows.Count)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )
            End Using

        Catch ex As Exception
            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading RAB case breakdown: " & ex.Message,
                    "Database Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function BuildMonthlyRABCaseBreakdownAuditParams(Optional resultCount As Integer = 0) As String
        Dim yearText As String = ""

        If cmbYear8 IsNot Nothing Then
            yearText = If(cmbYear8.Text, "").Trim()
        End If

        Return "Year=" & yearText &
           "; Result=" & resultCount.ToString()
    End Function

    Private Sub btnMonthlyArbiterCaseBreakdown_Click(sender As Object, e As EventArgs) Handles btnMonthlyArbiterCaseBreakdown.Click
        Dim controllerName As String =
        If(btnMonthlyArbiterCaseBreakdown.Name.StartsWith("btn"),
           btnMonthlyArbiterCaseBreakdown.Name.Substring(3),
           btnMonthlyArbiterCaseBreakdown.Name)

        Dim routeName As String = NameOf(btnMonthlyArbiterCaseBreakdown_Click).Replace("_Click", "")
        Dim paramsValue As String = BuildMonthlyRABCaseBreakdownAuditParams(0)

        Try
            UpdateGridRowCountLabel(dvgCaseBreakdown, lblCasebreakdownResults, "Viewer Results: ")
            ClearGrid(dvgCaseBreakdown)

            ' --- Get and validate year from cmbYear8 ---
            If String.IsNullOrWhiteSpace(cmbYear8.Text) Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "Please select a year."
            )

                MessageBox.Show("Please select a year.", "Missing Year",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim yearFilter As Integer

            If Not Integer.TryParse(cmbYear8.Text, yearFilter) Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "Invalid year selected."
            )

                MessageBox.Show("Invalid year selected.", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error)
                Exit Sub
            End If

            ' --- Org filter (ALL = no filter) ---
            Dim orgCode As String = If(cmbCaseBreakdownRAB?.Text, "").Trim()

            If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then
                orgCode = ""
            End If

            Dim sql As String =
"SELECT
    org_code AS `RAB`,
    UPPER(LA) AS `Arbiter`,
    case_year AS `Year`,
    SUM(CASE WHEN case_month = 1  THEN case_count ELSE 0 END) AS `Jan`,
    SUM(CASE WHEN case_month = 2  THEN case_count ELSE 0 END) AS `Feb`,
    SUM(CASE WHEN case_month = 3  THEN case_count ELSE 0 END) AS `Mar`,
    SUM(CASE WHEN case_month = 4  THEN case_count ELSE 0 END) AS `Apr`,
    SUM(CASE WHEN case_month = 5  THEN case_count ELSE 0 END) AS `May`,
    SUM(CASE WHEN case_month = 6  THEN case_count ELSE 0 END) AS `Jun`,
    SUM(CASE WHEN case_month = 7  THEN case_count ELSE 0 END) AS `Jul`,
    SUM(CASE WHEN case_month = 8  THEN case_count ELSE 0 END) AS `Aug`,
    SUM(CASE WHEN case_month = 9  THEN case_count ELSE 0 END) AS `Sep`,
    SUM(CASE WHEN case_month = 10 THEN case_count ELSE 0 END) AS `Oct`,
    SUM(CASE WHEN case_month = 11 THEN case_count ELSE 0 END) AS `Nov`,
    SUM(CASE WHEN case_month = 12 THEN case_count ELSE 0 END) AS `Dec`,
    SUM(case_count) AS `Total`
FROM ects.VW_tblcases
WHERE
    case_type_code = 'CASE'
    AND case_year = @YearFilter
    AND (@OrgCode = '' OR org_code = @OrgCode)
GROUP BY
    org_code,
    LA,
    case_year
ORDER BY
    org_code,
    case_year,
    Arbiter;"

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@YearFilter", MySqlDbType.Int32).Value = yearFilter
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgCaseBreakdown.DataSource = dt
                dvgCaseBreakdown.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgCaseBreakdown.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                paramsValue = BuildMonthlyRABCaseBreakdownAuditParams(dt.Rows.Count)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )
            End Using

        Catch ex As Exception
            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading arbiter case breakdown: " & ex.Message,
                "Database Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub btnRABCaseBreakdown_Click(sender As Object, e As EventArgs) Handles btnRABCaseBreakdown.Click
        Dim controllerName As String =
        If(btnRABCaseBreakdown.Name.StartsWith("btn"),
           btnRABCaseBreakdown.Name.Substring(3),
           btnRABCaseBreakdown.Name)

        Dim routeName As String = NameOf(btnRABCaseBreakdown_Click).Replace("_Click", "")
        Dim paramsValue As String = BuildCaseBreakdownAuditParams(0)

        Try
            UpdateGridRowCountLabel(dvgCaseBreakdown, lblCasebreakdownResults, "Viewer Results: ", lblCasebreakdownTotal, "Total: ")

            ' --- Date range ---
            Dim dateFrom As DateTime = dtpCasebreakdownFROM.Value.Date
            Dim dateTo As DateTime = dtpCasebreakdownTO.Value.Date

            If dateTo < dateFrom Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "The TO date cannot be earlier than the FROM date."
            )

                MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                        "Invalid Date Range", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Exit Sub
            End If

            ' Exclusive end date
            Dim dateToExclusive As DateTime = dateTo.AddDays(1)

            Dim sql As String =
"SELECT
    d.org_code AS `RAB`,
    COUNT(*) AS `No of Cases`
FROM ects.cases e
LEFT JOIN ects.dockets d 
    ON d.docket_id = e.docket_id
WHERE
    e.filed_date >= @DateFrom
    AND e.filed_date < @DateToExclusive
    AND e.process_by IS NOT NULL
    {RAB_MODULE_FILTER}
GROUP BY
    d.org_code
ORDER BY
    d.org_code;"

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand()

                cmd.Connection = conn

                Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                Dim rabModuleClause As String = ""
                AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                cmd.CommandText = sql

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive

                Dim dt As New DataTable()

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgCaseBreakdown.DataSource = Nothing
                dvgCaseBreakdown.DataSource = dt
                dvgCaseBreakdown.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgCaseBreakdown.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                RemoveHandler dvgCaseBreakdown.CellClick, AddressOf dvgCaseBreakdown_NoOfCases_CellClick
                AddHandler dvgCaseBreakdown.CellClick, AddressOf dvgCaseBreakdown_NoOfCases_CellClick

                paramsValue = BuildCaseBreakdownAuditParams(dt.Rows.Count)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )
            End Using

        Catch ex As Exception
            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading RAB Case Breakdown: " & ex.Message,
                    "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function BuildCaseBreakdownAuditParams(Optional resultCount As Integer = 0) As String
        Dim dateFromText As String = ""
        Dim dateToText As String = ""
        Dim rabText As String = ""

        If dtpCasebreakdownFROM IsNot Nothing Then
            dateFromText = dtpCasebreakdownFROM.Value.ToString("yyyy-MM-dd")
        End If

        If dtpCasebreakdownTO IsNot Nothing Then
            dateToText = dtpCasebreakdownTO.Value.ToString("yyyy-MM-dd")
        End If

        If cmbCaseBreakdownRAB IsNot Nothing Then
            rabText = If(cmbCaseBreakdownRAB.Text, "").Trim()
        End If

        Return "DateFrom=" & dateFromText &
           "; DateTo=" & dateToText &
           "; RAB=" & rabText &
           "; Result=" & resultCount.ToString()
    End Function

    Private Sub dvgCaseBreakdown_NoOfCases_CellClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        Dim grid = DirectCast(sender, DataGridView)
        Dim col = grid.Columns(e.ColumnIndex)

        ' Trigger only when clicking "No of Cases"
        Dim isNoCases As Boolean =
        String.Equals(col.Name, "No of Cases", StringComparison.OrdinalIgnoreCase) OrElse
        String.Equals(col.DataPropertyName, "No of Cases", StringComparison.OrdinalIgnoreCase) OrElse
        String.Equals(col.HeaderText, "No of Cases", StringComparison.OrdinalIgnoreCase)

        If Not isNoCases Then Exit Sub

        Dim rab As String = Convert.ToString(grid.Rows(e.RowIndex).Cells("RAB").Value).Trim()
        If String.IsNullOrWhiteSpace(rab) Then Exit Sub

        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(grid.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        ' Same date range as your button
        Dim dateFrom As DateTime = dtpCasebreakdownFROM.Value.Date
        Dim dateToExclusive As DateTime = dtpCasebreakdownTO.Value.Date.AddDays(1)

        Dim dtDetails As DataTable = GetRABCaseBreakdownDetails(rab, dateFrom, dateToExclusive)

        ' Use your popup helper (recommended)
        ShowDataGridPopup(dtDetails, $"RAB Cases | {rab} | {dateFrom:yyyy-MM-dd} to {dateToExclusive.AddDays(-1):yyyy-MM-dd}")
    End Sub

    Private Function GetRABCaseBreakdownDetails(rab As String, dateFrom As DateTime, dateToExclusive As DateTime) As DataTable
        Dim sql As String =
"SELECT DISTINCT
    d.docket_number AS `Docket Number`,
    DATE_FORMAT(e.filed_date, '%Y-%m-%d %H:%i:%s') AS `Filed Date`,
    UPPER(CONCAT(u.lname, ', ', u.fname, IF(u.mname IS NULL OR u.mname = '', '', CONCAT(' ', u.mname)))) AS `Labor Arbiter`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Status`
FROM ects.cases e
JOIN ects.dockets d
    ON d.docket_id = e.docket_id
LEFT JOIN ects_core.users u
    ON u.user_id = e.process_by

/* latest disposition per docket (so status is current) */
LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    INNER JOIN (
        SELECT docket_id, MAX(disposition_id) AS MaxID
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
        ON x.docket_id = bb.docket_id
       AND x.MaxID    = bb.disposition_id
) dd
    ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    d.org_code = @RAB
    AND e.filed_date >= @DateFrom
    AND e.filed_date <  @DateToExclusive
    AND e.process_by IS NOT NULL

ORDER BY e.filed_date ASC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            ' explicit types to avoid AddWithValue issues
            cmd.Parameters.Add("@RAB", MySqlDbType.VarChar).Value = rab
            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function

    Private Sub btnArbiterCaseBreakdown_Click(sender As Object, e As EventArgs) Handles btnArbiterCaseBreakdown.Click
        Dim controllerName As String =
        If(btnArbiterCaseBreakdown.Name.StartsWith("btn"),
           btnArbiterCaseBreakdown.Name.Substring(3),
           btnArbiterCaseBreakdown.Name)

        Dim routeName As String = NameOf(btnArbiterCaseBreakdown_Click).Replace("_Click", "")
        Dim paramsValue As String = BuildCaseBreakdownAuditParams(0)

        Try
            UpdateGridRowCountLabel(dvgCaseBreakdown, lblCasebreakdownResults, "Viewer Results: ", lblCasebreakdownTotal, "Total: ")

            ' --- Date range ---
            Dim dateFrom As DateTime = dtpCasebreakdownFROM.Value.Date
            Dim dateTo As DateTime = dtpCasebreakdownTO.Value.Date

            If dateTo < dateFrom Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "The TO date cannot be earlier than the FROM date."
            )

                MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                        "Invalid Date Range", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Exit Sub
            End If

            Dim dateToExclusive As DateTime = dateTo.AddDays(1)

            ' --- org_code from combobox ---
            Dim orgCode As String = ""

            If cmbCaseBreakdownRAB IsNot Nothing Then
                If cmbCaseBreakdownRAB.SelectedValue IsNot Nothing AndAlso
               Not String.IsNullOrWhiteSpace(cmbCaseBreakdownRAB.ValueMember) Then

                    orgCode = Convert.ToString(cmbCaseBreakdownRAB.SelectedValue).Trim()
                Else
                    orgCode = If(cmbCaseBreakdownRAB.Text, "").Trim()
                End If
            End If

            If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then
                orgCode = ""
            End If

            orgCode = orgCode.Trim().ToUpperInvariant()

            Dim sql As String =
"SELECT
    d.org_code AS `RAB`,
    u.username AS `Arbiter`,
    COUNT(*) AS `ANo of Cases`
FROM ects.cases e
LEFT JOIN ects.dockets d 
    ON d.docket_id = e.docket_id
JOIN ects_core.users u
    ON u.user_id = e.process_by
WHERE
    e.case_type_code = 'CASE'
    AND e.filed_date >= @DateFrom
    AND e.filed_date < @DateToExclusive
    AND e.process_by IS NOT NULL
    AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
    {RAB_MODULE_FILTER}
GROUP BY
    d.org_code,
    u.username
ORDER BY
    d.org_code,
    u.username;"

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand()

                cmd.Connection = conn

                Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                Dim rabModuleClause As String = ""
                AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                cmd.CommandText = sql

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgCaseBreakdown.DataSource = Nothing
                dvgCaseBreakdown.DataSource = dt
                dvgCaseBreakdown.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgCaseBreakdown.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                RemoveHandler dvgCaseBreakdown.CellClick, AddressOf dvgCaseBreakdown_ANoCases_CellClick
                AddHandler dvgCaseBreakdown.CellClick, AddressOf dvgCaseBreakdown_ANoCases_CellClick

                paramsValue = BuildCaseBreakdownAuditParams(dt.Rows.Count)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                If dt.Rows.Count = 0 Then
                    MessageBox.Show("Query returned 0 rows. Verify Date range / OrgCode / Database.",
                            "No Data", MessageBoxButtons.OK, MessageBoxIcon.Information)
                End If
            End Using

        Catch ex As Exception
            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading Arbiter Case Breakdown: " & ex.Message,
                    "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub dvgCaseBreakdown_ANoCases_CellClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        Dim grid = DirectCast(sender, DataGridView)
        Dim col = grid.Columns(e.ColumnIndex)

        ' Trigger only when clicking "ANo of Cases"
        Dim isNoCases As Boolean =
        String.Equals(col.Name, "ANo of Cases", StringComparison.OrdinalIgnoreCase) OrElse
        String.Equals(col.DataPropertyName, "ANo of Cases", StringComparison.OrdinalIgnoreCase) OrElse
        String.Equals(col.HeaderText, "ANo of Cases", StringComparison.OrdinalIgnoreCase)

        If Not isNoCases Then Exit Sub

        ' Must have count
        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(grid.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        ' Get RAB + Arbiter from the clicked row
        Dim rab As String = Convert.ToString(grid.Rows(e.RowIndex).Cells("RAB").Value).Trim()
        Dim arbiterUserName As String = Convert.ToString(grid.Rows(e.RowIndex).Cells("Arbiter").Value).Trim()

        If String.IsNullOrWhiteSpace(arbiterUserName) Then Exit Sub

        ' Date range (same pickers)
        Dim dateFrom As DateTime = dtpCasebreakdownFROM.Value.Date
        Dim dateToExclusive As DateTime = dtpCasebreakdownTO.Value.Date.AddDays(1)

        ' Load drilldown details
        Dim dtDetails As DataTable = GetArbiterCaseBreakdownDetails(rab, arbiterUserName, dateFrom, dateToExclusive)

        ShowDataGridPopup(dtDetails, $"Arbiter Cases | {rab} | {arbiterUserName}")
    End Sub

    Private Function GetArbiterCaseBreakdownDetails(rab As String, arbiterUserName As String, dateFrom As DateTime, dateToExclusive As DateTime) As DataTable
        Dim sql As String =
"SELECT DISTINCT
    d.org_code AS `RAB`,
    d.docket_number AS `Docket Number`,
    DATE_FORMAT(e.filed_date, '%Y-%m-%d %H:%i:%s') AS `Filed Date`,
    UPPER(CONCAT(u.lname, ', ', u.fname, IF(u.mname IS NULL OR u.mname = '', '', CONCAT(' ', u.mname)))) AS `Labor Arbiter`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Status`
FROM ects.cases e
JOIN ects.dockets d
    ON d.docket_id = e.docket_id
JOIN ects_core.users u
    ON u.user_id = e.process_by

/* latest disposition per docket */
LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    INNER JOIN (
        SELECT docket_id, MAX(disposition_id) AS MaxID
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
        ON x.docket_id = bb.docket_id
       AND x.MaxID    = bb.disposition_id
) dd
    ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    e.case_type_code = 'CASE'
    AND e.filed_date >= @DateFrom
    AND e.filed_date <  @DateToExclusive
    AND e.process_by IS NOT NULL
    AND u.username = @ArbiterUserName
    AND (@RAB = '' OR d.org_code = @RAB)

ORDER BY e.filed_date ASC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
            cmd.Parameters.Add("@ArbiterUserName", MySqlDbType.VarChar).Value = arbiterUserName
            cmd.Parameters.Add("@RAB", MySqlDbType.VarChar).Value = If(rab, "").Trim()

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function

    Private Sub btnCaseFilingGenerate_Click(sender As Object, e As EventArgs) Handles btnCaseFilingGenerate.Click
        Dim controllerName As String =
        If(btnCaseFilingGenerate.Name.StartsWith("btn"),
           btnCaseFilingGenerate.Name.Substring(3),
           btnCaseFilingGenerate.Name)

        Dim routeName As String = btnCaseFilingGenerate.Name
        Dim paramsValue As String = BuildCaseFilingAuditParams(0)

        Try
            If dtpCaseFilingFROM.Value.Date > dtpCaseFilingTO.Value.Date Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Generate",
                routeName,
                paramsValue,
                "FAILED",
                "The FROM date cannot be later than the TO date."
            )

                MessageBox.Show("The FROM date cannot be later than the TO date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            If rbCaseDuration IsNot Nothing AndAlso rbCaseDuration.Checked Then
                routeName = rbCaseDuration.Name & " / " & btnCaseFilingGenerate.Name

                LoadCaseDuration()

                Dim resultCount As Integer = GetCaseFilingResultCountForAudit()
                paramsValue = BuildCaseFilingAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Generate",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbRABAverageDuration IsNot Nothing AndAlso rbRABAverageDuration.Checked Then
                routeName = rbRABAverageDuration.Name & " / " & btnCaseFilingGenerate.Name

                LoadRABAverageDuration()

                Dim resultCount As Integer = GetCaseFilingResultCountForAudit()
                paramsValue = BuildCaseFilingAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Generate",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbEncoderAverageDuration IsNot Nothing AndAlso rbEncoderAverageDuration.Checked Then
                routeName = rbEncoderAverageDuration.Name & " / " & btnCaseFilingGenerate.Name

                LoadEncoderAverageDuration()

                Dim resultCount As Integer = GetCaseFilingResultCountForAudit()
                paramsValue = BuildCaseFilingAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Generate",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            routeName = btnCaseFilingGenerate.Name
            paramsValue = BuildCaseFilingAuditParams(0)

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Generate",
            routeName,
            paramsValue,
            "FAILED",
            "Please select a report option first."
        )

            MessageBox.Show("Please select a report option first.",
                        "No Selection",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information)

        Catch ex As Exception
            If String.IsNullOrWhiteSpace(routeName) Then
                routeName = btnCaseFilingGenerate.Name
            End If

            If String.IsNullOrWhiteSpace(paramsValue) Then
                paramsValue = BuildCaseFilingAuditParams(0)
            End If

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Generate",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error generating case filing report: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function BuildCaseFilingAuditParams(Optional resultCount As Integer = 0) As String
        Dim dateFromText As String = ""
        Dim dateToText As String = ""
        Dim rabText As String = ""

        If dtpCaseFilingFROM IsNot Nothing Then
            dateFromText = dtpCaseFilingFROM.Value.ToString("yyyy-MM-dd")
        End If

        If dtpCaseFilingTO IsNot Nothing Then
            dateToText = dtpCaseFilingTO.Value.ToString("yyyy-MM-dd")
        End If

        If cmbRABDuration IsNot Nothing Then
            rabText = If(cmbRABDuration.Text, "").Trim()
        End If

        Return "DateFrom=" & dateFromText &
           "; DateTo=" & dateToText &
           "; RAB=" & rabText &
           "; Result=" & resultCount.ToString()
    End Function

    Private Function GetCaseFilingResultCountForAudit() As Integer
        If dvgCaseFiling Is Nothing Then Return 0

        If TypeOf dvgCaseFiling.DataSource Is DataTable Then
            Return DirectCast(dvgCaseFiling.DataSource, DataTable).Rows.Count
        End If

        If TypeOf dvgCaseFiling.DataSource Is DataView Then
            Return DirectCast(dvgCaseFiling.DataSource, DataView).Count
        End If

        Dim rowCount As Integer = 0

        For Each row As DataGridViewRow In dvgCaseFiling.Rows
            If Not row.IsNewRow Then rowCount += 1
        Next

        Return rowCount
    End Function

    Private Sub LoadCaseDuration()
        UpdateGridRowCountLabel(dvgCaseFiling, lblCaseFilingResult, "Viewer Results: ")
        ClearGrid(dvgCaseFiling)

        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Connection string is not set.",
                    "Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
            Exit Sub
        End If

        If dvgCaseFiling Is Nothing Then
            MessageBox.Show("dvgCaseDuration not found.",
                    "Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
            Exit Sub
        End If

        If dtpCaseFilingFROM Is Nothing OrElse dtpCaseFilingTO Is Nothing Then
            MessageBox.Show("Date picker controls are not available.",
                    "Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' --- Date range from DateTimePickers ---
        Dim dateFrom As DateTime = dtpCaseFilingFROM.Value.Date
        Dim dateToExclusive As DateTime = dtpCaseFilingTO.Value.Date.AddDays(1) ' exclusive end

        If dateToExclusive <= dateFrom Then
            MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                    "Invalid Date Range",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
            Exit Sub
        End If

        ' ✅ Optional org filter (ALL = no filter)
        Dim orgCode As String = If(cmbRABDuration?.Text, "").Trim()
        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""

        Dim sql As String =
"SELECT
    d.org_code AS `RAB`,
    d.docket_number AS `Docket Number`,
    c.case_id AS `Case ID`,
    c.docket_id AS `Docket ID`,
    UPPER(TRIM(CONCAT(COALESCE(u.fname, ''), ' ', COALESCE(u.lname, '')))) AS `Processed by`,
    c.filed_date AS `Date Filed`,
    d.created_date AS `Date Created`,
    TIMEDIFF(c.filed_date, d.created_date) AS `Duration`
FROM ects.dockets d
LEFT JOIN ects.cases c
    ON c.docket_id = d.docket_id
LEFT JOIN ects_core.users u
    ON u.user_id = c.process_by
WHERE
    (@OrgCode = '' OR d.org_code = @OrgCode)
    AND d.created_date >= @DateFrom
    AND d.created_date < @DateToExclusive
    AND c.process_by IS NOT NULL
ORDER BY d.created_date;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                ' ✅ typed params
                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgCaseFiling.DataSource = Nothing
                dvgCaseFiling.AutoGenerateColumns = True
                dvgCaseFiling.DataSource = dt
                dvgCaseFiling.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgCaseFiling.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                UpdateGridRowCountLabel(dvgCaseFiling, lblCaseFilingResult, "Viewer Results: ")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading case duration data: " & ex.Message,
                    "Database Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub LoadRABAverageDuration()
        UpdateGridRowCountLabel(dvgCaseFiling, lblCaseFilingResult, "Viewer Results: ")
        ClearGrid(dvgCaseFiling)

        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Connection string is not set.",
                    "Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
            Exit Sub
        End If

        If dvgCaseFiling Is Nothing Then
            MessageBox.Show("dvgCaseFiling not found.",
                    "Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
            Exit Sub
        End If

        If dtpCaseFilingFROM Is Nothing OrElse dtpCaseFilingTO Is Nothing Then
            MessageBox.Show("Date picker controls are not available.",
                    "Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' --- Date range from DateTimePickers ---
        Dim dateFrom As DateTime = dtpCaseFilingFROM.Value.Date
        Dim dateToExclusive As DateTime = dtpCaseFilingTO.Value.Date.AddDays(1) ' exclusive end

        If dateToExclusive <= dateFrom Then
            MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                    "Invalid Date Range",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
            Exit Sub
        End If

        ' ✅ Optional RAB filter (ALL = no filter)
        Dim orgCode As String = If(cmbRABDuration?.Text, "").Trim()
        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""

        Dim sql As String =
"SELECT
  x.org_code AS `RAB`,
  CONCAT(
    FLOOR(avg_sec / 86400), ' days ',
    LPAD(FLOOR(MOD(avg_sec, 86400) / 3600), 2, '0'), ':',
    LPAD(FLOOR(MOD(avg_sec, 3600) / 60), 2, '0'), ':',
    LPAD(MOD(avg_sec, 60), 2, '0')
  ) AS `Average Duration`
FROM (
  SELECT
    d.org_code,
    ROUND(AVG(TIME_TO_SEC(TIMEDIFF(c.filed_date, d.created_date)))) AS avg_sec
  FROM ects.dockets d
  LEFT JOIN ects.cases c
    ON c.docket_id = d.docket_id
  WHERE c.filed_date IS NOT NULL
    AND d.created_date IS NOT NULL
    AND d.created_date >= @DateFrom
    AND d.created_date <  @DateToExclusive
    AND c.filed_date >= d.created_date
    AND c.process_by IS NOT NULL
    AND (@OrgCode = '' OR d.org_code = @OrgCode)
  GROUP BY d.org_code
) x
ORDER BY x.org_code;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgCaseFiling.DataSource = Nothing
                dvgCaseFiling.AutoGenerateColumns = True
                dvgCaseFiling.DataSource = dt
                dvgCaseFiling.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgCaseFiling.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                UpdateGridRowCountLabel(dvgCaseFiling, lblCaseFilingResult, "Viewer Results: ")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading average duration: " & ex.Message,
                    "Database Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub LoadEncoderAverageDuration()
        UpdateGridRowCountLabel(dvgCaseFiling, lblCaseFilingResult, "Viewer Results: ")
        ClearGrid(dvgCaseFiling)

        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Connection string is not set.",
                    "Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
            Exit Sub
        End If

        If dvgCaseFiling Is Nothing Then
            MessageBox.Show("dvgCaseFiling not found.",
                    "Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
            Exit Sub
        End If

        If dtpCaseFilingFROM Is Nothing OrElse dtpCaseFilingTO Is Nothing Then
            MessageBox.Show("Date picker controls are not available.",
                    "Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' --- Date range from DateTimePickers ---
        Dim dateFrom As DateTime = dtpCaseFilingFROM.Value.Date
        Dim dateToExclusive As DateTime = dtpCaseFilingTO.Value.Date.AddDays(1)

        If dateToExclusive <= dateFrom Then
            MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                    "Invalid Date Range",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Optional RAB filter (ALL = no filter) ---
        Dim orgCode As String = If(cmbRABDuration?.Text, "").Trim()
        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""

        Dim sql As String =
"SELECT
  x.org_code AS `RAB`,
  x.created_by AS `Created By (ID)`,
  x.creator_name AS `Creator`,
  CONCAT(
    FLOOR(x.avg_sec / 86400), ' days ',
    LPAD(FLOOR(MOD(x.avg_sec, 86400) / 3600), 2, '0'), ':',
    LPAD(FLOOR(MOD(x.avg_sec, 3600) / 60), 2, '0'), ':',
    LPAD(MOD(x.avg_sec, 60), 2, '0')
  ) AS `Average Duration`,
  x.FiledCount AS `# of Cases Filed`
FROM (
  SELECT
    d.org_code,
    c.created_by,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IFNULL(u.mname,''))) AS creator_name,
    ROUND(AVG(TIMESTAMPDIFF(SECOND, d.created_date, c.filed_date))) AS avg_sec,
    COUNT(u.user_id) AS FiledCount
  FROM ects.dockets d
  JOIN ects.cases c
    ON c.docket_id = d.docket_id
  LEFT JOIN ects_core.users u
    ON u.user_id = c.created_by
  WHERE c.filed_date IS NOT NULL
    AND d.created_date IS NOT NULL
    AND d.created_date >= @DateFrom
    AND d.created_date < @DateToExclusive
    AND c.filed_date >= d.created_date
    AND c.process_by IS NOT NULL
    AND (@OrgCode = '' OR d.org_code = @OrgCode)
    AND TIMESTAMPDIFF(SECOND, d.created_date, c.filed_date) > 0
  GROUP BY d.org_code, c.created_by, creator_name
) x
WHERE x.avg_sec > 0
ORDER BY x.org_code, x.creator_name;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgCaseFiling.DataSource = Nothing
                dvgCaseFiling.AutoGenerateColumns = True
                dvgCaseFiling.DataSource = dt
                dvgCaseFiling.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgCaseFiling.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                If dvgCaseFiling.Columns.Contains("Created By (ID)") Then
                    dvgCaseFiling.Columns("Created By (ID)").Visible = False
                End If

                UpdateGridRowCountLabel(dvgCaseFiling, lblCaseFilingResult, "Viewer Results: ")

            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading average duration: " & ex.Message,
                    "Database Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub dvgCaseDuration_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dvgCaseFiling.CellClick
        Try
            'VALIDATION
            If e Is Nothing Then Exit Sub
            If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub
            If dvgCaseFiling Is Nothing Then Exit Sub
            If dvgCaseFiling.Rows.Count = 0 Then Exit Sub
            If e.RowIndex >= dvgCaseFiling.Rows.Count Then Exit Sub
            If e.ColumnIndex >= dvgCaseFiling.Columns.Count Then Exit Sub

            Dim clickedColName As String = dvgCaseFiling.Columns(e.ColumnIndex).Name
            If Not String.Equals(clickedColName, "# of Cases Filed", StringComparison.OrdinalIgnoreCase) Then Exit Sub

            'VALIDATION: required columns
            If Not dvgCaseFiling.Columns.Contains("RAB") Then
                MessageBox.Show("Column 'RAB' not found.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            If Not dvgCaseFiling.Columns.Contains("Created By (ID)") Then
                MessageBox.Show("Column 'Created By (ID)' not found.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            If dtpCaseFilingFROM Is Nothing OrElse dtpCaseFilingTO Is Nothing Then
                MessageBox.Show("Date picker controls are not available.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim row As DataGridViewRow = dvgCaseFiling.Rows(e.RowIndex)
            If row Is Nothing OrElse row.IsNewRow Then Exit Sub

            Dim rab As String = If(row.Cells("RAB").Value, "").ToString().Trim()

            Dim createdById As Integer = 0
            Integer.TryParse(If(row.Cells("Created By (ID)").Value, "0").ToString(), createdById)

            If createdById <= 0 Then
                MessageBox.Show("Invalid creator ID.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim dateFrom As DateTime = dtpCaseFilingFROM.Value.Date
            Dim dateToExclusive As DateTime = dtpCaseFilingTO.Value.Date.AddDays(1)

            If dateToExclusive <= dateFrom Then
                MessageBox.Show("The TO date cannot be earlier than the FROM date.", "Invalid Date Range", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            ShowEncoderFiledCasesDetails(rab, createdById, dateFrom, dateToExclusive)

        Catch ex As Exception
            MessageBox.Show("Error opening filed case details: " & ex.Message,
                        "Case Duration",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub ShowEncoderFiledCasesDetails(rab As String,
                                         createdById As Integer,
                                         dateFrom As DateTime,
                                         dateToExclusive As DateTime)
        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Connection string is not set.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If String.IsNullOrWhiteSpace(rab) Then
            MessageBox.Show("RAB is required.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If createdById <= 0 Then
            MessageBox.Show("Invalid creator ID.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If dateToExclusive <= dateFrom Then
            MessageBox.Show("Invalid date range.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim sql As String =
"SELECT
    d.docket_number AS `Docket Number`,
    c.filed_date AS `Date Filed`
FROM ects.dockets d
JOIN ects.cases c
    ON c.docket_id = d.docket_id
WHERE d.org_code = @OrgCode
  AND c.created_by = @CreatedBy
  AND d.created_date >= @DateFrom
  AND d.created_date < @DateToExclusive
  AND c.filed_date IS NOT NULL
  AND d.created_date IS NOT NULL
  AND c.filed_date >= d.created_date
  AND c.process_by IS NOT NULL
  AND TIMESTAMPDIFF(SECOND, d.created_date, c.filed_date) > 0
ORDER BY c.filed_date DESC;"

        Try
            Dim dt As New DataTable()

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = rab
                cmd.Parameters.Add("@CreatedBy", MySqlDbType.Int32).Value = createdById
                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using
            End Using

            Dim frm As New Form()
            frm.Text = "Filed Cases Details"
            frm.StartPosition = FormStartPosition.CenterParent
            frm.Size = New Size(700, 500)
            frm.MinimumSize = New Size(600, 400)

            Dim lblInfo As New Label()
            lblInfo.AutoSize = False
            lblInfo.Dock = DockStyle.Top
            lblInfo.Height = 55
            lblInfo.Padding = New Padding(10)
            lblInfo.Font = New Font("Tahoma", 9.0F, FontStyle.Regular)
            lblInfo.Text = "RAB: " & rab &
                       "    Created By ID: " & createdById.ToString() &
                       Environment.NewLine &
                       "Date Range: " & dateFrom.ToString("MMMM dd, yyyy") &
                       " to " & dateToExclusive.AddDays(-1).ToString("MMMM dd, yyyy")

            Dim dgv As New DataGridView()
            dgv.Name = "dvgEncoderFiledCasesDetails"
            dgv.Dock = DockStyle.Fill
            dgv.ReadOnly = True
            dgv.AllowUserToAddRows = False
            dgv.AllowUserToDeleteRows = False
            dgv.AllowUserToResizeRows = False
            dgv.RowHeadersVisible = False
            dgv.SelectionMode = DataGridViewSelectionMode.CellSelect
            dgv.MultiSelect = True
            dgv.AutoGenerateColumns = True
            dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            dgv.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            dgv.DataSource = dt

            If dgv.Columns.Contains("Date Filed") Then
                dgv.Columns("Date Filed").DefaultCellStyle.Format = "yyyy-MM-dd hh:mm:ss tt"
            End If

            Dim pnlBottom As New Panel()
            pnlBottom.Dock = DockStyle.Bottom
            pnlBottom.Height = 50

            Dim btnClose As New System.Windows.Forms.Button()
            btnClose.Text = "Close"
            btnClose.Width = 100
            btnClose.Height = 30
            btnClose.Left = frm.ClientSize.Width - 120
            btnClose.Top = 10
            btnClose.Anchor = AnchorStyles.Top Or AnchorStyles.Right
            btnClose.Font = New Font("Tahoma", 9.0F, FontStyle.Regular)
            AddHandler btnClose.Click, Sub(s, e2) frm.Close()

            pnlBottom.Controls.Add(btnClose)

            frm.Controls.Add(dgv)
            frm.Controls.Add(lblInfo)
            frm.Controls.Add(pnlBottom)

            frm.ShowDialog(Me)

        Catch ex As Exception
            MessageBox.Show("Error loading filed case details: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub btnEditsandDispositionGenerate_Click(sender As Object, e As EventArgs) Handles btnEditsandDispositionGenerate.Click
        Dim controllerName As String =
        If(btnEditsandDispositionGenerate.Name.StartsWith("btn"),
           btnEditsandDispositionGenerate.Name.Substring(3),
           btnEditsandDispositionGenerate.Name)

        Dim routeName As String = btnEditsandDispositionGenerate.Name
        Dim paramsValue As String = BuildEditsDispositionAuditParams(0)

        Try
            If dtpFROM2.Value.Date > dtpTO2.Value.Date Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Generate",
                routeName,
                paramsValue,
                "FAILED",
                "The FROM date cannot be later than the TO date."
            )

                MessageBox.Show("The FROM date cannot be later than the TO date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            If rbLAEdits IsNot Nothing AndAlso rbLAEdits.Checked Then
                routeName = rbLAEdits.Name & " / " & btnEditsandDispositionGenerate.Name

                LoadLAEdits()

                Dim resultCount As Integer = GetEditsDispositionResultCountForAudit()
                paramsValue = BuildEditsDispositionAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Generate",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbCaseEdits IsNot Nothing AndAlso rbCaseEdits.Checked Then
                routeName = rbCaseEdits.Name & " / " & btnEditsandDispositionGenerate.Name

                LoadCaseEdits()

                Dim resultCount As Integer = GetEditsDispositionResultCountForAudit()
                paramsValue = BuildEditsDispositionAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Generate",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            routeName = btnEditsandDispositionGenerate.Name
            paramsValue = BuildEditsDispositionAuditParams(0)

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Generate",
            routeName,
            paramsValue,
            "FAILED",
            "Please select a report option first."
        )

            MessageBox.Show("Please select a report option first.",
                        "No Selection",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information)

        Catch ex As Exception
            If String.IsNullOrWhiteSpace(routeName) Then
                routeName = btnEditsandDispositionGenerate.Name
            End If

            If String.IsNullOrWhiteSpace(paramsValue) Then
                paramsValue = BuildEditsDispositionAuditParams(0)
            End If

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Generate",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error generating edits/disposition report: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function BuildEditsDispositionAuditParams(Optional resultCount As Integer = 0) As String
        Dim dateFromText As String = ""
        Dim dateToText As String = ""
        Dim rabText As String = ""

        If dtpFROM2 IsNot Nothing Then
            dateFromText = dtpFROM2.Value.ToString("yyyy-MM-dd")
        End If

        If dtpTO2 IsNot Nothing Then
            dateToText = dtpTO2.Value.ToString("yyyy-MM-dd")
        End If

        If cmbRABEdits IsNot Nothing Then
            rabText = If(cmbRABEdits.Text, "").Trim()
        End If

        Return "DateFrom=" & dateFromText &
           "; DateTo=" & dateToText &
           "; RAB=" & rabText &
           "; Result=" & resultCount.ToString()
    End Function

    Private Function GetEditsDispositionResultCountForAudit() As Integer
        If dvgEditsandDisposition Is Nothing Then Return 0

        If TypeOf dvgEditsandDisposition.DataSource Is DataTable Then
            Return DirectCast(dvgEditsandDisposition.DataSource, DataTable).Rows.Count
        End If

        If TypeOf dvgEditsandDisposition.DataSource Is DataView Then
            Return DirectCast(dvgEditsandDisposition.DataSource, DataView).Count
        End If

        Dim rowCount As Integer = 0

        For Each row As DataGridViewRow In dvgEditsandDisposition.Rows
            If Not row.IsNewRow Then rowCount += 1
        Next

        Return rowCount
    End Function


    Private Sub LoadLAEdits()
        UpdateGridRowCountLabel(dvgEditsandDisposition, lblEditResults, "Viewer Results: ")
        ClearGrid(dvgEditsandDisposition)

        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Connection string is not set.",
                    "Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
            Exit Sub
        End If

        If dvgEditsandDisposition Is Nothing Then
            MessageBox.Show("dvgEditsandDisposition not found.",
                    "Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
            Exit Sub
        End If

        If dtpFROM2 Is Nothing OrElse dtpTO2 Is Nothing Then
            MessageBox.Show("Date picker controls are not available.",
                    "Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim dateFrom As Date = dtpFROM2.Value.Date
        Dim dateTo As Date = dtpTO2.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                    "Invalid Date Range",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
            Exit Sub
        End If

        ' dateToExclusive for safe filtering
        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' Optional org filter (ALL = no filter)
        Dim orgCode As String = If(cmbRABEdits?.Text, "").Trim()
        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""

        Dim sql As String =
"SELECT
  e.org_code AS `RAB`,
  e.user_id AS `EditorUserId`,
  UPPER(CONCAT(e.fname, ' ', e.lname)) AS `Edited by`,
  COUNT(DISTINCT m.docket_id) AS `# of Cases`,
  GREATEST(COUNT(*) - COUNT(DISTINCT m.docket_id), 0) AS `# of Edits`
FROM main_nlrc_db.docket_disposition_history AS m
LEFT JOIN ects_core.users AS e
  ON e.user_id = m.created_by
LEFT JOIN ects.dockets AS d
  ON d.docket_id = m.docket_id
WHERE
  m.date_submitted >= @DateFrom
  AND m.date_submitted <  @DateToExclusive
  AND (@OrgCode = '' OR e.org_code = @OrgCode)
GROUP BY
  e.org_code, e.user_id, e.fname, e.lname
ORDER BY
  e.org_code ASC, e.lname ASC, e.fname ASC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgEditsandDisposition.DataSource = Nothing
                dvgEditsandDisposition.AutoGenerateColumns = True
                dvgEditsandDisposition.DataSource = dt
                dvgEditsandDisposition.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                dvgEditsandDisposition.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                ' Hide the internal ID column in main grid
                If dvgEditsandDisposition.Columns.Contains("EditorUserId") Then
                    dvgEditsandDisposition.Columns("EditorUserId").Visible = False
                End If

                UpdateGridRowCountLabel(dvgEditsandDisposition, lblEditResults, "Viewer Results: ")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading edit counts: " & ex.Message,
                    "Database Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub dvgEdits_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dvgEditsandDisposition.CellClick
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        Dim clickedHeader As String = dvgEditsandDisposition.Columns(e.ColumnIndex).HeaderText
        If clickedHeader <> "# of Cases" AndAlso clickedHeader <> "# of Edits" Then Exit Sub

        Dim drv As DataRowView = TryCast(dvgEditsandDisposition.Rows(e.RowIndex).DataBoundItem, DataRowView)
        If drv Is Nothing Then Exit Sub

        If Not drv.Row.Table.Columns.Contains("EditorUserId") Then
            MessageBox.Show("Missing EditorUserId in results. Please include e.user_id AS EditorUserId in the main query.",
                        "Missing Column", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim editorUserId As Integer = Convert.ToInt32(drv("EditorUserId"))
        Dim editorName As String = drv("Edited by").ToString()
        Dim rab As String = drv("RAB").ToString()

        Dim dateFrom As Date = dtpFROM2.Value.Date
        Dim dateToExclusive As Date = dtpTO2.Value.Date.AddDays(1)

        ' IMPORTANT FIX:
        ' If combobox is ALL/blank, drilldown must use the row's RAB
        Dim orgCode As String = If(cmbRABEdits?.Text, "").Trim()
        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) OrElse orgCode = "" Then
            orgCode = rab
        End If

        If clickedHeader = "# of Cases" Then
            Dim dtCases = GetEditorCases(editorUserId, dateFrom, dateToExclusive, orgCode)
            ShowDataGridPopup(dtCases, $"Cases | {rab} | {editorName}")
        ElseIf clickedHeader = "# of Edits" Then
            Dim dtEdits = GetEditorEdits(editorUserId, dateFrom, dateToExclusive, orgCode)
            ShowDataGridPopup(dtEdits, $"Edits | {rab} | {editorName}")
        End If
    End Sub


    Private Function GetEditorCases(editorUserId As Integer, dateFrom As Date, dateToExclusive As Date, orgCode As String) As DataTable
        Dim sql As String =
"SELECT
    d.docket_number AS `Docket Number`,
    DATE_FORMAT(MAX(m.created_date), '%Y-%m-%d %H:%i:%s') AS `Last Edit`,
    DATE_FORMAT(MAX(m.date_disposed), '%Y-%m-%d %H:%i:%s') AS `Disposition Date`,
    COALESCE(pdt.disposition_type, 'Pending') AS `Status`,
    dd.award_type AS `Award Type`,
    COALESCE(dd.won_by, '') AS `Won By`,
    COALESCE(dd.amount_awarded, 0) AS `Amount Awarded`
FROM main_nlrc_db.docket_disposition_history m
JOIN ects.dockets d
    ON d.docket_id = m.docket_id

-- latest disposition per docket (use MAX disposition_id)
LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    INNER JOIN (
        SELECT docket_id, MAX(disposition_id) AS disposition_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) xm
        ON bb.docket_id = xm.docket_id
       AND bb.disposition_id = xm.disposition_id
) dd
    ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

JOIN ects_core.users e
    ON e.user_id = m.created_by

WHERE
    m.created_by = @EditorUserId
    AND m.date_submitted >= @DateFrom
    AND m.date_submitted <  @DateToExclusive
    AND (@OrgCode = '' OR e.org_code = @OrgCode)

GROUP BY
    d.docket_id,
    d.docket_number,
    COALESCE(pdt.disposition_type, 'Pending'),
    COALESCE(dd.won_by, ''),
    COALESCE(dd.amount_awarded, 0)

ORDER BY
    d.docket_number ASC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.Add("@EditorUserId", MySqlDbType.Int32).Value = editorUserId
            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
            cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function


    Private Function GetEditorEdits(editorUserId As Integer, dateFrom As Date, dateToExclusive As Date, orgCode As String) As DataTable
        Dim sql As String =
"SELECT
    x.`Docket Number`,
    x.`recorded_date`,
    x.`Created By`
FROM (
    SELECT
        d.docket_number AS `Docket Number`,
        DATE_FORMAT(m.date_submitted, '%Y-%m-%d %H:%i:%s') AS `recorded_date`,
        UPPER(CONCAT(e.lname, ', ', e.fname, ' ', IFNULL(e.mname,''))) AS `Created By`,
        ROW_NUMBER() OVER (
            PARTITION BY m.docket_id
            ORDER BY m.date_submitted ASC
        ) AS rn
    FROM main_nlrc_db.docket_disposition_history m
    JOIN ects.dockets d
        ON d.docket_id = m.docket_id
    JOIN ects_core.users e
        ON e.user_id = m.created_by
    WHERE
        m.created_by = @EditorUserId
        AND m.date_submitted >= @DateFrom
        AND m.date_submitted <  @DateToExclusive
        AND (@OrgCode = '' OR e.org_code = @OrgCode)
) x
WHERE x.rn >= 2
ORDER BY x.`recorded_date` DESC, x.`Docket Number` ASC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.Add("@EditorUserId", MySqlDbType.Int32).Value = editorUserId
            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
            cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function

    Private Sub LoadCaseEdits()
        UpdateGridRowCountLabel(dvgEditsandDisposition, lblEditResults, "Viewer Results: ")
        ClearGrid(dvgEditsandDisposition)

        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Connection string is not set.",
                    "Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
            Exit Sub
        End If

        If dvgEditsandDisposition Is Nothing Then
            MessageBox.Show("dvgEditsandDisposition not found.",
                    "Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
            Exit Sub
        End If

        If dtpFROM2 Is Nothing OrElse dtpTO2 Is Nothing Then
            MessageBox.Show("Date picker controls are not available.",
                    "Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim dateFrom As Date = dtpFROM2.Value.Date
        Dim dateTo As Date = dtpTO2.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                    "Invalid Date Range",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' ✅ Optional org filter (ALL = no filter)
        Dim orgCode As String = If(cmbRABEdits?.Text, "").Trim()
        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""

        Dim sql As String =
"SELECT 
    d.org_code AS `RAB`,
    d.docket_number AS `Docket Number`,
    GREATEST(COUNT(*) - 1, 0) AS `No of Edits`
FROM main_nlrc_db.docket_disposition_history AS m
LEFT JOIN ects.dockets AS d
    ON d.docket_id = m.docket_id
LEFT JOIN ects_core.users AS e
    ON e.user_id = m.created_by
WHERE
    m.date_submitted >= @DateFrom
    AND m.date_submitted <  @DateToExclusive
    AND (@OrgCode = '' OR d.org_code = @OrgCode)
GROUP BY
    d.org_code,
    d.docket_number
ORDER BY
    d.org_code ASC,
    d.docket_number ASC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgEditsandDisposition.DataSource = Nothing
                dvgEditsandDisposition.AutoGenerateColumns = True
                dvgEditsandDisposition.DataSource = dt
                dvgEditsandDisposition.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                dvgEditsandDisposition.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                UpdateGridRowCountLabel(dvgEditsandDisposition, lblEditResults, "Viewer Results: ")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading case edits: " & ex.Message,
                    "Database Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub LoadRaffle()
        Try
            'VALIDATION
            Dim dateFrom As DateTime = dtpFROM.Value.Date
            Dim dateToNext As DateTime = dtpTO.Value.Date.AddDays(1)
            Dim orgCode As String = GetOrgCodeFromCombo()

            If dateToNext <= dateFrom Then
                MessageBox.Show("Invalid date range.", "Raffle", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim raw As DataTable = GetRaffleRaw(dateFrom, dateToNext, orgCode)

            If raw Is Nothing Then
                MessageBox.Show("GetRaffleRaw returned Nothing.", "Raffle", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Exit Sub
            End If

            If raw.Rows.Count = 0 Then
                dvgRaffleandTransfer.DataSource = raw
                Exit Sub
            End If

            ' Required columns for PivotRaffle
            Dim requiredCols As String() = {
            "RAB",
            "LA_ID",
            "Arbiter",
            "PivotKey",
            "Docket Number",
            "ColSortDate",
            "IsTransfer",
            "TransferDateRaw",
            "RAFFLED",
            "StepN"
        }

            Dim missing As New List(Of String)
            For Each c As String In requiredCols
                If Not raw.Columns.Contains(c) Then missing.Add(c)
            Next

            If missing.Count > 0 Then
                MessageBox.Show(
                "GetRaffleRaw is missing required column(s): " & String.Join(", ", missing),
                "Pivot Validation",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            )
                Exit Sub
            End If

            Dim pivot As DataTable = PivotRaffle(raw)

            If pivot Is Nothing Then
                MessageBox.Show("PivotRaffle returned Nothing.", "Raffle", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Exit Sub
            End If

            ' Preserve ColMetas before clone/merge steps
            Dim metas As Object = Nothing
            If pivot.ExtendedProperties.ContainsKey("ColMetas") Then
                metas = pivot.ExtendedProperties("ColMetas")
            End If

            pivot = MergeDuplicatePivotRows(pivot)
            pivot = NormalizeAndFillRaffledSequence(pivot)

            If metas IsNot Nothing Then
                pivot.ExtendedProperties("ColMetas") = metas
            End If

            dvgRaffleandTransfer.AutoGenerateColumns = True
            dvgRaffleandTransfer.DataSource = Nothing
            dvgRaffleandTransfer.DataSource = pivot

            ApplyRaffleHeaders(pivot)
            FreezeRaffleColumns()

        Catch ex As Exception
            MessageBox.Show("Error loading raffle: " & ex.Message,
                        "Raffle Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub FreezeRaffleColumns()
        If dvgRaffleandTransfer Is Nothing Then Exit Sub
        If dvgRaffleandTransfer.Columns.Count = 0 Then Exit Sub

        ' No frozen columns.
        ' DataGridView column headers already stay visible at the top
        ' during vertical scrolling.
        For Each col As DataGridViewColumn In dvgRaffleandTransfer.Columns
            col.Frozen = False
        Next

        dvgRaffleandTransfer.ColumnHeadersVisible = True
        dvgRaffleandTransfer.HorizontalScrollingOffset = 0
    End Sub

    ' -------------------------
    ' OrgCode from cmbRaffleRAB
    ' blank / no items => ""
    ' -------------------------
    Private Function GetOrgCodeFromCombo() As String
        If cmbRaffleRAB Is Nothing OrElse cmbRaffleRAB.Items.Count = 0 Then Return ""
        Dim t As String = If(cmbRaffleRAB.Text, "").Trim()
        Return If(String.IsNullOrWhiteSpace(t), "", t)
    End Function

    ' -------------------------
    ' Fetch raw rows
    ' -------------------------
    Private Function GetPrimaryKeyColumn(con As MySqlConnection, schemaName As String, tableName As String) As String
        ' VALIDATION
        If con Is Nothing Then Throw New ArgumentNullException(NameOf(con))
        If con.State <> ConnectionState.Open Then Throw New InvalidOperationException("Connection must be open.")
        If String.IsNullOrWhiteSpace(schemaName) Then Throw New ArgumentException("schemaName is required.")
        If String.IsNullOrWhiteSpace(tableName) Then Throw New ArgumentException("tableName is required.")

        ' INFORMATION_SCHEMA will work in MariaDB/MySQL
        Dim sqlPk As String =
"SELECT k.COLUMN_NAME
 FROM information_schema.TABLE_CONSTRAINTS t
 JOIN information_schema.KEY_COLUMN_USAGE k
   ON t.CONSTRAINT_NAME = k.CONSTRAINT_NAME
  AND t.TABLE_SCHEMA = k.TABLE_SCHEMA
  AND t.TABLE_NAME = k.TABLE_NAME
 WHERE t.CONSTRAINT_TYPE = 'PRIMARY KEY'
   AND t.TABLE_SCHEMA = @schema
   AND t.TABLE_NAME = @table
 ORDER BY k.ORDINAL_POSITION
 LIMIT 1;"

        Using cmd As New MySqlCommand(sqlPk, con)
            cmd.Parameters.Add("@schema", MySqlDbType.VarChar).Value = schemaName
            cmd.Parameters.Add("@table", MySqlDbType.VarChar).Value = tableName

            Dim pkObj As Object = cmd.ExecuteScalar()
            Dim pk As String = If(pkObj Is Nothing, "", pkObj.ToString())

            If String.IsNullOrWhiteSpace(pk) Then
                Throw New Exception($"No PRIMARY KEY found for {schemaName}.{tableName}. " &
                                "Cannot safely compute MAX(id) per user without a PK.")
            End If

            Return pk
        End Using
    End Function

    Private Function GetRaffleRaw(dateFrom As DateTime, dateToNext As DateTime, orgCode As String) As DataTable
        ' VALIDATION
        If dateToNext <= dateFrom Then
            Throw New ArgumentException("dateToNext must be greater than dateFrom.")
        End If

        Dim dt As New DataTable()

        ' ✅ Always use ects for these tables
        Dim ectsDb As String = "ects"

        ' ✅ Treat "ALL" as no-filter
        Dim orgFilter As String = If(orgCode, "").Trim()
        If orgFilter.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then
            orgFilter = ""
        End If

        Dim sql As String =
$"SELECT *
FROM (
    SELECT
        d.org_code      AS `RAB`,
        d.docket_number AS `Docket Number`,
        c.case_title    AS `Case Title`,

        COALESCE(
          CASE
            WHEN x.transfer_date IS NOT NULL AND n.n IN (1,3) THEN x.from_id
            ELSE c.process_by
          END, 0
        ) AS `LA_ID`,

        CASE
          WHEN x.transfer_date IS NOT NULL AND n.n IN (1,3)
            THEN UPPER(CONCAT(from_u.lname, ', ', from_u.fname, ' ', IFNULL(from_u.mname,'')))
          ELSE
            UPPER(CONCAT(la.lname, ', ', la.fname, ' ', IFNULL(la.mname,'')))
        END AS `Arbiter`,

        c.filed_date    AS `Filed Date`,
        x.transfer_date AS `TransferDateRaw`,

        CASE WHEN x.transfer_date IS NOT NULL AND n.n <> 1 THEN 1 ELSE 0 END AS `IsTransfer`,

        COALESCE(
          CASE
            WHEN x.transfer_date IS NOT NULL AND n.n <> 1 THEN CONCAT(d.docket_number, '__TR')
            ELSE d.docket_number
          END,
          CONCAT('UNKNOWN_', d.docket_id)
        ) AS `PivotKey`,

        CASE
          WHEN x.transfer_date IS NOT NULL AND n.n <> 1 THEN x.transfer_date
          ELSE c.filed_date
        END AS `ColSortDate`,

        CONCAT(
          GREATEST(
            0,
            (
              COALESCE(
                CAST(
                  CASE
                    WHEN x.transfer_date IS NOT NULL AND n.n IN (1,3) THEN pld_from.actor_load
                    ELSE pld.actor_load
                  END AS SIGNED
                ), 0
              )
              -
              (
                SUM(
                  CASE
                    WHEN x.transfer_date IS NOT NULL AND n.n IN (1,3) THEN
                      CASE WHEN n.n = 3
                           THEN -CAST(plw_from.actor_weight AS SIGNED)
                           ELSE  CAST(plw_from.actor_weight AS SIGNED)
                      END
                    ELSE CAST(COALESCE(plw.actor_weight,0) AS SIGNED)
                  END
                ) OVER (
                  PARTITION BY
                    CASE
                      WHEN x.transfer_date IS NOT NULL AND n.n IN (1,3) THEN x.from_id
                      ELSE c.process_by
                    END
                  ORDER BY
                    CASE
                      WHEN x.transfer_date IS NOT NULL AND n.n IN (2,3) THEN x.transfer_date
                      ELSE c.filed_date
                    END DESC,
                    d.docket_id DESC,
                    n.n DESC
                  ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW
                )
                -
                COALESCE(
                  SUM(
                    CASE
                      WHEN (
                        CASE
                          WHEN x.transfer_date IS NOT NULL AND n.n IN (2,3) THEN x.transfer_date
                          ELSE c.filed_date
                        END
                      ) < @CountFrom
                      THEN
                        CASE
                          WHEN x.transfer_date IS NOT NULL AND n.n IN (1,3) THEN
                            CASE WHEN n.n = 3
                                 THEN -CAST(plw_from.actor_weight AS SIGNED)
                                 ELSE  CAST(plw_from.actor_weight AS SIGNED)
                            END
                          ELSE CAST(COALESCE(plw.actor_weight,0) AS SIGNED)
                        END
                      ELSE 0
                    END
                  ) OVER (
                    PARTITION BY
                      CASE
                        WHEN x.transfer_date IS NOT NULL AND n.n IN (1,3) THEN x.from_id
                        ELSE c.process_by
                      END
                  ), 0
                )
              )
            )
          ),
          ' (',
          CASE
            WHEN (
              CASE
                WHEN x.transfer_date IS NOT NULL AND n.n IN (1,3) THEN
                  CASE WHEN n.n = 3 THEN -CAST(plw_from.actor_weight AS SIGNED)
                       ELSE  CAST(plw_from.actor_weight AS SIGNED)
                  END
                ELSE CAST(COALESCE(plw.actor_weight,0) AS SIGNED)
              END
            ) >= 0 THEN '+' ELSE ''
          END,
          (
            CASE
              WHEN x.transfer_date IS NOT NULL AND n.n IN (1,3) THEN
                CASE WHEN n.n = 3 THEN -CAST(plw_from.actor_weight AS SIGNED)
                     ELSE  CAST(plw_from.actor_weight AS SIGNED)
                END
              ELSE CAST(COALESCE(plw.actor_weight,0) AS SIGNED)
            END
          ),
          ')'
        ) AS `RAFFLED`,

        n.n AS `StepN`

    FROM ects.cases c
    JOIN ects.dockets d ON d.docket_id = c.docket_id

    LEFT JOIN ects_core.users la ON la.user_id = c.process_by

    LEFT JOIN (
        SELECT p.user_id, p.`load` AS actor_load
        FROM ects.param_actor_load p
        JOIN (
            SELECT user_id, MAX(LOAD_ID_COL) AS max_id
            FROM ects.param_actor_load
            GROUP BY user_id
        ) mx ON mx.user_id = p.user_id AND mx.max_id = p.LOAD_ID_COL
    ) pld ON pld.user_id = c.process_by

    LEFT JOIN (
        SELECT w.user_id, w.`weight` AS actor_weight
        FROM ects.param_actor_weights w
        JOIN (
            SELECT user_id, MAX(WEIGHT_ID_COL) AS max_id
            FROM ects.param_actor_weights
            GROUP BY user_id
        ) mx ON mx.user_id = w.user_id AND mx.max_id = w.WEIGHT_ID_COL
    ) plw ON plw.user_id = c.process_by

    LEFT JOIN (
        SELECT docket_id, transfer_date, from_id, to_id
        FROM (
            SELECT z.*,
                   ROW_NUMBER() OVER (PARTITION BY docket_id ORDER BY transfer_date DESC) rn
            FROM (
                SELECT docket_id, date_processed AS transfer_date, process_by_from AS from_id, process_by_to AS to_id
                FROM ects.docket_transfer
                UNION ALL
                SELECT docket_id, date_reassigned AS transfer_date, current_actor_id AS from_id, reassign_actor_id AS to_id
                FROM ects.docket_reassignment
                UNION ALL
                SELECT docket_id, ETTransferredDate AS transfer_date, ETPrevResource AS from_id, ETNewResource AS to_id
                FROM main_nlrc_db.T_EditorTransfers
            ) z
        ) r
        WHERE rn = 1
    ) x ON x.docket_id = d.docket_id

    LEFT JOIN ects_core.users from_u ON from_u.user_id = x.from_id

    LEFT JOIN (
        SELECT w.user_id, w.`weight` AS actor_weight
        FROM ects.param_actor_weights w
        JOIN (
            SELECT user_id, MAX(WEIGHT_ID_COL) AS max_id
            FROM ects.param_actor_weights
            GROUP BY user_id
        ) mx ON mx.user_id = w.user_id AND mx.max_id = w.WEIGHT_ID_COL
    ) plw_from ON plw_from.user_id = x.from_id

    LEFT JOIN (
        SELECT p.user_id, p.`load` AS actor_load
        FROM ects.param_actor_load p
        JOIN (
            SELECT user_id, MAX(LOAD_ID_COL) AS max_id
            FROM ects.param_actor_load
            GROUP BY user_id
        ) mx ON mx.user_id = p.user_id AND mx.max_id = p.LOAD_ID_COL
    ) pld_from ON pld_from.user_id = x.from_id

    JOIN (SELECT 1 n UNION ALL SELECT 2 UNION ALL SELECT 3) n
      ON (x.transfer_date IS NOT NULL OR n.n = 1)

    WHERE
        c.case_type_code = 'CASE'
        AND (@OrgCode = '' OR d.org_code = @OrgCode)
        AND (x.transfer_date IS NOT NULL OR n.n = 1)
        AND (
          CASE
            WHEN x.transfer_date IS NOT NULL AND n.n <> 1 THEN x.transfer_date
            ELSE c.filed_date
          END
        ) >= @CountFrom
        AND (
          CASE
            WHEN x.transfer_date IS NOT NULL AND n.n <> 1 THEN x.transfer_date
            ELSE c.filed_date
          END
        ) < @CalcToNext
) q
WHERE
    q.ColSortDate >= GREATEST(@DateFrom, @CountFrom)
    AND q.ColSortDate < @DateToNext;"

        Using con As New MySqlConnection(ms_connection2)
            con.Open()

            Dim loadPk As String = GetPrimaryKeyColumn(con, ectsDb, "param_actor_load")
            Dim weightPk As String = GetPrimaryKeyColumn(con, ectsDb, "param_actor_weights")

            sql = sql.Replace("LOAD_ID_COL", $"`{loadPk}`") _
                 .Replace("WEIGHT_ID_COL", $"`{weightPk}`")

            Using cmd As New MySqlCommand(sql, con)
                cmd.CommandTimeout = 0

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToNext", MySqlDbType.DateTime).Value = dateToNext
                cmd.Parameters.Add("@CalcToNext", MySqlDbType.DateTime).Value = Date.Today.AddDays(1)
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgFilter
                cmd.Parameters.Add("@CountFrom", MySqlDbType.DateTime).Value = New DateTime(2025, 10, 15, 0, 0, 0)

                Using da As New MySqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using
        End Using

        Return dt
    End Function

    '==========================================================
' RAFFLE AND TRANSFER - TRANSPOSED ROW INCREMENTAL LOADER
' Arbiters = columns
' Docket numbers = rows
' Increment = rows
'==========================================================

'--------------- FORM-LEVEL FIELDS ------------------------
Private _raffleFull As DataTable = Nothing
Private _raffleView As DataTable = Nothing
Private _raffleNextRowIndex As Integer = 0

Private _raffleTimer As Timer = Nothing
Private _raffleIsLoading As Boolean = False
Private _raffleCancelRequested As Boolean = False

Private _raffleBaseGridAlreadyBound As Boolean = False
Private _raffleCurrentLoadKey As String = ""

Private Const RAFFLE_ROWS_PER_TICK As Integer = 200
Private Const RAFFLE_TICK_MS As Integer = 200

' Fixed columns stay frozen at the left side.
' Arbiter names will start after these columns.
Private ReadOnly _raffleFixedColNames As String() = {
    "RAB",
    "Docket Number",
    "Event",
    "Event Date"
}


'==========================================================
' 1) PUBLIC ENTRY: START BUILDING + INCREMENTAL ROW DISPLAY
'==========================================================
Public Async Function LoadRaffleIncremental(dateFrom As DateTime,
                                            dateTo As DateTime,
                                            orgCode As String) As Task
    ' VALIDATION
    If dateTo <= dateFrom Then Throw New ArgumentException("dateTo must be greater than dateFrom.")
    If dvgRaffleandTransfer Is Nothing Then Throw New Exception("dvgRaffleandTransfer is not initialized.")

    orgCode = If(orgCode, "").Trim().ToUpperInvariant()

    Dim newLoadKey As String =
        dateFrom.ToString("yyyy-MM-dd") & "|" &
        dateTo.ToString("yyyy-MM-dd") & "|" &
        orgCode

    If _raffleIsLoading Then Exit Function

    Dim isNewSearch As Boolean =
        Not _raffleCurrentLoadKey.Equals(newLoadKey, StringComparison.OrdinalIgnoreCase)

    If isNewSearch Then
        ResetRaffleIncrementalState(False)
        _raffleCurrentLoadKey = newLoadKey
    ElseIf _raffleBaseGridAlreadyBound Then
        Exit Function
    End If

    _raffleIsLoading = True
    _raffleCancelRequested = False

    dvgRaffleandTransfer.Cursor = Cursors.WaitCursor

    Try
        SetRaffleProgress(True, "Preparing raffle data...")

        Dim dtFinal As DataTable = Await Task.Run(Function()
                                                      If _raffleCancelRequested Then Return Nothing

                                                      Dim dtRaw As DataTable = GetRaffleRaw(dateFrom, dateTo, orgCode)

                                                      If dtRaw Is Nothing Then
                                                          Throw New Exception("GetRaffleRaw returned Nothing.")
                                                      End If

                                                      Dim dtPivot As DataTable = PivotRaffle(dtRaw)

                                                      If dtPivot Is Nothing Then
                                                          Throw New Exception("PivotRaffle returned Nothing.")
                                                      End If

                                                      Return dtPivot
                                                  End Function)

        If _raffleCancelRequested OrElse dtFinal Is Nothing Then
            _raffleIsLoading = False
            SetRaffleProgress(False)
            dvgRaffleandTransfer.Cursor = Cursors.Default
            Exit Function
        End If

        _raffleFull = dtFinal

        BindRaffleColumnsOnly()
        _raffleBaseGridAlreadyBound = True

        dvgRaffleandTransfer.Cursor = Cursors.Default

        StartRaffleTimer()

    Catch ex As Exception
        StopRaffleTimer()
        _raffleIsLoading = False
        SetRaffleProgress(False)

        If dvgRaffleandTransfer IsNot Nothing Then
            dvgRaffleandTransfer.Cursor = Cursors.Default
        End If

        MessageBox.Show("Error loading raffle data: " & ex.Message,
                        "Raffle Load",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
    End Try
End Function


'==========================================================
' 2) OPTIONAL: CANCEL LOADING
'==========================================================
Public Sub CancelRaffleIncrementalLoad()
    _raffleCancelRequested = True
    StopRaffleTimer()

    _raffleIsLoading = False
    SetRaffleProgress(False)

    If dvgRaffleandTransfer IsNot Nothing Then
        dvgRaffleandTransfer.Cursor = Cursors.Default
    End If
End Sub


'==========================================================
' 3) BIND COLUMNS FIRST, ROWS WILL BE ADDED PER TICK
'==========================================================
Private Sub BindRaffleColumnsOnly()
    ' VALIDATION
    If _raffleFull Is Nothing Then Throw New Exception("_raffleFull is Nothing.")
    If dvgRaffleandTransfer Is Nothing Then Exit Sub

    _raffleView = _raffleFull.Clone()
    _raffleNextRowIndex = 0

    dvgRaffleandTransfer.SuspendLayout()

    Try
        dvgRaffleandTransfer.DataSource = Nothing
        dvgRaffleandTransfer.Rows.Clear()
        dvgRaffleandTransfer.Columns.Clear()

        dvgRaffleandTransfer.AutoGenerateColumns = True
        dvgRaffleandTransfer.DataSource = _raffleView

        ApplyRaffleArbiterHeaders()
        FormatRaffleGrid_Performance()
        FreezeRaffleColumns()

    Finally
        dvgRaffleandTransfer.ResumeLayout()
    End Try
End Sub


'==========================================================
' 4) TIMER START / STOP
'==========================================================
Private Sub StartRaffleTimer()
    If _raffleFull Is Nothing OrElse _raffleView Is Nothing Then Exit Sub

    StopRaffleTimer()

    _raffleTimer = New Timer()
    _raffleTimer.Interval = RAFFLE_TICK_MS

    RemoveHandler _raffleTimer.Tick, AddressOf RaffleTimer_Tick
    AddHandler _raffleTimer.Tick, AddressOf RaffleTimer_Tick

    _raffleTimer.Start()
End Sub

Private Sub StopRaffleTimer()
    If _raffleTimer IsNot Nothing Then
        Try
            _raffleTimer.Stop()
            RemoveHandler _raffleTimer.Tick, AddressOf RaffleTimer_Tick
            _raffleTimer.Dispose()
        Catch
        End Try
    End If

    _raffleTimer = Nothing
End Sub


'==========================================================
' 5) EACH TICK: ADD NEXT ROWS
'==========================================================
Private Sub RaffleTimer_Tick(sender As Object, e As EventArgs)
    If _raffleCancelRequested Then
        StopRaffleTimer()
        _raffleIsLoading = False
        SetRaffleProgress(False)

        If dvgRaffleandTransfer IsNot Nothing Then
            dvgRaffleandTransfer.Cursor = Cursors.Default
        End If

        Exit Sub
    End If

    If _raffleFull Is Nothing OrElse _raffleView Is Nothing OrElse dvgRaffleandTransfer Is Nothing Then
        StopRaffleTimer()
        _raffleIsLoading = False
        SetRaffleProgress(False)

        If dvgRaffleandTransfer IsNot Nothing Then
            dvgRaffleandTransfer.Cursor = Cursors.Default
        End If

        Exit Sub
    End If

    Dim added As Integer = 0

    dvgRaffleandTransfer.SuspendLayout()

    Try
        While _raffleNextRowIndex < _raffleFull.Rows.Count AndAlso added < RAFFLE_ROWS_PER_TICK
            AddNextRaffleRowToGrid(_raffleNextRowIndex)
            _raffleNextRowIndex += 1
            added += 1
        End While

    Finally
        dvgRaffleandTransfer.ResumeLayout()
    End Try

    SetRaffleProgress(True,
        "Loading raffle data... " &
        _raffleNextRowIndex.ToString("N0") & " / " &
        _raffleFull.Rows.Count.ToString("N0") & " rows")

    UpdateGridRowCountLabel(dvgRaffleandTransfer, lblRaffleTranferResult, "No of Rows: ")

    If _raffleNextRowIndex >= _raffleFull.Rows.Count Then
        StopRaffleTimer()
        _raffleIsLoading = False
        SetRaffleProgress(False)

        If dvgRaffleandTransfer IsNot Nothing Then
            dvgRaffleandTransfer.Cursor = Cursors.Default
        End If

        UpdateGridRowCountLabel(dvgRaffleandTransfer, lblRaffleTranferResult, "No of Rows: ")
    End If
End Sub


'==========================================================
' 6) ADD ONE ROW FROM FULL TABLE TO VIEW TABLE
'==========================================================
Private Sub AddNextRaffleRowToGrid(rowIndex As Integer)
    If _raffleFull Is Nothing Then Exit Sub
    If _raffleView Is Nothing Then Exit Sub
    If rowIndex < 0 OrElse rowIndex >= _raffleFull.Rows.Count Then Exit Sub

    Dim srcRow As DataRow = _raffleFull.Rows(rowIndex)
    Dim newRow As DataRow = _raffleView.NewRow()

    For Each col As DataColumn In _raffleFull.Columns
        If _raffleView.Columns.Contains(col.ColumnName) Then
            newRow(col.ColumnName) = srcRow(col.ColumnName)
        End If
    Next

    _raffleView.Rows.Add(newRow)
End Sub


    '==========================================================
    ' 7) PERFORMANCE FORMATTING
    '==========================================================
    Private Sub FormatRaffleGrid_Performance()
        If dvgRaffleandTransfer Is Nothing Then Exit Sub

        dvgRaffleandTransfer.RowHeadersVisible = False
        dvgRaffleandTransfer.AllowUserToAddRows = False
        dvgRaffleandTransfer.AllowUserToDeleteRows = False
        dvgRaffleandTransfer.ReadOnly = True

        dvgRaffleandTransfer.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None
        dvgRaffleandTransfer.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None

        ' Header stays visible automatically when scrolling vertically
        dvgRaffleandTransfer.ColumnHeadersVisible = True
        dvgRaffleandTransfer.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.True
        dvgRaffleandTransfer.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.EnableResizing
        dvgRaffleandTransfer.ColumnHeadersHeight = 60

        For Each col As DataGridViewColumn In dvgRaffleandTransfer.Columns
            ' IMPORTANT:
            ' No frozen columns anymore.
            ' Only the header should remain visible.
            col.Frozen = False
            col.SortMode = DataGridViewColumnSortMode.NotSortable

            Select Case col.Name.ToUpperInvariant()
                Case "RAB"
                    col.Width = 80

                Case "DOCKET NUMBER"
                    col.Width = 180

                Case "EVENT"
                    col.Width = 110

                Case "EVENT DATE"
                    col.Width = 150
                    col.DefaultCellStyle.Format = "yyyy-MM-dd HH:mm"

                Case Else
                    ' Arbiter columns
                    col.Width = 170
            End Select
        Next

        dvgRaffleandTransfer.HorizontalScrollingOffset = 0
    End Sub


    '==========================================================
    ' 8) PROGRESS LABEL
    '==========================================================
    Private Sub SetRaffleProgress(isVisible As Boolean, Optional message As String = "")
    If lblRaffleProgress Is Nothing Then Exit Sub

    lblRaffleProgress.Text = message
    lblRaffleProgress.Visible = isVisible
    lblRaffleProgress.Refresh()
End Sub


'==========================================================
' 9) RESET FOR RAFFLE INCREMENTAL
'==========================================================
Private Sub ResetRaffleIncrementalState(Optional preserveGrid As Boolean = False)
    _raffleCancelRequested = False
    _raffleIsLoading = False
    _raffleNextRowIndex = 0

    StopRaffleTimer()

    _raffleFull = Nothing
    _raffleView = Nothing

    If Not preserveGrid Then
        _raffleBaseGridAlreadyBound = False
        _raffleCurrentLoadKey = ""

        If dvgRaffleandTransfer IsNot Nothing Then
            dvgRaffleandTransfer.DataSource = Nothing
            dvgRaffleandTransfer.Rows.Clear()
            dvgRaffleandTransfer.Columns.Clear()
            dvgRaffleandTransfer.Refresh()
        End If
    End If

    If lblRaffleProgress IsNot Nothing Then
        lblRaffleProgress.Text = ""
        lblRaffleProgress.Visible = False
    End If
End Sub


'==========================================================
' 10) RESET WHEN USING SAME GRID FOR A DIFFERENT REPORT
'==========================================================
Private Sub ResetRaffleGridForSeparateReport()
    _raffleCancelRequested = True
    _raffleIsLoading = False
    _raffleNextRowIndex = 0
    _raffleBaseGridAlreadyBound = False
    _raffleCurrentLoadKey = ""

    StopRaffleTimer()

    _raffleFull = Nothing
    _raffleView = Nothing

    If dvgRaffleandTransfer IsNot Nothing Then
        dvgRaffleandTransfer.DataSource = Nothing
        dvgRaffleandTransfer.Rows.Clear()
        dvgRaffleandTransfer.Columns.Clear()
        dvgRaffleandTransfer.Refresh()
    End If

    If lblRaffleProgress IsNot Nothing Then
        lblRaffleProgress.Text = ""
        lblRaffleProgress.Visible = False
    End If
End Sub


'==========================================================
' 11) SMALL UTILITY
'==========================================================
Private Function FindColumnIgnoreCase(dt As DataTable, colName As String) As DataColumn
    If dt Is Nothing OrElse dt.Columns Is Nothing Then Return Nothing
    If String.IsNullOrWhiteSpace(colName) Then Return Nothing

    For Each c As DataColumn In dt.Columns
        If String.Equals(c.ColumnName, colName, StringComparison.OrdinalIgnoreCase) Then
            Return c
        End If
    Next

    Return Nothing
End Function

    ' -------------------------
    ' Pivot:
    ' - columns are ordered by ColSortDate ASC
    ' - transfer row creates duplicate column PivotKey = docket__TR
    ' -------------------------
    Private Function PivotRaffle(raw As DataTable) As DataTable
        Dim result As New DataTable()

        result.Columns.Add("RAB", GetType(String))
        result.Columns.Add("Docket Number", GetType(String))
        result.Columns.Add("Event", GetType(String))
        result.Columns.Add("Event Date", GetType(DateTime))

        ' VALIDATION
        If raw Is Nothing Then Return result
        If raw.Rows.Count = 0 Then Return result

        Dim requiredCols As String() = {
        "RAB",
        "LA_ID",
        "Arbiter",
        "PivotKey",
        "Docket Number",
        "ColSortDate",
        "IsTransfer",
        "TransferDateRaw",
        "RAFFLED",
        "StepN"
    }

        Dim missing As New List(Of String)

        For Each c As String In requiredCols
            If Not raw.Columns.Contains(c) Then missing.Add(c)
        Next

        If missing.Count > 0 Then
            Throw New Exception("GetRaffleRaw is missing required column(s): " & String.Join(", ", missing))
        End If

        Dim filtered = raw.AsEnumerable().
        Where(Function(r)
                  Dim arbiterName As String = NormalizeLA(r("Arbiter"))
                  Dim pivotKey As String = SafeStr(r, "PivotKey")

                  Return Not String.IsNullOrWhiteSpace(arbiterName) AndAlso
                         Not String.IsNullOrWhiteSpace(pivotKey)
              End Function).
        ToList()

        If filtered.Count = 0 Then Return result

        '==========================================================
        ' 1) Create arbiter columns
        '==========================================================
        Dim arbiterHeaders As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)

        Dim arbiters = filtered.
        Select(Function(r) New With {
            .ColumnName = BuildRaffleArbiterColumnName(r),
            .DisplayName = NormalizeLA(r("Arbiter")),
            .RAB = SafeStr(r, "RAB")
        }).
        Where(Function(a) Not String.IsNullOrWhiteSpace(a.ColumnName)).
        GroupBy(Function(a) a.ColumnName).
        Select(Function(g) g.First()).
        OrderBy(Function(a) a.RAB).
        ThenBy(Function(a) a.DisplayName).
        ToList()

        For Each a In arbiters
            If Not result.Columns.Contains(a.ColumnName) Then
                result.Columns.Add(a.ColumnName, GetType(String))
            End If

            If Not arbiterHeaders.ContainsKey(a.ColumnName) Then
                arbiterHeaders.Add(a.ColumnName, a.DisplayName)
            End If
        Next

        result.ExtendedProperties("ArbiterHeaders") = arbiterHeaders

        '==========================================================
        ' 2) Create ordered docket/event list
        '==========================================================
        Dim docketEvents = filtered.
        GroupBy(Function(r) SafeStr(r, "PivotKey")).
        Select(Function(g)
                   Dim firstRow As DataRow =
                       g.OrderBy(Function(r)
                                     If r.IsNull("ColSortDate") Then Return DateTime.MinValue
                                     Return Convert.ToDateTime(r("ColSortDate"))
                                 End Function).
                         ThenBy(Function(r)
                                    If r.IsNull("StepN") Then Return 0
                                    Return Convert.ToInt32(r("StepN"))
                                End Function).
                         First()

                   Return New With {
                       .PivotKey = SafeStr(firstRow, "PivotKey"),
                       .RAB = SafeStr(firstRow, "RAB"),
                       .DocketNumber = SafeStr(firstRow, "Docket Number"),
                       .SortDate = If(firstRow.IsNull("ColSortDate"), DateTime.MinValue, Convert.ToDateTime(firstRow("ColSortDate"))),
                       .IsTransfer = (Not firstRow.IsNull("IsTransfer") AndAlso Convert.ToInt32(firstRow("IsTransfer")) = 1)
                   }
               End Function).
        Where(Function(x) Not String.IsNullOrWhiteSpace(x.PivotKey)).
        OrderBy(Function(x) x.SortDate).
        ThenBy(Function(x) x.DocketNumber).
        ToList()

        '==========================================================
        ' 3) Build adjustment map:
        '    PivotKey + ArbiterColumn = "130 (+1)"
        '==========================================================
        Dim adjustmentMap As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)

        For Each r As DataRow In filtered
            Dim pivotKey As String = SafeStr(r, "PivotKey")
            Dim arbiterCol As String = BuildRaffleArbiterColumnName(r)
            Dim raffledValue As String = SafeStr(r, "RAFFLED")

            If String.IsNullOrWhiteSpace(pivotKey) Then Continue For
            If String.IsNullOrWhiteSpace(arbiterCol) Then Continue For
            If String.IsNullOrWhiteSpace(raffledValue) Then Continue For

            Dim mapKey As String = pivotKey & "||" & arbiterCol

            ' Latest wins per pivot/arbiter
            If Not adjustmentMap.ContainsKey(mapKey) Then
                adjustmentMap.Add(mapKey, raffledValue)
            Else
                adjustmentMap(mapKey) = raffledValue
            End If
        Next

        '==========================================================
        ' 4) Initial current number per arbiter
        '    Example: first known "130 (+1)" means starting display is 130.
        '==========================================================
        Dim currentValue As New Dictionary(Of String, Long)(StringComparer.OrdinalIgnoreCase)

        For Each a In arbiters
            Dim firstValue As String =
            filtered.
                Where(Function(r) String.Equals(BuildRaffleArbiterColumnName(r), a.ColumnName, StringComparison.OrdinalIgnoreCase)).
                OrderBy(Function(r)
                            If r.IsNull("ColSortDate") Then Return DateTime.MinValue
                            Return Convert.ToDateTime(r("ColSortDate"))
                        End Function).
                ThenBy(Function(r)
                           If r.IsNull("StepN") Then Return 0
                           Return Convert.ToInt32(r("StepN"))
                       End Function).
                Select(Function(r) SafeStr(r, "RAFFLED")).
                FirstOrDefault(Function(v) Not String.IsNullOrWhiteSpace(v))

            Dim baseNumber As Long = 0

            If TryParseRaffleBaseNumber(firstValue, baseNumber) Then
                currentValue(a.ColumnName) = baseNumber
            End If
        Next

        '==========================================================
        ' 5) Create rows.
        '    Every arbiter cell gets a value.
        '    Affected arbiter gets "130 (+1)".
        '    Then next row uses updated number.
        '==========================================================
        For Each ev In docketEvents
            Dim newRow As DataRow = result.NewRow()

            newRow("RAB") = ev.RAB
            newRow("Docket Number") = ev.DocketNumber
            newRow("Event") = If(ev.IsTransfer, "TRANSFERRED", "FILED")

            If ev.SortDate <> DateTime.MinValue Then
                newRow("Event Date") = ev.SortDate
            End If

            For Each a In arbiters
                Dim colName As String = a.ColumnName
                Dim mapKey As String = ev.PivotKey & "||" & colName

                If adjustmentMap.ContainsKey(mapKey) Then
                    Dim raffledText As String = adjustmentMap(mapKey)

                    ' Show exact affected value, example: 130 (+1)
                    newRow(colName) = raffledText

                    ' Update current value for succeeding rows
                    Dim baseNumber As Long = 0
                    Dim delta As Long = 0

                    If TryParseRaffleBaseNumber(raffledText, baseNumber) Then
                        If TryParseRaffleDelta(raffledText, delta) Then
                            currentValue(colName) = baseNumber + delta
                        Else
                            currentValue(colName) = baseNumber
                        End If
                    End If

                Else
                    ' Not affected on this docket row.
                    ' Keep showing the current running number.
                    If currentValue.ContainsKey(colName) Then
                        newRow(colName) = currentValue(colName).ToString()
                    Else
                        newRow(colName) = ""
                    End If
                End If
            Next

            result.Rows.Add(newRow)
        Next

        Return result
    End Function

    Private Function TryParseRaffleBaseNumber(value As String, ByRef baseNumber As Long) As Boolean
        baseNumber = 0

        If String.IsNullOrWhiteSpace(value) Then Return False

        Dim m As Match = Regex.Match(value.Trim(), "^-?\d+")

        If Not m.Success Then Return False

        Return Long.TryParse(m.Value, baseNumber)
    End Function

    Private Function TryParseRaffleDelta(value As String, ByRef delta As Long) As Boolean
        delta = 0

        If String.IsNullOrWhiteSpace(value) Then Return False

        Dim m As Match = Regex.Match(value, "\(([+-]?\d+)\)")

        If Not m.Success Then Return False

        Return Long.TryParse(m.Groups(1).Value, delta)
    End Function

    Private Function BuildRaffleArbiterColumnName(r As DataRow) As String
        If r Is Nothing Then Return ""

        Dim arbiterName As String = NormalizeLA(r("Arbiter"))

        If String.IsNullOrWhiteSpace(arbiterName) Then Return ""

        Dim laId As Integer = 0

        If r.Table.Columns.Contains("LA_ID") AndAlso Not r.IsNull("LA_ID") Then
            Integer.TryParse(r("LA_ID").ToString(), laId)
        End If

        If laId > 0 Then
            Return "ARB_" & laId.ToString()
        End If

        Dim safeName As String =
        Regex.Replace(arbiterName.ToUpperInvariant(), "[^A-Z0-9]+", "_").Trim("_"c)

        If String.IsNullOrWhiteSpace(safeName) Then Return ""

        Return "ARB_" & safeName
    End Function

    Private Sub ApplyRaffleArbiterHeaders()
    If dvgRaffleandTransfer Is Nothing Then Exit Sub
    If _raffleFull Is Nothing Then Exit Sub
    If Not _raffleFull.ExtendedProperties.ContainsKey("ArbiterHeaders") Then Exit Sub

    Dim headers =
        TryCast(_raffleFull.ExtendedProperties("ArbiterHeaders"),
                Dictionary(Of String, String))

    If headers Is Nothing Then Exit Sub

    For Each col As DataGridViewColumn In dvgRaffleandTransfer.Columns
        If headers.ContainsKey(col.Name) Then
            col.HeaderText = headers(col.Name)
        End If
    Next
End Sub

    ' -------------------------
    ' Header formatting for transfer/ filed columns
    ' -------------------------
    Private Sub ApplyRaffleHeaders(dt As DataTable)
        Dim metas = TryCast(dt.ExtendedProperties("ColMetas"), List(Of ColMeta))
        If metas Is Nothing Then Return

        Dim map = metas.
        Where(Function(m) m IsNot Nothing AndAlso Not String.IsNullOrWhiteSpace(m.Key)).
        GroupBy(Function(m) m.Key).
        ToDictionary(Function(g) g.Key, Function(g) g.First(), StringComparer.OrdinalIgnoreCase)

        For Each col As DataGridViewColumn In dvgRaffleandTransfer.Columns
            If col.Name = "RAB" OrElse col.Name = "Arbiter" Then Continue For
            If Not map.ContainsKey(col.Name) Then Continue For

            Dim m = map(col.Name)

            If m.IsTransfer AndAlso m.TransferDate.HasValue Then
                col.HeaderText = $"{m.Display}{vbCrLf}Transferred: {m.TransferDate.Value:yyyy-MM-dd HH:mm}"
            Else
                col.HeaderText = $"{m.Display}{vbCrLf}Filed: {m.SortDate:yyyy-MM-dd}"
            End If
        Next
    End Sub

    Private Function MergeDuplicatePivotRows(pivot As DataTable) As DataTable
        If pivot Is Nothing OrElse pivot.Rows.Count = 0 Then Return pivot

        Dim merged As DataTable = pivot.Clone()
        Dim map As New Dictionary(Of String, DataRow)(StringComparer.OrdinalIgnoreCase)

        For Each r As DataRow In pivot.Rows
            Dim rab As String = If(r("RAB"), "").ToString().Trim()
            Dim la As String = NormalizeLA(r("Arbiter"))
            Dim key As String = rab & "||" & la

            Dim target As DataRow = Nothing
            If Not map.TryGetValue(key, target) Then
                target = merged.NewRow()
                target("RAB") = rab
                target("Arbiter") = la
                merged.Rows.Add(target)
                map(key) = target
            End If

            For Each col As DataColumn In pivot.Columns
                If col.ColumnName = "RAB" OrElse col.ColumnName = "Arbiter" Then Continue For

                Dim v As String = If(r(col.ColumnName), "").ToString().Trim()
                If String.IsNullOrWhiteSpace(v) Then Continue For

                Dim existing As String = If(target(col.ColumnName), "").ToString().Trim()
                If String.IsNullOrWhiteSpace(existing) Then
                    target(col.ColumnName) = v
                End If
            Next
        Next

        If pivot.ExtendedProperties.ContainsKey("ColMetas") Then
            merged.ExtendedProperties("ColMetas") = pivot.ExtendedProperties("ColMetas")
        End If

        Return merged
    End Function

    ' -------------------------
    ' LA normalizer (optional)
    ' -------------------------

    Private Function NormalizeAndFillRaffledSequence(pivot As DataTable) As DataTable
        If pivot Is Nothing OrElse pivot.Rows.Count = 0 Then Return pivot
        If pivot.Columns.Count <= 2 Then Return pivot

        For Each row As DataRow In pivot.Rows
            Dim hasEffective As Boolean = False
            Dim currentEffective As Long = 0

            Dim firstFound As Boolean = False
            Dim firstBase As Long = 0
            Dim firstColIndex As Integer = -1

            For colIndex As Integer = 2 To pivot.Columns.Count - 1
                Dim colName As String = pivot.Columns(colIndex).ColumnName
                Dim cellRaw As String = If(row(colName), "").ToString()
                Dim cell As String = cellRaw.Replace(ChrW(160), " ").Trim()

                If String.IsNullOrWhiteSpace(cell) Then
                    If hasEffective Then row(colName) = currentEffective.ToString()
                    Continue For
                End If

                Dim baseFromText As Long, delta As Long

                If TryParseDeltaCell(cell, baseFromText, delta) Then
                    Dim baseBefore As Long = If(hasEffective, currentEffective, baseFromText)
                    row(colName) = $"{baseBefore} ({If(delta >= 0, "+", "")}{delta})"
                    currentEffective = baseBefore + delta
                    hasEffective = True

                    If Not firstFound Then
                        firstFound = True
                        firstBase = baseBefore
                        firstColIndex = colIndex
                    End If
                Else
                    Dim v As Long
                    If TryParsePlainNumber(cell, v) Then
                        currentEffective = v
                        hasEffective = True

                        If Not firstFound Then
                            firstFound = True
                            firstBase = v
                            firstColIndex = colIndex
                        End If
                    End If
                End If
            Next

            If firstFound AndAlso firstColIndex > 2 Then
                For colIndex As Integer = 2 To firstColIndex - 1
                    Dim colName As String = pivot.Columns(colIndex).ColumnName
                    Dim v As String = If(row(colName), "").ToString().Trim()
                    If String.IsNullOrWhiteSpace(v) Then
                        row(colName) = firstBase.ToString()
                    End If
                Next
            End If
        Next

        Return pivot
    End Function

    Private Function TryParseDeltaCell(cell As String, ByRef baseVal As Long, ByRef deltaVal As Long) As Boolean
        baseVal = 0 : deltaVal = 0
        Dim s As String = cell.Replace(ChrW(160), " ").Trim()

        ' Base: first integer
        Dim baseMatch As Match = Regex.Match(s, "-?\d+")
        If Not baseMatch.Success OrElse Not Long.TryParse(baseMatch.Value, baseVal) Then Return False

        ' Delta: integer inside parentheses
        Dim deltaMatch As Match = Regex.Match(s, "\(\s*(?<delta>[+-]?\d+)\s*\)")
        If Not deltaMatch.Success OrElse Not Long.TryParse(deltaMatch.Groups("delta").Value, deltaVal) Then Return False

        Return True
    End Function

    Private Function TryParsePlainNumber(cell As String, ByRef value As Long) As Boolean
        value = 0
        Dim s As String = cell.Replace(ChrW(160), " ").Trim()

        Dim m As Match = Regex.Match(s, "-?\d+")
        If Not m.Success Then Return False
        Return Long.TryParse(m.Value, value)
    End Function
    Private Function NormalizeLA(value As Object) As String
        Dim s As String = If(value, "").ToString()
        s = s.Replace(ChrW(160), " ").Trim()
        s = Regex.Replace(s, "\s+", " ")
        s = Regex.Replace(s, "\s*,\s*", ", ")
        Return s.ToUpperInvariant()
    End Function

    Private Function SafeStr(r As DataRow, colName As String) As String
        If r Is Nothing OrElse r.IsNull(colName) Then Return ""
        Return r(colName).ToString().Trim()
    End Function

    Private Function SafeInt(r As DataRow, colName As String) As Integer
        If r Is Nothing OrElse r.IsNull(colName) Then Return 0
        Return Convert.ToInt32(r(colName))
    End Function

    ' Controls assumed:
    ' dtpInternetFROM, dtpInternetTO, cmbInternetRAB, dgvInternet
    ' Optional: cmbInternetPeriod (values: DAILY/WEEKLY/MONTHLY/YEAR)

    Private Sub btnSelectRAB_Click(sender As Object, e As EventArgs) Handles btnSelectRAB.Click
        Dim controllerName As String =
        If(btnSelectRAB.Name.StartsWith("btn"),
           btnSelectRAB.Name.Substring(3),
           btnSelectRAB.Name)

        Dim routeName As String = NameOf(btnSelectRAB_Click).Replace("_Click", "")
        Dim paramsValue As String = BuildInternetUsageAuditParams(0)

        Try
            UpdateGridRowCountLabel(dvgInternetUsage, lblInternetResults, "Internet Usage Results: ")

            'VALIDATION
            If dtpInternetFROM Is Nothing OrElse dtpInternetTO Is Nothing Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "Date filter controls are not available."
            )

                MessageBox.Show("Date filter controls are not available.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Sub
            End If

            If dvgInternetUsage Is Nothing Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "dvgInternet not found."
            )

                MessageBox.Show("dvgInternet not found.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim dateFrom As DateTime = dtpInternetFROM.Value.Date
            Dim dateTo As DateTime = dtpInternetTO.Value.Date

            If dateTo < dateFrom Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "The TO date must be greater than or equal to the FROM date."
            )

                MessageBox.Show("The TO date must be greater than or equal to the FROM date.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim dateToNext As DateTime = dateTo.AddDays(1)

            Dim office As String = ""
            If cmbInternetRAB IsNot Nothing AndAlso cmbInternetRAB.Items.Count > 0 Then
                Dim t As String = If(cmbInternetRAB.Text, "").Trim()
                If Not String.IsNullOrWhiteSpace(t) Then office = t
            End If

            Dim dt As DataTable = GetInternetUsage(dateFrom, dateToNext, office)

            dvgInternetUsage.DataSource = Nothing
            dvgInternetUsage.AutoGenerateColumns = True
            dvgInternetUsage.DataSource = dt
            dvgInternetUsage.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            dvgInternetUsage.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            dvgInternetUsage.ClearSelection()

            paramsValue = BuildInternetUsageAuditParams(dt.Rows.Count)

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "SUCCESS",
            ""
        )

        Catch ex As Exception
            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading internet usage results: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function BuildInternetUsageAuditParams(Optional resultCount As Integer = 0) As String
        Dim dateFromText As String = ""
        Dim dateToText As String = ""
        Dim rabText As String = ""

        If dtpInternetFROM IsNot Nothing Then
            dateFromText = dtpInternetFROM.Value.ToString("yyyy-MM-dd")
        End If

        If dtpInternetTO IsNot Nothing Then
            dateToText = dtpInternetTO.Value.ToString("yyyy-MM-dd")
        End If

        If cmbInternetRAB IsNot Nothing Then
            rabText = If(cmbInternetRAB.Text, "").Trim()
        End If

        Return "DateFrom=" & dateFromText &
           "; DateTo=" & dateToText &
           "; RAB=" & rabText &
           "; Result=" & resultCount.ToString()
    End Function

    Private Function GetInternetUsage(dateFrom As DateTime,
                                  dateToNext As DateTime,
                                  office As String) As DataTable

        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            Throw New Exception("Connection string is not set.")
        End If

        Dim dt As New DataTable()
        Dim sql As String = GetInternetUsageSql()

        ' "ALL" means no filter
        Dim officeFilter As String = If(office, "").Trim()
        If officeFilter.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then
            officeFilter = ""
        End If

        Using con As New MySqlConnection(ms_connection2)
            Using cmd As New MySqlCommand(sql, con)
                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToNext", MySqlDbType.DateTime).Value = dateToNext
                cmd.Parameters.Add("@Office", MySqlDbType.VarChar).Value = officeFilter

                Using da As New MySqlDataAdapter(cmd)
                    con.Open()
                    da.Fill(dt)
                End Using
            End Using
        End Using

        Return dt
    End Function

    Private Function GetInternetUsageSql() As String
        Return "
WITH up1 AS (
  SELECT Device, Office, DateRecorded, UpstreamData
  FROM (
    SELECT Device, Office, DateRecorded, UpstreamData,
           ROW_NUMBER() OVER (PARTITION BY UpstreamData ORDER BY DateRecorded DESC, pointer ASC) rn
    FROM main_nlrc_db.Z_Upstream
    WHERE DateRecorded >= @DateFrom
      AND DateRecorded < @DateToNext
      AND (@Office = '' OR Office = @Office)
  ) x
  WHERE rn = 1
),
down1 AS (
  SELECT Device, Office, DateRecorded, DownstreamData
  FROM (
    SELECT Device, Office, DateRecorded, DownstreamData,
           ROW_NUMBER() OVER (PARTITION BY DownstreamData ORDER BY DateRecorded DESC, pointer ASC) rn
    FROM main_nlrc_db.Z_Downstream
    WHERE DateRecorded >= @DateFrom
      AND DateRecorded < @DateToNext
      AND (@Office = '' OR Office = @Office)
  ) x
  WHERE rn = 1
),
u AS (
  SELECT Device, Office, UpstreamData / 1000000 AS Up_MB, 0 AS Down_MB
  FROM up1

  UNION ALL

  SELECT Device, Office, 0 AS Up_MB, DownstreamData / 1000000 AS Down_MB
  FROM down1
)
SELECT
  Device,
  Office,
  CAST(ROUND(SUM(Up_MB), 2) AS DECIMAL(18,2)) AS Up_MB,
  CAST(ROUND(SUM(Down_MB), 2) AS DECIMAL(18,2)) AS Down_MB
FROM u
GROUP BY Device, Office
ORDER BY Office, Device;"
    End Function

    Private Sub btnRaffleChange_Click(sender As Object, e As EventArgs) Handles btnRaffleChange.Click
        Dim controllerName As String =
        If(btnRaffleChange.Name.StartsWith("btn"),
           btnRaffleChange.Name.Substring(3),
           btnRaffleChange.Name)

        Dim routeName As String = NameOf(btnRaffleChange_Click).Replace("_Click", "")

        Dim dateFrom As DateTime = dtpRaffleChangesFROM.Value.Date
        Dim dateTo As DateTime = dtpRaffleChangesTO.Value.Date
        Dim dateToExclusive As DateTime = dateTo.AddDays(1)

        Dim paramsValue As String =
        "DateFrom=" & dateFrom.ToString("yyyy-MM-dd") &
        "; DateTo=" & dateTo.ToString("yyyy-MM-dd")

        Try
            UpdateGridRowCountLabel(dvgRaffleChange, lblRaffleChangeResult, "Viewer Results: ")

            If dateTo < dateFrom Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Generate",
                routeName,
                paramsValue,
                "FAILED",
                "The TO date cannot be earlier than the FROM date."
            )

                MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            Dim dt As DataTable = GetRaffleChangeHistory(dateFrom, dateToExclusive)

            dvgRaffleChange.AutoGenerateColumns = True
            dvgRaffleChange.DataSource = dt

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Generate",
            routeName,
            paramsValue,
            "SUCCESS",
            ""
        )

        Catch ex As Exception
            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Generate",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading raffle change history: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    ' =========================
    ' DATE HELPERS (String-based)
    ' =========================
    Private Function GetMonthYearStart(monthText As String, yearText As String) As DateTime
        Dim m As Integer = ParseMonthValue(If(monthText, ""))
        Dim y As Integer

        If Not Integer.TryParse(If(yearText, "").Trim(), y) Then
            Throw New ArgumentException("Invalid year value: " & yearText)
        End If

        Return New DateTime(y, m, 1)
    End Function

    Private Function GetMonthYearEndExclusive(monthText As String, yearText As String) As DateTime
        Return GetMonthYearStart(monthText, yearText).AddMonths(1)
    End Function

    Private Function ParseMonthValue(monthText As String) As Integer
        Dim t As String = If(monthText, "").Trim()

        ' numeric month 1..12 (also supports 01..12)
        Dim m As Integer
        If Integer.TryParse(t, m) AndAlso m >= 1 AndAlso m <= 12 Then
            Return m
        End If

        ' month name "January" / "Jan"
        Dim d As DateTime
        If DateTime.TryParseExact(t, "MMMM", CultureInfo.InvariantCulture, DateTimeStyles.None, d) Then
            Return d.Month
        End If
        If DateTime.TryParseExact(t, "MMM", CultureInfo.InvariantCulture, DateTimeStyles.None, d) Then
            Return d.Month
        End If

        Throw New ArgumentException("Invalid month value: " & monthText)
    End Function

    ' =========================
    ' QUERY RUNNER
    ' =========================
    Private Function GetRaffleChangeHistory(dateFrom As DateTime, dateToExclusive As DateTime) As DataTable
        Dim dt As New DataTable()

        Dim sql As String =
"SELECT
    CAST(
        SUBSTRING_INDEX(
            SUBSTRING_INDEX(h.txn, ': ', -1),
            ':',
            1
        ) AS UNSIGNED
    ) AS arbiter_id,

    UPPER(
        CONCAT(
            a.lname, ', ',
            a.fname, ' ',
            IFNULL(a.mname, '')
        )
    ) AS arbiter_name,

    CASE
        WHEN h.txn LIKE '%none->%' THEN 'NONE'
        WHEN h.txn LIKE '%->%' THEN
            CAST(
                SUBSTRING_INDEX(
                    SUBSTRING_INDEX(h.txn, '->', 1),
                    ':',
                    -1
                ) AS UNSIGNED
            )
        ELSE 'NONE'
    END AS `from`,

    CASE
        WHEN h.txn LIKE '%->%' THEN
            CAST(
                SUBSTRING_INDEX(
                    SUBSTRING_INDEX(h.txn, '->', -1),
                    '/',
                    1
                ) AS UNSIGNED
            )
        ELSE 'NONE'
    END AS change_weight,

    h.status,
    u.username AS changed_by,
    h.recorded_date AS changed_date,
    h.txn AS Remarks

FROM main_nlrc_db.arbiter_raffle_load_history h

LEFT JOIN ects_core.users a
    ON a.user_id = CAST(
        SUBSTRING_INDEX(
            SUBSTRING_INDEX(h.txn, ': ', -1),
            ':',
            1
        ) AS UNSIGNED
    )

LEFT JOIN ects_core.users u
    ON u.user_id = h.recorded_by

WHERE
    h.recorded_date >= @DateFrom
    AND h.recorded_date < @DateTo
    AND (
        h.txn LIKE 'Updated weights for%'
        OR h.txn LIKE '[System Failsafe] Created load/weights%'
    )

ORDER BY h.recorded_date DESC;"

        Using con As New MySqlConnection(ms_connection2)
            Using cmd As New MySqlCommand(sql, con)
                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateTo", MySqlDbType.DateTime).Value = dateToExclusive

                Using da As New MySqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using
        End Using

        Return dt
    End Function

    Private Async Sub btnRaffleandTransferGenerate_Click(sender As Object, e As EventArgs) Handles btnRaffleandTransferGenerate.Click
        Dim controllerName As String =
        If(btnRaffleandTransferGenerate.Name.StartsWith("btn"),
           btnRaffleandTransferGenerate.Name.Substring(3),
           btnRaffleandTransferGenerate.Name)

        Dim routeName As String = btnRaffleandTransferGenerate.Name & " / " & btnRaffleandTransferGenerate.Name
        Dim paramsValue As String = BuildRaffleAndTransferAuditParams(0)

        Try
            If dtpFROM.Value.Date > dtpTO.Value.Date Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Generate",
                routeName,
                paramsValue,
                "FAILED",
                "The FROM date cannot be later than the TO date."
            )

                MessageBox.Show("The FROM date cannot be later than the TO date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            If rbRaffleHistory IsNot Nothing AndAlso rbRaffleHistory.Checked Then
                routeName = rbRaffleHistory.Name & " / " & btnRaffleandTransferGenerate.Name

                LoadRaffleHistory()

                Dim resultValue As Integer = GetRaffleAndTransferResultForAudit()
                paramsValue = BuildRaffleAndTransferAuditParams(resultValue)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Generate",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbRaffleCount IsNot Nothing AndAlso rbRaffleCount.Checked Then
                routeName = rbRaffleCount.Name & " / " & btnRaffleandTransferGenerate.Name

                Await LoadRaffleCountAsync()

                Dim resultValue As Integer = GetRaffleAndTransferResultForAudit()
                paramsValue = BuildRaffleAndTransferAuditParams(resultValue)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Generate",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            routeName = btnRaffleandTransferGenerate.Name & " / " & btnRaffleandTransferGenerate.Name
            paramsValue = BuildRaffleAndTransferAuditParams(0)

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Generate",
            routeName,
            paramsValue,
            "FAILED",
            "Please select a report option first."
        )

            MessageBox.Show("Please select a report option first.",
                "No Selection",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information)

        Catch ex As Exception
            paramsValue = BuildRaffleAndTransferAuditParams(0)

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Generate",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error generating raffle and transfer report: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function BuildRaffleAndTransferAuditParams(Optional resultValue As Integer = 0) As String
        Dim dateFromText As String = ""
        Dim dateToText As String = ""
        Dim rabText As String = ""

        If dtpFROM IsNot Nothing Then
            dateFromText = dtpFROM.Value.ToString("yyyy-MM-dd")
        End If

        If dtpTO IsNot Nothing Then
            dateToText = dtpTO.Value.ToString("yyyy-MM-dd")
        End If

        If cmbRaffleRAB IsNot Nothing Then
            rabText = If(cmbRaffleRAB.Text, "").Trim()
        End If

        Return "DateFrom=" & dateFromText &
           "; DateTo=" & dateToText &
           "; RAB=" & rabText &
           "; Result=" & resultValue.ToString()
    End Function

    Private Function GetRaffleAndTransferResultForAudit() As Integer
    If dvgRaffleandTransfer Is Nothing Then Return 0

    If TypeOf dvgRaffleandTransfer.DataSource Is DataTable Then
        Return DirectCast(dvgRaffleandTransfer.DataSource, DataTable).Rows.Count
    End If

    If TypeOf dvgRaffleandTransfer.DataSource Is DataView Then
        Return DirectCast(dvgRaffleandTransfer.DataSource, DataView).Count
    End If

    Dim rowCount As Integer = 0

    For Each row As DataGridViewRow In dvgRaffleandTransfer.Rows
        If Not row.IsNewRow Then rowCount += 1
    Next

    Return rowCount
End Function

    Private Async Function LoadRaffleCountAsync() As Task
    Dim dateFrom As Date = dtpFROM.Value.Date
    Dim dateTo As Date = dtpTO.Value.Date

    If dateTo < dateFrom Then
        MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        Exit Function
    End If

    Dim dateToExclusive As Date = dateTo.AddDays(1)

    Dim rab As String = If(cmbRaffleRAB?.Text, "").Trim()

    If rab.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then
        rab = ""
    End If

    Await LoadRaffleIncremental(dateFrom, dateToExclusive, rab)
End Function

    Private Sub LoadRaffleHistory()
        ResetRaffleGridForSeparateReport()

        ' --- Date range from DateTimePickers ---
        Dim dateFrom As Date = dtpFROM.Value.Date
        Dim dateTo As Date = dtpTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                "Invalid Date Range",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error)
            Exit Sub
        End If

        ' Make TO inclusive
        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' Optional RAB filter: ALL = no filter
        Dim rab As String = If(cmbRaffleRAB?.Text, "").Trim()
        If rab.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then rab = ""

        Dim sql As String =
"SELECT
    dt.transfer_id AS `Transfer ID`,
    c.docket_number AS `Docket Number`,
    TRIM(
        SUBSTRING_INDEX(
            SUBSTRING_INDEX(dt.remarks,'(', -1),
        ')',1)
    ) AS `Transfer Type`,
    dt.org_code_from AS `From RAB`,
    dt.org_code_to   AS `To RAB`,
    UPPER(CONCAT_WS(' ', u.fname, u.mname, u.lname))  AS `Processed By (From)`,
    UPPER(CONCAT_WS(' ', uf.fname, uf.mname, uf.lname)) AS `Processed By (To)`,
    dt.date_requested AS `Date Requested`,
    dt.date_processed AS `Date Processed`,
    dt.remarks AS `Remarks`,
    dt.status_code AS `Status`
FROM ects.docket_transfer dt
LEFT JOIN ects.cases c
    ON c.docket_id = dt.docket_id
LEFT JOIN ects_core.users u
    ON u.user_id = dt.process_by_from
LEFT JOIN ects_core.users uf
    ON uf.user_id = dt.process_by_to
WHERE
    dt.date_requested >= @DateFrom
    AND dt.date_requested <  @DateToExclusive
    AND (
        @RAB = ''
        OR dt.org_code_from = @RAB
        OR dt.org_code_to = @RAB
    )
ORDER BY dt.date_requested DESC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@RAB", MySqlDbType.VarChar).Value = rab

                Dim dt As New DataTable()

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgRaffleandTransfer.AutoGenerateColumns = True
                dvgRaffleandTransfer.DataSource = dt
                dvgRaffleandTransfer.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgRaffleandTransfer.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading raffle history: " & ex.Message,
                "Database Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub LoadIndustryClassifications()
        Dim dt As New DataTable()

        Dim sql As String =
        "SELECT industry_classification_id, industry_classification_name " &
        "FROM ects.param_industry_classifications " &
        "ORDER BY industry_classification_name;"

        Using con As New MySqlConnection(ms_connection2)
            Using cmd As New MySqlCommand(sql, con)
                Using da As New MySqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using
        End Using

        ' Add ALL option
        Dim allRow As DataRow = dt.NewRow()
        allRow("industry_classification_id") = 0
        allRow("industry_classification_name") = "ALL"
        dt.Rows.InsertAt(allRow, 0)

        cmbIndustryClass.DisplayMember = "industry_classification_name"
        cmbIndustryClass.ValueMember = "industry_classification_id"
        cmbIndustryClass.DataSource = dt

        cmbIndustryClass.SelectedValue = 0 ' default ALL
    End Sub

    Private Sub btnRaffleSearch_Click(sender As Object, e As EventArgs) Handles btnRaffleSearch.Click
        Dim controllerName As String =
        If(btnRaffleSearch.Name.StartsWith("btn"),
           btnRaffleSearch.Name.Substring(3),
           btnRaffleSearch.Name)

        Dim routeName As String = NameOf(btnRaffleSearch_Click).Replace("_Click", "")
        Dim docketNo As String = If(tbRaffleSearch.Text, "").Trim()
        Dim paramsValue As String = "Keyword=" & docketNo

        Try
            ClearGrid(dvgRaffleandTransfer)

            If docketNo = "" Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "Please enter a docket number to search."
            )

                MessageBox.Show("Please enter a docket number to search.",
                        "Missing Docket Number",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim sql As String =
"SELECT
    dt.transfer_id AS `Transfer ID`,
    c.docket_number AS `Docket Number`,
    mtv.TV_type AS `Transfer Type`,
    dt.org_code_from AS `From RAB`,
    dt.org_code_to   AS `To RAB`,
    CONCAT_WS(' ', u.fname, u.mname, u.lname)  AS `Processed By (From)`,
    CONCAT_WS(' ', uf.fname, uf.mname, uf.lname) AS `Processed By (To)`,
    dt.date_requested AS `Date Requested`,
    dt.date_processed AS `Date Processed`,
    dt.remarks AS `Remarks`,
    dt.status_code AS `Status`
FROM ects.docket_transfer dt
LEFT JOIN ects.cases c
    ON c.docket_id = dt.docket_id
LEFT JOIN ects_core.users u
    ON u.user_id = dt.process_by_from
LEFT JOIN ects_core.users uf
    ON uf.user_id = dt.process_by_to
LEFT JOIN main_nlrc_db.M_TransferValues mtv
    ON mtv.TV_type = TRIM(
        SUBSTRING_INDEX(
            SUBSTRING_INDEX(dt.remarks,'(', -1),
        ')',1)
    )
WHERE
    c.docket_number = @DocketNumber
ORDER BY dt.date_requested DESC;"

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@DocketNumber", MySqlDbType.VarChar).Value = docketNo

                Dim dt As New DataTable()

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgRaffleandTransfer.DataSource = dt
                dvgRaffleandTransfer.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgRaffleandTransfer.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            End Using

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "SUCCESS",
            ""
        )

        Catch ex As Exception
            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading raffle search results: " & ex.Message,
                    "Database Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
        ResetRaffleGridForSeparateReport()
    End Sub

    Private Sub btnRABMailingCount_Click(sender As Object, e As EventArgs)
        UpdateGridRowCountLabel(dvgWithMailing, lblMailingResults, "Viewer Results: ", lblMailingCases, "Total No of Cases: ")

        ' Clear old data
        If dvgWithMailing.DataSource IsNot Nothing Then dvgWithMailing.DataSource = Nothing
        dvgWithMailing.Rows.Clear()
        dvgWithMailing.Columns.Clear()

        ' --- Date range from DateTimePickers ---
        Dim dateFrom As Date = dtpMailingFROM.Value.Date
        Dim dateTo As Date = dtpMailingTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' Make TO inclusive (handles time portion)
        Dim dateToExclusive As Date = dateTo.AddDays(1)

        Dim sql As String =
"SELECT
    dc.RAB,
    dc.Month,
    dc.dispositions_created AS `Dispositions Created`,
    IFNULL(x.total_cases, 0) AS `Total Cases`,
    ROUND(IFNULL(x.total_cases, 0) / NULLIF(dc.dispositions_created, 0) * 100, 2) AS `Percentage`,
    IFNULL(x.Decided, 0)     AS `Decided`,
    ROUND(IFNULL(x.Decided, 0) / NULLIF(dc.dispositions_created, 0) * 100, 2) AS `Decided %`,
    IFNULL(x.`Order`, 0)     AS `Order`,
    ROUND(IFNULL(x.`Order`, 0) / NULLIF(dc.dispositions_created, 0) * 100, 2) AS `Order %`,
    IFNULL(x.Settled, 0)     AS `Settled`,
    ROUND(IFNULL(x.Settled, 0) / NULLIF(dc.dispositions_created, 0) * 100, 2) AS `Settled %`
FROM (
    SELECT
        d2.org_code AS RAB,
        DATE_FORMAT(dd2.created_date, '%Y-%m') AS Month,
        COUNT(*) AS dispositions_created
    FROM ects.docket_disposition dd2
    JOIN ects.dockets d2
        ON d2.docket_id = dd2.docket_id
    WHERE dd2.created_date >= @DateFrom
      AND dd2.created_date <  @DateToExclusive
    GROUP BY d2.org_code, DATE_FORMAT(dd2.created_date, '%Y-%m')
) dc

LEFT JOIN (
    SELECT
        d.org_code AS RAB,
        DATE_FORMAT(dm.recorded_date, '%Y-%m') AS Month,

        COUNT(DISTINCT d.docket_number) AS total_cases,

        COUNT(DISTINCT CASE WHEN dm.mailing_details = 'MAILED' AND pdt.disposition_type = 'Decided' THEN d.docket_number END) AS Decided,
        COUNT(DISTINCT CASE WHEN dm.mailing_details = 'MAILED' AND pdt.disposition_type = 'Order'   THEN d.docket_number END) AS `Order`,
        COUNT(DISTINCT CASE WHEN dm.mailing_details = 'MAILED' AND pdt.disposition_type = 'Settled' THEN d.docket_number END) AS Settled

    FROM main_nlrc_db.decision_mailing dm
    JOIN ects.dockets d
        ON d.docket_id = dm.docket_id

    /* latest disposition per docket to avoid duplicates */
    LEFT JOIN (
        SELECT x1.*
        FROM ects.docket_disposition x1
        JOIN (
            SELECT docket_id, MAX(disposition_id) AS max_id
            FROM ects.docket_disposition
            GROUP BY docket_id
        ) x2
          ON x2.docket_id = x1.docket_id
         AND x2.max_id    = x1.disposition_id
    ) dd
      ON dd.docket_id = d.docket_id

    LEFT JOIN ects.param_disposition_types pdt
      ON pdt.disposition_type_id = dd.disposition_type_id

    WHERE dm.recorded_date >= @DateFrom
      AND dm.recorded_date <  @DateToExclusive

    GROUP BY d.org_code, DATE_FORMAT(dm.recorded_date, '%Y-%m')
) x
  ON x.RAB = dc.RAB
 AND x.Month = dc.Month

ORDER BY dc.RAB, dc.Month;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgWithMailing.DataSource = dt
                dvgWithMailing.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgWithMailing.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading mailing count: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub


    Private Sub dvgMailingCount_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dvgWithMailing.CellClick
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        Dim col = dvgWithMailing.Columns(e.ColumnIndex)
        Dim headerText As String = Convert.ToString(col.HeaderText).Trim()

        ' Only react if clicked column is "Total Cases"
        If Not String.Equals(headerText, "Total Cases", StringComparison.OrdinalIgnoreCase) AndAlso
       Not String.Equals(headerText, "Total", StringComparison.OrdinalIgnoreCase) Then
            Exit Sub
        End If

        ' If clicked value is 0, do nothing
        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(dvgWithMailing.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        ' Get org_code from the clicked row
        Dim orgCode As String = Convert.ToString(dvgWithMailing.Rows(e.RowIndex).Cells("RAB").Value).Trim()
        If orgCode = "" Then Exit Sub

        ' --- Date range from DateTimePickers ---
        Dim dateFrom As Date = dtpMailingFROM.Value.Date
        Dim dateTo As Date = dtpMailingTO.Value.Date
        If dateTo < dateFrom Then
            MessageBox.Show("Invalid date range.", "Invalid Filters",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        ' inclusive TO
        Dim dateToExclusive As Date = dateTo.AddDays(1)

        Dim dtDetails As DataTable = GetMailingDetailsByOrg(orgCode, dateFrom, dateToExclusive)
        ShowDataGridPopup(dtDetails, $"Mailing Details - {orgCode}")
    End Sub

    Private Function GetMailingDetailsByOrg(orgCode As String,
                                       dateFrom As Date,
                                       dateToExclusive As Date) As DataTable

        Dim sql As String =
"SELECT DISTINCT
    d.docket_number AS `Docket Number`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IF(u.mname IS NULL OR u.mname = '', '', u.mname))) AS `Labor Arbiter`,
    m.recorded_date AS `Mailing Date`,
    m.mailing_details AS `Mailing Details`,
    m.service_type AS `Service Type`,
    m.received_date AS `Received Date`,
    m.service_typeR AS `Service Type Respondent`,
    m.received_dateR AS `Received Date Respondent`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Status`
FROM main_nlrc_db.decision_mailing AS m
JOIN ects.dockets AS d
    ON d.docket_id = m.docket_id

LEFT JOIN ects.cases AS c
    ON c.docket_id = d.docket_id
   AND c.case_type_code = 'CASE'
   AND c.process_by IS NOT NULL

LEFT JOIN ects_core.users AS u
    ON u.user_id = c.process_by

LEFT JOIN (
    SELECT x1.*
    FROM ects.docket_disposition x1
    JOIN (
        SELECT docket_id, MAX(disposition_id) AS max_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x2
      ON x2.docket_id = x1.docket_id
     AND x2.max_id    = x1.disposition_id
) dd
  ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types AS pdt
  ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    d.org_code = @OrgCode
    AND m.recorded_date >= @DateFrom
    AND m.recorded_date <  @DateToExclusive
    AND m.mailing_details = 'MAILED'

ORDER BY
    m.recorded_date ASC, d.docket_number ASC;"

        Dim dt As New DataTable()

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode
                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading mailing details: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try

        Return dt
    End Function

    Private Sub btnArbiterMailingCount_Click(sender As Object, e As EventArgs)
        UpdateGridRowCountLabel(dvgWithMailing, lblMailingResults, "Viewer Results: ")

        ' Clear old data
        If dvgWithMailing.DataSource IsNot Nothing Then dvgWithMailing.DataSource = Nothing
        dvgWithMailing.Rows.Clear()
        dvgWithMailing.Columns.Clear()

        ' --- Date range from DateTimePickers ---
        Dim dateFrom As Date = dtpMailingFROM.Value.Date
        Dim dateTo As Date = dtpMailingTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' Make TO inclusive (handles recorded_date/created_date with time)
        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' Optional RAB filter (blank = all)
        Dim orgCode As String = If(cmbMailingRAB?.Text, "").Trim()

        Dim sql As String =
"SELECT
    dc.RAB,
    dc.ArbiterId,
    dc.Arbiter,
    dc.Month,
    dc.dispositions_created AS `Dispositions Created`,
    IFNULL(x.total_cases, 0) AS `Arbiter Total`,
    ROUND(IFNULL(x.total_cases, 0) / NULLIF(dc.dispositions_created, 0) * 100, 2) AS `Percentage`,

    IFNULL(x.Decided, 0) AS `Decided`,
    ROUND(IFNULL(x.Decided, 0) / NULLIF(dc.dispositions_created, 0) * 100, 2) AS `Decided %`,

    IFNULL(x.`Order`, 0) AS `Order`,
    ROUND(IFNULL(x.`Order`, 0) / NULLIF(dc.dispositions_created, 0) * 100, 2) AS `Order %`,

    IFNULL(x.Settled, 0) AS `Settled`,
    ROUND(IFNULL(x.Settled, 0) / NULLIF(dc.dispositions_created, 0) * 100, 2) AS `Settled %`

FROM (
    /* dispositions created per RAB + Arbiter + Month */
    SELECT
        d2.org_code AS RAB,
        u2.user_id  AS ArbiterId,
        UPPER(CONCAT(u2.lname, ', ', u2.fname, ' ', IF(u2.mname IS NULL OR u2.mname = '', '', u2.mname))) AS Arbiter,
        DATE_FORMAT(dd2.created_date, '%Y-%m') AS Month,
        COUNT(*) AS dispositions_created
    FROM ects.docket_disposition dd2
    JOIN ects.dockets d2
        ON d2.docket_id = dd2.docket_id
    JOIN ects.cases c2
        ON c2.docket_id = d2.docket_id
    JOIN ects_core.users u2
        ON u2.user_id = c2.process_by
    JOIN ects_core.user_roles ur2
        ON ur2.user_id = u2.user_id
    WHERE dd2.created_date >= @DateFrom
      AND dd2.created_date <  @DateToExclusive
      AND c2.process_by IS NOT NULL
      AND c2.case_type_code = 'CASE'
      AND ur2.role_code = 'LABOR_ARBITER'
      AND u2.status = 'STATUS_ACTIVE'
      AND (@OrgCode = '' OR d2.org_code = @OrgCode)
    GROUP BY
        d2.org_code, u2.user_id, u2.lname, u2.fname, u2.mname,
        DATE_FORMAT(dd2.created_date, '%Y-%m')
) dc

LEFT JOIN (
    /* mailed counts per RAB + Arbiter + Month (using latest disposition per docket) */
    SELECT
        d.org_code AS RAB,
        u.user_id  AS ArbiterId,
        DATE_FORMAT(dm.recorded_date, '%Y-%m') AS Month,

        COUNT(DISTINCT d.docket_number) AS total_cases,

        COUNT(DISTINCT CASE WHEN dm.mailing_details = 'MAILED' AND pdt.disposition_type = 'Decided' THEN d.docket_number END) AS Decided,
        COUNT(DISTINCT CASE WHEN dm.mailing_details = 'MAILED' AND pdt.disposition_type = 'Order'   THEN d.docket_number END) AS `Order`,
        COUNT(DISTINCT CASE WHEN dm.mailing_details = 'MAILED' AND pdt.disposition_type = 'Settled' THEN d.docket_number END) AS Settled

    FROM main_nlrc_db.decision_mailing dm
    JOIN ects.dockets d
        ON d.docket_id = dm.docket_id
    JOIN ects.cases c
        ON c.docket_id = d.docket_id
    JOIN ects_core.users u
        ON u.user_id = c.process_by
    JOIN ects_core.user_roles ur
        ON ur.user_id = u.user_id

    /* latest disposition per docket to avoid duplicates */
    LEFT JOIN (
        SELECT x1.*
        FROM ects.docket_disposition x1
        JOIN (
            SELECT docket_id, MAX(disposition_id) AS max_id
            FROM ects.docket_disposition
            GROUP BY docket_id
        ) x2
          ON x2.docket_id = x1.docket_id
         AND x2.max_id    = x1.disposition_id
    ) dd
      ON dd.docket_id = d.docket_id

    LEFT JOIN ects.param_disposition_types pdt
      ON pdt.disposition_type_id = dd.disposition_type_id

    WHERE dm.recorded_date >= @DateFrom
      AND dm.recorded_date <  @DateToExclusive
      AND c.process_by IS NOT NULL
      AND c.case_type_code = 'CASE'
      AND ur.role_code = 'LABOR_ARBITER'
      AND u.status = 'STATUS_ACTIVE'
      AND (@OrgCode = '' OR d.org_code = @OrgCode)

    GROUP BY
        d.org_code, u.user_id, DATE_FORMAT(dm.recorded_date, '%Y-%m')
) x
  ON x.RAB = dc.RAB
 AND x.ArbiterId = dc.ArbiterId
 AND x.Month = dc.Month

ORDER BY dc.RAB, dc.Arbiter, dc.Month;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgWithMailing.DataSource = dt
                dvgWithMailing.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgWithMailing.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                ' optional: hide ArbiterId
                If dvgWithMailing.Columns.Contains("ArbiterId") Then
                    dvgWithMailing.Columns("ArbiterId").Visible = False
                End If

            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading arbiter mailing count: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub dvgMailing_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dvgWithMailing.CellClick
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        Dim col = dvgWithMailing.Columns(e.ColumnIndex)
        Dim headerText As String = Convert.ToString(col.HeaderText).Trim()
        Dim colName As String = Convert.ToString(col.Name).Trim()

        ' click only the "Total Cases" column (or your old "Arbiter Total" name)
        If Not String.Equals(colName, "Arbiter Total", StringComparison.OrdinalIgnoreCase) AndAlso
       Not String.Equals(headerText, "Arbiter Total", StringComparison.OrdinalIgnoreCase) Then
            Exit Sub
        End If

        ' If clicked value is 0, do nothing
        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(dvgWithMailing.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        Dim rab As String = Convert.ToString(dvgWithMailing.Rows(e.RowIndex).Cells("RAB").Value).Trim()
        If rab = "" Then Exit Sub

        Dim arbiterId As Integer = 0
        Integer.TryParse(Convert.ToString(dvgWithMailing.Rows(e.RowIndex).Cells("ArbiterId").Value), arbiterId)
        If arbiterId <= 0 Then Exit Sub

        ' --- Date range from DateTimePickers (same as btnArbiterMailingCount) ---
        Dim dateFrom As Date = dtpMailingFROM.Value.Date
        Dim dateTo As Date = dtpMailingTO.Value.Date
        If dateTo < dateFrom Then
            MessageBox.Show("Invalid date range.", "Invalid Filters",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If
        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' Status filter (blank/ALL = no filter)
        Dim status As String = If(cmbMailingStatus?.Text, "").Trim()

        Dim dt As DataTable = GetArbiterMailingDetails(rab, arbiterId, dateFrom, dateToExclusive, status)

        ShowDataGridPopup(dt, $"Mailing Details - {rab}")
    End Sub

    Private Function GetArbiterMailingDetails(rab As String,
                                         arbiterId As Integer,
                                         dateFrom As Date,
                                         dateToExclusive As Date,
                                         dispositionStatus As String) As DataTable

        Dim sql As String =
"SELECT
    e.docket_number AS `Docket Number`,
    m.recorded_date AS `Mailing Date`,
    m.service_type AS `Service Type`,
    m.received_date AS `Received Date`,
    m.service_typeR AS `Service Type Respondent`,
    m.received_dateR AS `Received Date Respondent`,
    pdt.disposition_type AS `Status`
FROM main_nlrc_db.decision_mailing m
JOIN ects.cases e
    ON m.docket_id = e.docket_id
JOIN ects.dockets d
    ON d.docket_id = e.docket_id

-- latest disposition per docket (prevents duplicates)
LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MaxDate
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) xm
        ON bb.docket_id = xm.docket_id
       AND bb.disposition_id = xm.MaxDate
) dd
    ON dd.docket_id = e.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    d.org_code = @RAB
    AND e.process_by = @ArbiterId
    AND m.recorded_date >= @DateFrom
    AND m.recorded_date <  @DateToExclusive
    AND (@Status = '' OR UPPER(@Status) = 'ALL' OR pdt.disposition_type = @Status)

ORDER BY
    m.recorded_date ASC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.Add("@RAB", MySqlDbType.VarChar).Value = rab
            cmd.Parameters.Add("@ArbiterId", MySqlDbType.Int32).Value = arbiterId
            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
            cmd.Parameters.Add("@Status", MySqlDbType.VarChar).Value = If(dispositionStatus, "").Trim()

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function

    Private Sub dvgCOF_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dvgCertificateofFinality.CellClick
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        Dim headerText As String = Convert.ToString(dvgCertificateofFinality.Columns(e.ColumnIndex).HeaderText).Trim()
        If Not String.Equals(headerText, "TOTAL FINALITY", StringComparison.OrdinalIgnoreCase) Then Exit Sub

        ' If value is 0, do nothing
        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(dvgCertificateofFinality.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        ' Get RAB from selected row
        Dim orgCode As String = Convert.ToString(dvgCertificateofFinality.Rows(e.RowIndex).Cells("RAB").Value).Trim()
        If orgCode = "" Then Exit Sub

        ' Date range from pickers (same as summary)
        Dim dateFrom As Date = dtpCOFFROM.Value.Date
        Dim dateTo As Date = dtpCOFTO.Value.Date
        If dateTo < dateFrom Then Exit Sub
        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' Load details
        Dim dt As DataTable = GetCOFDetailsByOrg(orgCode, dateFrom, dateToExclusive)

        ShowDataGridPopup(dt, $"COF Details - {orgCode}")
    End Sub


    Private Function GetCOFDetailsByOrg(orgCode As String, dateFrom As Date, dateToExclusive As Date) As DataTable

        Dim sql As String =
"SELECT
    d.docket_number AS `DOCKET NUMBER`,
    d.org_code      AS `RAB`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IF(u.mname IS NULL OR u.mname = '', '', u.mname))) AS `Arbiter`,
    def.date_issued   AS `DATE ISSUED`,
    def.date_finality AS `DATE FINALITY`,
    IFNULL(pdt.disposition_type, 'Pending') AS `STATUS`,
    def.dispositive_portion AS `REMARKS`
FROM main_nlrc_db.docket_entry_finality_history def
JOIN ects.dockets d
    ON d.docket_id = def.docket_id

LEFT JOIN ects.cases c
    ON c.docket_id = d.docket_id
   AND c.case_type_code = 'CASE'
   AND c.process_by IS NOT NULL

LEFT JOIN ects_core.users u
    ON u.user_id = c.process_by

/* reference-style: direct join (NOT latest) */
LEFT JOIN ects.docket_disposition dd
    ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    d.org_code = @OrgCode
    AND def.date_issued >= @DateFrom
    AND def.date_issued <  @DateToExclusive
    AND def.date_finality IS NOT NULL
    AND def.date_finality <> '0000-00-00'
    AND def.date_finality <> '0000-00-00 00:00:00'

ORDER BY def.date_issued ASC, d.docket_number ASC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode
            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function

    Private Sub dvgCOF1_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dvgCertificateofFinality.CellClick
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        ' Only react when clicking the count column
        Dim colName As String = dvgCertificateofFinality.Columns(e.ColumnIndex).Name
        Dim colHeader As String = dvgCertificateofFinality.Columns(e.ColumnIndex).HeaderText

        If Not colName.Equals("No of Arbiter Cases", StringComparison.OrdinalIgnoreCase) AndAlso
       Not colHeader.Equals("No of Arbiter Cases", StringComparison.OrdinalIgnoreCase) Then
            Exit Sub
        End If

        ' Get Arbiter name from the bound row
        Dim drv As DataRowView = TryCast(dvgCertificateofFinality.Rows(e.RowIndex).DataBoundItem, DataRowView)
        If drv Is Nothing Then
            MessageBox.Show("Row is not data-bound.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        If Not drv.Row.Table.Columns.Contains("Arbiter") Then
            MessageBox.Show("The column 'Arbiter' is missing from the query result.",
                        "Missing Column", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim arbiterName As String = Convert.ToString(drv("Arbiter")).Trim()
        If String.IsNullOrWhiteSpace(arbiterName) Then Exit Sub

        ' ✅ Dates now come from dtpCOFFROM / dtpCOFTO
        Dim dateFrom As Date = dtpCOFFROM.Value.Date
        Dim dateTo As Date = dtpCOFTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' Load details + popup
        Dim dt As DataTable = GetCOFArbiterCaseDetailsByName(arbiterName, dateFrom, dateToExclusive)
        ShowDataGridPopup(dt, $"COF Details | {arbiterName}")
    End Sub

    Private Function GetCOFArbiterCaseDetailsByName(arbiterName As String, dateFrom As Date, dateToExclusive As Date) As DataTable
        Dim sql As String =
"SELECT
        d.org_code AS `RAB`,
        d.docket_number AS `DOCKET NUMBER`,
        def.date_finality AS `DATE FINALITY`,
        pdt.disposition_type AS `DISPOSITION TYPE`,
        def.dispositive_portion AS `DISPOSITIVE PORTION`
    FROM ects.docket_entry_finality def
    JOIN ects.dockets d ON d.docket_id = def.docket_id
    JOIN ects.cases c ON c.docket_id = d.docket_id
    JOIN ects_core.users ur ON ur.user_id = c.process_by
    LEFT JOIN (
        SELECT dd.*
        FROM ects.docket_disposition dd
        JOIN (
            SELECT docket_id,
                   MAX(CONCAT(
                        IFNULL(DATE_FORMAT(date_disposed,'%Y%m%d'),'00000000'), '|',
                        IFNULL(DATE_FORMAT(date_submitted,'%Y%m%d'),'00000000'), '|',
                        LPAD(disposition_id,10,'0')
                   )) AS mx
            FROM ects.docket_disposition
            GROUP BY docket_id
        ) x ON x.docket_id = dd.docket_id
           AND x.mx = CONCAT(
                IFNULL(DATE_FORMAT(dd.date_disposed,'%Y%m%d'),'00000000'), '|',
                IFNULL(DATE_FORMAT(dd.date_submitted,'%Y%m%d'),'00000000'), '|',
                LPAD(dd.disposition_id,10,'0')
           )
    ) dd ON dd.docket_id = d.docket_id
    LEFT JOIN ects.param_disposition_types pdt ON pdt.disposition_type_id = dd.disposition_type_id
    WHERE def.date_finality IS NOT NULL
      AND def.date_finality <> '0000-00-00'
      AND def.date_finality >= @DateFrom
      AND def.date_finality <  @DateToExclusive
      AND UPPER(CONCAT(ur.fname, ' ', IFNULL(CONCAT(ur.mname, '. '), ''), ur.lname)) = @ArbiterName
    ORDER BY def.date_finality ASC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.AddWithValue("@DateFrom", dateFrom)
            cmd.Parameters.AddWithValue("@DateToExclusive", dateToExclusive)
            cmd.Parameters.AddWithValue("@ArbiterName", arbiterName)

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function

    Private Sub LoadITStaffRAB()
        Dim dt As New DataTable()

        Dim sql As String =
"SELECT DISTINCT TRIM(OFFICES_ACCRONYM) AS OFFICES_ACCRONYM
 FROM db_nlrc_intranet.tbl_offices
 WHERE TYPE IN ('Main')
   AND OFFICES_ACCRONYM IS NOT NULL
   AND TRIM(OFFICES_ACCRONYM) <> ''"

        If IsMINUser() Then
            sql &= "
   AND UPPER(TRIM(OFFICES_ACCRONYM)) IN ('NCR','CO')"
        ElseIf IsMILUser() Then
            sql &= "
   AND UPPER(TRIM(OFFICES_ACCRONYM)) IN ('CAR','RABI','SRABI','RABII','RABIII','RABIII-SO','RABIV','RABIV-BA','RABIV-RI','SRABIV','RABV','SRABV')"
        ElseIf IsMIVUser() Then
            sql &= "
   AND UPPER(TRIM(OFFICES_ACCRONYM)) IN ('RABVI','SRABVI','SRABVIA','RABVII','RABVII-EXT','NIRAB','SNIRAB','SRABVII','RABVIII')"
        ElseIf IsMIMUser() Then
            sql &= "
   AND UPPER(TRIM(OFFICES_ACCRONYM)) IN ('RABIX','SRABIX','RABX','RABX-BUK','SRABX','RABXI','RABXI-DC','RABXI-TC','RABXII','RABXII-KD','SRABXII','SRABXIIC','RABXIII')"
        End If

        sql &= "
 ORDER BY OFFICES_ACCRONYM;"

        Try
            Using con As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, con),
              da As New MySqlDataAdapter(cmd)

                con.Open()
                da.Fill(dt)
            End Using

            'VALIDATION
            If Not dt.Columns.Contains("OFFICES_ACCRONYM") Then
                Throw New Exception("Query did not return column OFFICES_ACCRONYM.")
            End If

            ' Build a separate table only for combobox display
            Dim dtCombo As DataTable = dt.Clone()

            ' Add ALL only as combobox option
            If Not IsMINUser() Then
                Dim allRow As DataRow = dtCombo.NewRow()
                allRow("OFFICES_ACCRONYM") = "ALL"
                dtCombo.Rows.Add(allRow)
            End If

            For Each row As DataRow In dt.Rows
                dtCombo.ImportRow(row)
            Next

            cmbITStaffRAB.DataSource = Nothing
            cmbITStaffRAB.Items.Clear()

            cmbITStaffRAB.DataSource = dtCombo
            cmbITStaffRAB.DisplayMember = "OFFICES_ACCRONYM"
            cmbITStaffRAB.ValueMember = "OFFICES_ACCRONYM"

            If dtCombo.Rows.Count > 0 Then
                cmbITStaffRAB.SelectedIndex = 0
            Else
                cmbITStaffRAB.SelectedIndex = -1
            End If

        Catch ex As Exception
            MessageBox.Show("Error loading RAB list: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub btnITTaskDone_Click(sender As Object, e As EventArgs) Handles btnITTaskDone.Click
        Dim controllerName As String =
        If(btnITTaskDone.Name.StartsWith("btn"),
           btnITTaskDone.Name.Substring(3),
           btnITTaskDone.Name)

        Dim routeName As String = NameOf(btnITTaskDone_Click).Replace("_Click", "")
        Dim paramsValue As String = BuildITTaskDoneAuditParams()

        Try
            'VALIDATION
            If String.IsNullOrWhiteSpace(ms_connection2) Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "Connection string is not set."
            )

                MessageBox.Show("Connection string is not set.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Sub
            End If

            If dtpITStaffPerformance1 Is Nothing OrElse dtpITStaffPerformance2 Is Nothing Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "Date filters are not available."
            )

                MessageBox.Show("Date filters are not available.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Sub
            End If

            If dvgITStaffPerformance Is Nothing Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "dvgStaff not found."
            )

                MessageBox.Show("dvgStaff not found.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Sub
            End If

            If cmbITStaffRAB Is Nothing Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "cmbITStaffRAB not found."
            )

                MessageBox.Show("cmbITStaffRAB not found.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim dateFrom As DateTime = dtpITStaffPerformance1.Value.Date
            Dim dateTo As DateTime = dtpITStaffPerformance2.Value.Date

            If dateTo < dateFrom Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "The TO date must be greater than or equal to the FROM date."
            )

                MessageBox.Show("The TO date must be greater than or equal to the FROM date.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim dateToExclusive As DateTime = dateTo.AddDays(1)

            Dim rabFilter As String = If(cmbITStaffRAB.Text, "").Trim()

            If rabFilter.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then
                rabFilter = ""
            End If

            Dim sql As String =
"SELECT
    p.`Responding personnel`,
    p.`RAB`,
    p.`Responding personnel Office`,
    IFNULL(t.`No. ticket done`, 0) AS `No. ticket done`
FROM
(
    SELECT
        ca.responding_personnel_id,
        MAX(ca.responding_personnel) AS `Responding personnel`,
        MAX(og.OFFICES_ACCRONYM) AS `RAB`,
        MAX(og.OFFICES_M) AS `Responding personnel Office`
    FROM db_nlrc_intranet.tbl_request_ticketing ca
    JOIN db_nlrc_intranet.tbl_offices og
        ON og.id = ca.offices_id
    WHERE ca.responding_personnel_id IS NOT NULL
      AND ca.responding_personnel IS NOT NULL
      AND TRIM(ca.responding_personnel) <> ''
      AND (@RABFilter = '' OR og.OFFICES_ACCRONYM = @RABFilter)
    GROUP BY ca.responding_personnel_id
) p
LEFT JOIN
(
    SELECT
        ca.responding_personnel_id,
        COUNT(*) AS `No. ticket done`
    FROM db_nlrc_intranet.tbl_request_ticketing ca
    JOIN db_nlrc_intranet.tbl_offices og
        ON og.id = ca.offices_id
    WHERE ca.date_closed >= @DateFrom
      AND ca.date_closed < @DateToExclusive
      AND ca.responding_personnel_id IS NOT NULL
      AND ca.date_closed IS NOT NULL
      AND (@RABFilter = '' OR og.OFFICES_ACCRONYM = @RABFilter)
    GROUP BY ca.responding_personnel_id
) t
    ON p.responding_personnel_id = t.responding_personnel_id
ORDER BY p.`Responding personnel`;"

            Dim dt As New DataTable()

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn),
              da As New MySqlDataAdapter(cmd)

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@RABFilter", MySqlDbType.VarChar).Value = rabFilter

                conn.Open()
                da.Fill(dt)
            End Using

            dvgITStaffPerformance.DataSource = Nothing
            dvgITStaffPerformance.AutoGenerateColumns = True
            dvgITStaffPerformance.DataSource = dt
            dvgITStaffPerformance.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            dvgITStaffPerformance.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

            If dvgITStaffPerformance.Columns.Contains("RAB") Then
                dvgITStaffPerformance.Columns("RAB").Visible = False
            End If

            dvgITStaffPerformance.ClearSelection()

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "SUCCESS",
            ""
        )

        Catch ex As Exception
            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading IT Task Done data: " & ex.Message,
                    "Database Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function BuildITTaskDoneAuditParams() As String
        Dim dateFromText As String = ""
        Dim dateToText As String = ""
        Dim rabText As String = ""

        If dtpITStaffPerformance1 IsNot Nothing Then
            dateFromText = dtpITStaffPerformance1.Value.ToString("yyyy-MM-dd")
        End If

        If dtpITStaffPerformance2 IsNot Nothing Then
            dateToText = dtpITStaffPerformance2.Value.ToString("yyyy-MM-dd")
        End If

        If cmbITStaffRAB IsNot Nothing Then
            rabText = If(cmbITStaffRAB.Text, "").Trim()
        End If

        Return "DateFrom=" & dateFromText &
           "; DateTo=" & dateToText &
           "; RAB=" & rabText
    End Function

    Private Sub dvgStaff_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dvgITStaffPerformance.CellClick
        Try
            'VALIDATION
            If e Is Nothing Then Exit Sub
            If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub
            If dvgITStaffPerformance Is Nothing Then Exit Sub
            If dvgITStaffPerformance.Rows.Count = 0 Then Exit Sub
            If e.RowIndex >= dvgITStaffPerformance.Rows.Count Then Exit Sub
            If e.ColumnIndex >= dvgITStaffPerformance.Columns.Count Then Exit Sub

            Dim clickedColName As String = dvgITStaffPerformance.Columns(e.ColumnIndex).Name
            If Not String.Equals(clickedColName, "No. ticket done", StringComparison.OrdinalIgnoreCase) Then Exit Sub

            'VALIDATION: required columns
            If Not dvgITStaffPerformance.Columns.Contains("Responding personnel") Then
                MessageBox.Show("Column 'Responding personnel' not found.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            If Not dvgITStaffPerformance.Columns.Contains("RAB") Then
                MessageBox.Show("Column 'RAB' not found.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            If Not dvgITStaffPerformance.Columns.Contains("Responding personnel Office") Then
                MessageBox.Show("Column 'Responding personnel Office' not found.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            'VALIDATION: date pickers
            If dtpITStaffPerformance1 Is Nothing Then
                MessageBox.Show("Date From picker is not available.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            If dtpITStaffPerformance2 Is Nothing Then
                MessageBox.Show("Date To picker is not available.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim row As DataGridViewRow = dvgITStaffPerformance.Rows(e.RowIndex)
            If row Is Nothing OrElse row.IsNewRow Then Exit Sub

            Dim respondingPersonnel As String = If(row.Cells("Responding personnel").Value, "").ToString().Trim()
            Dim rab As String = If(row.Cells("RAB").Value, "").ToString().Trim()
            Dim respondingOffice As String = If(row.Cells("Responding personnel Office").Value, "").ToString().Trim()

            If String.IsNullOrWhiteSpace(respondingPersonnel) Then
                MessageBox.Show("Responding personnel is empty.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim dateFrom As DateTime = dtpITStaffPerformance1.Value.Date
            Dim dateTo As DateTime = dtpITStaffPerformance2.Value.Date

            If dateFrom > dateTo Then
                MessageBox.Show("Date From cannot be later than Date To.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            ShowITTaskDoneDetails(dateFrom, dateTo, respondingPersonnel, rab, respondingOffice)

        Catch ex As Exception
            MessageBox.Show("Error opening IT Task Done details: " & ex.Message,
                        "IT Staff Performance",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub
    Private Sub ShowITTaskDoneDetails(dateFrom As DateTime,
                                  dateTo As DateTime,
                                  respondingPersonnel As String,
                                  rab As String,
                                  respondingOffice As String)
        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Connection string is not set.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If String.IsNullOrWhiteSpace(respondingPersonnel) Then
            MessageBox.Show("Responding personnel is required.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If dateFrom = DateTime.MinValue OrElse dateTo = DateTime.MinValue Then
            MessageBox.Show("Invalid date range.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If dateFrom.Date > dateTo.Date Then
            MessageBox.Show("Date From cannot be later than Date To.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim sql As String =
"SELECT
    og.OFFICES_M AS `Responding personnel Office`,
    ca.date_requested AS `Date requested`,
    ca.branch_number AS `Requested personnel Office`,
    SEC_TO_TIME(TIMESTAMPDIFF(SECOND, ca.date_accepted, ca.date_closed)) AS `Work duration`,
    ca.date_closed AS `Date closed`,
    ca.request_description AS `Request description`,
    ca.remarks AS `Remarks`
FROM db_nlrc_intranet.tbl_request_ticketing ca
JOIN db_nlrc_intranet.tbl_offices og
  ON og.id = ca.offices_id
WHERE ca.responding_personnel = @RespondingPersonnel
  AND DATE(ca.date_closed) BETWEEN @DateFrom AND @DateTo
  AND ca.responding_personnel_id IS NOT NULL
  AND ca.date_closed IS NOT NULL
ORDER BY ca.date_closed DESC;"

        Dim dt As New DataTable()

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@RespondingPersonnel", MySqlDbType.VarChar).Value = respondingPersonnel.Trim()
                cmd.Parameters.Add("@DateFrom", MySqlDbType.Date).Value = dateFrom.Date
                cmd.Parameters.Add("@DateTo", MySqlDbType.Date).Value = dateTo.Date

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using
            End Using

            Dim frm As New Form()
            frm.Text = "IT Task Done Details - " & respondingPersonnel
            frm.StartPosition = FormStartPosition.CenterParent
            frm.Size = New Size(950, 550)
            frm.MinimumSize = New Size(800, 450)

            Dim lblInfo As New Label()
            lblInfo.AutoSize = False
            lblInfo.Dock = DockStyle.Top
            lblInfo.Height = 70
            lblInfo.Padding = New Padding(10)
            lblInfo.Font = New Font("Tahoma", 9.0F, FontStyle.Regular)
            lblInfo.Text = "Responding personnel: " & respondingPersonnel &
                       Environment.NewLine &
                       "Responding personnel Office: " & respondingOffice &
                       Environment.NewLine &
                       "Date Range: " & dateFrom.ToString("MMMM dd, yyyy") &
                       " to " & dateTo.ToString("MMMM dd, yyyy")

            Dim dgv As New DataGridView()
            dgv.Name = "dvgITTaskDoneDetails"
            dgv.Dock = DockStyle.Fill
            dgv.ReadOnly = True
            dgv.AllowUserToAddRows = False
            dgv.AllowUserToDeleteRows = False
            dgv.AllowUserToResizeRows = False
            dgv.RowHeadersVisible = False
            dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect
            dgv.MultiSelect = False
            dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            dgv.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            dgv.DataSource = dt

            If dgv.Columns.Contains("Request description") Then
                dgv.Columns("Request description").DefaultCellStyle.WrapMode = DataGridViewTriState.True
            End If

            If dgv.Columns.Contains("Remarks") Then
                dgv.Columns("Remarks").DefaultCellStyle.WrapMode = DataGridViewTriState.True
            End If

            Dim pnlBottom As New Panel()
            pnlBottom.Dock = DockStyle.Bottom
            pnlBottom.Height = 50

            Dim btnClose As New System.Windows.Forms.Button()
            btnClose.Text = "Close"
            btnClose.Width = 100
            btnClose.Height = 30
            btnClose.Left = frm.ClientSize.Width - 120
            btnClose.Top = 10
            btnClose.Anchor = AnchorStyles.Top Or AnchorStyles.Right
            btnClose.Font = New Font("Tahoma", 9.0F, FontStyle.Regular)
            AddHandler btnClose.Click, Sub(s, e2) frm.Close()

            pnlBottom.Controls.Add(btnClose)

            frm.Controls.Add(dgv)
            frm.Controls.Add(lblInfo)
            frm.Controls.Add(pnlBottom)

            frm.ShowDialog(Me)

        Catch ex As Exception
            MessageBox.Show("Error loading IT Task Done details: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub
    Private Sub btnITTaskDuration_Click(sender As Object, e As EventArgs) Handles btnITTaskDuration.Click
        Dim controllerName As String =
        If(btnITTaskDuration.Name.StartsWith("btn"),
           btnITTaskDuration.Name.Substring(3),
           btnITTaskDuration.Name)

        Dim routeName As String = NameOf(btnITTaskDuration_Click).Replace("_Click", "")
        Dim paramsValue As String = BuildITTaskDoneAuditParams()

        Try
            ClearGrid(dvgITStaffPerformance)

            Dim dateFrom As Date = dtpITStaffPerformance1.Value.Date
            Dim dateTo As Date = dtpITStaffPerformance2.Value.Date

            If dateTo < dateFrom Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "The TO date cannot be earlier than the FROM date."
            )

                MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                    "Invalid Date Range",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
                Exit Sub
            End If

            Dim dateToExclusive As Date = dateTo.AddDays(1)

            Dim rabFilter As String = If(cmbITStaffRAB?.Text, String.Empty).Trim()
            If rabFilter.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then
                rabFilter = String.Empty
            End If

            Dim sql As String =
"SELECT
   ca.responding_personnel AS `Responding personnel`,
   og.OFFICES_ACCRONYM     AS `RAB`,
   ca.date_requested       AS `Date requested`,
   og.OFFICES_M            AS `Responding personnel Office`,
   ca.branch_number        AS `Requested personnel Office`,
   SEC_TO_TIME(TIMESTAMPDIFF(SECOND, ca.date_accepted, ca.date_closed))   AS `Work duration`,
   ca.request_description  AS `Request description`,
   ca.remarks              AS `Remarks`
FROM db_nlrc_intranet.tbl_request_ticketing ca
JOIN db_nlrc_intranet.tbl_offices og
  ON og.id = ca.offices_id
WHERE ca.date_closed >= @DateFrom
  AND ca.date_closed <  @DateToExclusive
  AND ca.date_accepted IS NOT NULL
  AND ca.date_closed IS NOT NULL
  AND (@RAB = '' OR og.OFFICES_ACCRONYM = @RAB)
ORDER BY ca.date_requested DESC"

            Dim dt As New DataTable()

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@RAB", MySqlDbType.VarChar).Value = rabFilter

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgITStaffPerformance.DataSource = dt
                dvgITStaffPerformance.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgITStaffPerformance.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            End Using

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "SUCCESS",
            ""
        )

        Catch ex As Exception
            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading IT Task Duration data: " & ex.Message,
                "Database Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error)
        End Try
    End Sub

    ' ============================
    ' 2) Make OFW/LOCAL columns clickable (Link style)
    ' ============================
    Private Sub MakeColumnsClickable(grid As DataGridView, ParamArray colHeadersOrNames As String())
        If grid Is Nothing OrElse grid.Columns.Count = 0 Then Exit Sub
        If colHeadersOrNames Is Nothing OrElse colHeadersOrNames.Length = 0 Then Exit Sub

        For Each key In colHeadersOrNames
            Dim col As DataGridViewColumn = Nothing

            ' match by Name first, then HeaderText
            If grid.Columns.Contains(key) Then
                col = grid.Columns(key)
            Else
                For Each c As DataGridViewColumn In grid.Columns
                    If String.Equals(c.HeaderText, key, StringComparison.OrdinalIgnoreCase) Then
                        col = c
                        Exit For
                    End If
                Next
            End If

            If col Is Nothing Then Continue For

            ' If not already link column, replace it
            If Not TypeOf col Is DataGridViewLinkColumn Then
                Dim idx As Integer = col.Index
                Dim name As String = col.Name
                Dim header As String = col.HeaderText
                Dim dataProp As String = col.DataPropertyName
                Dim displayIndex As Integer = col.DisplayIndex

                grid.Columns.RemoveAt(idx)

                Dim linkCol As New DataGridViewLinkColumn() With {
                .Name = name,
                .HeaderText = header,
                .DataPropertyName = dataProp,
                .TrackVisitedState = False,
                .UseColumnTextForLinkValue = False,
                .LinkBehavior = LinkBehavior.SystemDefault,
                .SortMode = DataGridViewColumnSortMode.Automatic
            }

                grid.Columns.Insert(idx, linkCol)
                grid.Columns(idx).DisplayIndex = displayIndex
            End If
        Next

        ' Make sure handler is attached once
        RemoveHandler grid.CellContentClick, AddressOf dvgLocalOFW_CellContentClick
        AddHandler grid.CellContentClick, AddressOf dvgLocalOFW_CellContentClick
    End Sub

    ' ============================
    ' 3) Click handler: open popup details
    ' ============================
    Private Sub dvgLocalOFW_CellContentClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        Dim grid = DirectCast(sender, DataGridView)
        Dim clickedHeader As String = grid.Columns(e.ColumnIndex).HeaderText

        ' only OFW / LOCAL
        Dim empType As String = ""
        If String.Equals(clickedHeader, "OFW", StringComparison.OrdinalIgnoreCase) Then
            empType = "OFW"
        ElseIf String.Equals(clickedHeader, "LOCAL", StringComparison.OrdinalIgnoreCase) Then
            empType = "LO"
        Else
            Exit Sub
        End If

        ' if zero, do nothing
        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(grid.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        ' get RAB value from row
        Dim rab As String = Convert.ToString(grid.Rows(e.RowIndex).Cells("RAB").Value).Trim()
        If rab = "" Then Exit Sub

        ' --- Date range from DateTimePickers ---
        Dim dateFrom As Date = dtpLocalOFWFROM.Value.Date
        Dim dateTo As Date = dtpLocalOFWTO.Value.Date

        If dateTo < dateFrom Then Exit Sub

        ' [DateFrom, DateToExclusive) inclusive-to-day handling
        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' load + show
        Dim dt As DataTable = GetLocalOFWDocketDetails(rab, dateFrom, dateToExclusive, empType)
        ShowDataGridPopup(dt, $"{rab} | {clickedHeader} Dockets")
    End Sub

    ' ============================
    ' 4) Details query (Docket Number | Arbiter | Created Date | Employment Type | Status)
    ' ============================
    Private Function GetLocalOFWDocketDetails(rab As String,
                                         dateFrom As DateTime,
                                         dateToExclusive As DateTime,
                                         empType As String) As DataTable

        Dim sql As String =
"SELECT
    d.docket_number AS `Docket Number`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IF(u.mname IS NULL OR u.mname = '', '', u.mname))) AS `Arbiter`,
    DATE_FORMAT(d.created_date, '%Y-%m-%d %H:%i:%s') AS `Created Date`,
    c.employment_type_flag AS `Employment Type`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Status`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id
LEFT JOIN ects_core.users u
    ON u.user_id = c.process_by

/* latest disposition per docket (prevents duplicates) */
LEFT JOIN (
    SELECT dd.*
    FROM ects.docket_disposition dd
    JOIN (
        SELECT
            docket_id,
            MAX(
                CONCAT(
                    IFNULL(DATE_FORMAT(date_disposed,  '%Y%m%d'), '00000000'), '|',
                    IFNULL(DATE_FORMAT(date_submitted,'%Y%m%d'), '00000000'), '|',
                    LPAD(disposition_id, 10, '0')
                )
            ) AS mx
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
      ON x.docket_id = dd.docket_id
     AND x.mx = CONCAT(
            IFNULL(DATE_FORMAT(dd.date_disposed,  '%Y%m%d'), '00000000'), '|',
            IFNULL(DATE_FORMAT(dd.date_submitted,'%Y%m%d'), '00000000'), '|',
            LPAD(dd.disposition_id, 10, '0')
        )
) dd
    ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    d.org_code = @OrgCode
    AND c.case_type_code = 'CASE'
    AND c.process_by IS NOT NULL
    AND c.employment_type_flag = @EmpType
    AND c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToExclusive
ORDER BY
    d.docket_number ASC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = rab
            cmd.Parameters.Add("@EmpType", MySqlDbType.VarChar).Value = empType   ' "OFW" or "LO"
            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function

    Private Sub dvgLocalOFW_EmpCount_CellClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        Dim colHeader As String = Convert.ToString(dvgLocalOFW.Columns(e.ColumnIndex).HeaderText)

        ' Only these two columns are clickable
        If colHeader <> "AOFW" AndAlso colHeader <> "ALOCAL" Then Exit Sub

        ' Determine employment type based on clicked column
        Dim empType As String = If(colHeader = "AOFW", "OFW", "LO")

        ' Ignore empty counts
        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(dvgLocalOFW.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        ' Read rab + arbiterId from the row
        Dim rab As String = Convert.ToString(dvgLocalOFW.Rows(e.RowIndex).Cells("RAB").Value).Trim()
        If rab = "" Then Exit Sub

        If Not dvgLocalOFW.Columns.Contains("ArbiterId") Then
            MessageBox.Show("Missing column ArbiterId. Ensure the query includes: u.user_id AS ArbiterId",
                        "Missing Column", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim arbiterId As Integer = 0
        Integer.TryParse(Convert.ToString(dvgLocalOFW.Rows(e.RowIndex).Cells("ArbiterId").Value), arbiterId)
        If arbiterId <= 0 Then Exit Sub

        ' --- Date range from DateTimePickers ---
        Dim dateFrom As Date = dtpLocalOFWFROM.Value.Date
        Dim dateTo As Date = dtpLocalOFWTO.Value.Date
        If dateTo < dateFrom Then Exit Sub

        ' [DateFrom, DateToExclusive) inclusive-to-day handling
        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' Load detail table and show popup
        Dim dtDetails As DataTable = GetArbiterLocalOFWDetails(rab, arbiterId, empType, dateFrom, dateToExclusive)
        ShowDataGridPopup(dtDetails, $"Details | {rab} | {empType}")
    End Sub
    Private Function GetArbiterLocalOFWDetails(rab As String,
                                          arbiterId As Integer,
                                          empType As String,
                                          dateFrom As DateTime,
                                          dateToExclusive As DateTime) As DataTable

        Dim sql As String =
"SELECT DISTINCT
    d.docket_number AS `Docket Number`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Created Date`,
    c.employment_type_flag AS `Employment Type`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Status`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id

/* latest disposition per docket */
LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    JOIN (
        SELECT docket_id, MAX(disposition_id) AS max_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
      ON x.docket_id = bb.docket_id
     AND x.max_id    = bb.disposition_id
) dd
    ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToExclusive
    AND d.org_code = @RAB
    AND c.process_by IS NOT NULL
    AND c.employment_type_flag = @EmpType
    AND c.process_by = @ArbiterId
ORDER BY d.docket_number;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
            cmd.Parameters.Add("@RAB", MySqlDbType.VarChar).Value = rab
            cmd.Parameters.Add("@EmpType", MySqlDbType.VarChar).Value = empType
            cmd.Parameters.Add("@ArbiterId", MySqlDbType.Int32).Value = arbiterId

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function

    Private Sub NavigateTabWithAudit(navButton As Control,
                                 targetTab As TabPage,
                                 routeName As String,
                                 friendlyTabName As String)

        Dim controllerName As String = ""

        If navButton IsNot Nothing Then
            controllerName =
            If(navButton.Name.StartsWith("btn"),
               navButton.Name.Substring(3),
               navButton.Name)
        End If

        Dim paramsValue As String = ""

        Try
            If navButton Is Nothing Then Throw New Exception("Navigation button is not initialized.")
            If aTabControl1 Is Nothing Then Throw New Exception("Main tab control is not initialized.")
            If targetTab Is Nothing Then Throw New Exception(friendlyTabName & " tab page is not initialized.")

            aTabControl1.SelectedTab = targetTab

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Navigate",
            routeName,
            paramsValue,
            "SUCCESS",
            ""
        )

        Catch ex As Exception
            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Navigate",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error opening " & friendlyTabName & " tab: " & ex.Message,
                        "Navigation Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub btnDocket_Click(sender As Object, e As EventArgs) Handles btnDocket.Click
        NavigateTabWithAudit(
        btnDocket,
        atpDocketSearch,
        NameOf(btnDocket_Click).Replace("_Click", ""),
        "Docket"
    )
    End Sub

    Private Sub btnRespondent_Click(sender As Object, e As EventArgs) Handles btnRespondent.Click
        NavigateTabWithAudit(
        btnRespondent,
        atpRespondent,
        NameOf(btnRespondent_Click).Replace("_Click", ""),
        "Respondent"
    )
    End Sub

    Private Sub btnRaffleChanges_Click(sender As Object, e As EventArgs) Handles btnRaffleChanges.Click
        NavigateTabWithAudit(
        btnRaffleChanges,
        atpArbiterRaffleChanges,
        NameOf(btnRaffleChanges_Click).Replace("_Click", ""),
        "Raffle Changes"
    )
    End Sub

    Private Sub btnRaffleandTransfer_Click(sender As Object, e As EventArgs) Handles btnRaffleandTransfer.Click
        NavigateTabWithAudit(
        btnRaffleandTransfer,
        atpArbiterRaffleAndTransfer,
        NameOf(btnRaffleandTransfer_Click).Replace("_Click", ""),
        "Raffle and Transfer"
    )
    End Sub

    Private Sub btnIndustryClass_Click(sender As Object, e As EventArgs) Handles btnIndustryClass.Click
        NavigateTabWithAudit(
        btnIndustryClass,
        atpIndustryClass,
        NameOf(btnIndustryClass_Click).Replace("_Click", ""),
        "Industry Classification"
    )
    End Sub

    Private Sub btnViewerUsage_Click(sender As Object, e As EventArgs) Handles btnViewerUsage.Click
        NavigateTabWithAudit(
        btnViewerUsage,
        atpViewerUsage,
        NameOf(btnViewerUsage_Click).Replace("_Click", ""),
        "Viewer Usage"
    )
    End Sub

    Private Sub btnOtherCategories_Click(sender As Object, e As EventArgs) Handles btnOtherCategories.Click
        NavigateTabWithAudit(
        btnOtherCategories,
        atpLoC,
        NameOf(btnOtherCategories_Click).Replace("_Click", ""),
        "Other Categories"
    )
    End Sub

    Private Sub btnSPM_Click(sender As Object, e As EventArgs) Handles btnSPM.Click
        NavigateTabWithAudit(
        btnSPM,
        atpSalaryPaymentMode,
        NameOf(btnSPM_Click).Replace("_Click", ""),
        "SPM"
    )
    End Sub

    Private Sub btnSeabasedLandbased_Click(sender As Object, e As EventArgs) Handles btnSeabasedLandbased.Click
        NavigateTabWithAudit(
        btnSeabasedLandbased,
        atpSeabasedLandbased,
        NameOf(btnSeabasedLandbased_Click).Replace("_Click", ""),
        "Seabased vs Landbased"
    )
    End Sub

    Private Sub btnLocalOFW_Click(sender As Object, e As EventArgs) Handles btnLocalOFW.Click
        NavigateTabWithAudit(
        btnLocalOFW,
        atpLocalOFW,
        NameOf(btnLocalOFW_Click).Replace("_Click", ""),
        "Local vs OFW"
    )
    End Sub

    Private Sub btnCAA_Click(sender As Object, e As EventArgs) Handles btnCAA.Click
        NavigateTabWithAudit(
        btnCAA,
        atpDisposition,
        NameOf(btnCAA_Click).Replace("_Click", ""),
        "Case Assignment and Arbiters"
    )
    End Sub

    Private Sub btnCasebreakdown_Click(sender As Object, e As EventArgs) Handles btnCaseBreakdown.Click
        NavigateTabWithAudit(
        btnCaseBreakdown,
        atpCaseBreakdown,
        NameOf(btnCasebreakdown_Click).Replace("_Click", ""),
        "Case Breakdown"
    )
    End Sub

    Private Sub btnTicketingSystem_Click(sender As Object, e As EventArgs) Handles btnTicketingSystem.Click
        NavigateTabWithAudit(
        btnTicketingSystem,
        atpTicketingSystem,
        NameOf(btnTicketingSystem_Click).Replace("_Click", ""),
        "Ticketing"
    )
    End Sub

    Private Sub btnCaseFiling_Click(sender As Object, e As EventArgs) Handles btnCaseFiling.Click
        NavigateTabWithAudit(
        btnCaseFiling,
        atpCaseFilingforRAB,
        NameOf(btnCaseFiling_Click).Replace("_Click", ""),
        "Case Filing for RAB"
    )
    End Sub

    Private Sub btnEditsDisposition_Click(sender As Object, e As EventArgs) Handles btnEditsDisposition.Click
        NavigateTabWithAudit(
        btnEditsDisposition,
        atpEditsDisposition,
        NameOf(btnEditsDisposition_Click).Replace("_Click", ""),
        "Edits Disposition"
    )
    End Sub

    Private Sub btnComplainant_Click(sender As Object, e As EventArgs) Handles btnComplainant.Click
        NavigateTabWithAudit(
        btnComplainant,
        atpComplainant,
        NameOf(btnComplainant_Click).Replace("_Click", ""),
        "Complainant"
    )
    End Sub

    Private Sub btnInternetUsage_Click(sender As Object, e As EventArgs) Handles btnInternetUsage.Click
        NavigateTabWithAudit(
        btnInternetUsage,
        atpInternetUsage,
        NameOf(btnInternetUsage_Click).Replace("_Click", ""),
        "Internet Usage"
    )
    End Sub

    Private Sub btnITStaffPerformance_Click(sender As Object, e As EventArgs) Handles btnITStaffPerformance.Click
        NavigateTabWithAudit(
        btnITStaffPerformance,
        atpITStaffPerformance,
        NameOf(btnITStaffPerformance_Click).Replace("_Click", ""),
        "IT Staff Performance"
    )
    End Sub

    Private Sub btnWithMailing_Click_1(sender As Object, e As EventArgs) Handles btnWithMailing.Click
        NavigateTabWithAudit(
        btnWithMailing,
        atpWithMailing,
        NameOf(btnWithMailing_Click_1).Replace("_Click_1", ""),
        "With Mailing"
    )
    End Sub

    Private Sub btnCertificateofFinality_Click(sender As Object, e As EventArgs) Handles btnCertificateofFinality.Click
        NavigateTabWithAudit(
        btnCertificateofFinality,
        atpCertificateOfFinality,
        NameOf(btnCertificateofFinality_Click).Replace("_Click", ""),
        "Certificate of Finality"
    )
    End Sub

    Private Sub btnCausesofAction_Click(sender As Object, e As EventArgs) Handles btnCausesofAction.Click
        NavigateTabWithAudit(
        btnCausesofAction,
        atpCauseAndAction,
        NameOf(btnCausesofAction_Click).Replace("_Click", ""),
        "Cause and Action"
    )
    End Sub

    Private Sub btnOnlineFramework_Click(sender As Object, e As EventArgs) Handles btnOnlineFramework.Click
        NavigateTabWithAudit(
        btnOnlineFramework,
        atpOnlineFramework,
        NameOf(btnOnlineFramework_Click).Replace("_Click", ""),
        "Online Framework"
    )
    End Sub

    Private Sub btnCaseRFA_Click(sender As Object, e As EventArgs) Handles btnCaseRFA.Click
        NavigateTabWithAudit(
        btnCaseRFA,
        atpCaseRFA,
        NameOf(btnCaseRFA_Click).Replace("_Click", ""),
        "Case RFA"
    )
    End Sub

    Private Sub btnUpdatedUsage_Click(sender As Object, e As EventArgs) Handles btnSummaryReport.Click
        NavigateTabWithAudit(
        btnSummaryReport,
        atpSummaryReport,
        NameOf(btnUpdatedUsage_Click).Replace("_Click", ""),
        "Summary Report"
    )
    End Sub

    Private Sub btnPosition_Click(sender As Object, e As EventArgs) Handles btnComplainantPosition.Click
        NavigateTabWithAudit(
        btnComplainantPosition,
        atpComplainantPosition,
        NameOf(btnPosition_Click).Replace("_Click", ""),
        "Complainant Position"
    )
    End Sub

    Private Sub btnNLRCDevices_Click(sender As Object, e As EventArgs) Handles btnNLRCDevices.Click
        NavigateTabWithAudit(
        btnNLRCDevices,
        atpNLRCDevices,
        NameOf(btnNLRCDevices_Click).Replace("_Click", ""),
        "NLRC Devices"
    )
    End Sub

    Private Sub btnLogout_Click(sender As Object, e As EventArgs) Handles btnLogout.Click
        Dim frm As New Login()
        frm.Show()
        Me.Close()
        Exit Sub
    End Sub

    ' Hides all panels inside FlowLayoutPanel1 except the panel you pass in.
    Private Sub HideAllPanelsExcept(exceptPanel As Panel)
        For Each ctrl As Control In FlowLayoutPanel1.Controls
            Dim p As Panel = TryCast(ctrl, Panel)
            If p IsNot Nothing AndAlso Not Object.ReferenceEquals(p, exceptPanel) Then
                p.Visible = False
            End If
        Next
    End Sub

    Private Sub UpdateFlowLayoutPanel1ButtonImages()
        If Button1 IsNot Nothing AndAlso Panel2 IsNot Nothing Then
            Button1.Image = If(Panel2.Visible, My.Resources.caret_arrow_up, My.Resources.down)
        End If

        If Button2 IsNot Nothing AndAlso Panel24 IsNot Nothing Then
            Button2.Image = If(Panel24.Visible, My.Resources.caret_arrow_up, My.Resources.down)
        End If

        If Button3 IsNot Nothing AndAlso Panel25 IsNot Nothing Then
            Button3.Image = If(Panel25.Visible, My.Resources.caret_arrow_up, My.Resources.down)
        End If

        If Button5 IsNot Nothing AndAlso Panel26 IsNot Nothing Then
            Button5.Image = If(Panel26.Visible, My.Resources.caret_arrow_up, My.Resources.down)
        End If
        If btnSearchData IsNot Nothing AndAlso Panel72 IsNot Nothing Then
            btnSearchData.Image = If(Panel72.Visible, My.Resources.caret_arrow_up, My.Resources.down)
        End If
    End Sub

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        If Button1 Is Nothing OrElse Panel2 Is Nothing Then Exit Sub

        TogglePanelFor(Me.Button1, Me.Panel2)

        Button1.UseVisualStyleBackColor = False

        UpdateFlowLayoutPanel1ButtonImages()
    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
        If Button2 Is Nothing OrElse Panel24 Is Nothing Then Exit Sub

        TogglePanelFor(Me.Button2, Me.Panel24)

        Button2.UseVisualStyleBackColor = False

        UpdateFlowLayoutPanel1ButtonImages()
    End Sub

    Private Sub Button3_Click(sender As Object, e As EventArgs) Handles Button3.Click
        If Button3 Is Nothing OrElse Panel25 Is Nothing Then Exit Sub

        TogglePanelFor(Me.Button3, Me.Panel25)

        Button3.UseVisualStyleBackColor = False

        UpdateFlowLayoutPanel1ButtonImages()
    End Sub

    Private Sub Button5_Click(sender As Object, e As EventArgs) Handles Button5.Click
        If Button5 Is Nothing OrElse Panel26 Is Nothing Then Exit Sub

        TogglePanelFor(Me.Button5, Me.Panel26)

        Button5.UseVisualStyleBackColor = False

        UpdateFlowLayoutPanel1ButtonImages()
    End Sub

    Private Sub btnSearchData_CLick(sender As Object, e As EventArgs) Handles btnSearchData.Click
        If btnSearchData Is Nothing OrElse Panel72 Is Nothing Then Exit Sub

        TogglePanelFor(Me.btnSearchData, Me.Panel72)

        btnSearchData.UseVisualStyleBackColor = False

        UpdateFlowLayoutPanel1ButtonImages()
    End Sub

    ' =========================================
    ' COLUMN SUM MATCH LIST (STATIC ONLY)
    ' =========================================
    Private ReadOnly BaseCaseCountColumnPatterns As String() = {
    "No of Cases",
    "No of Disposition",
    "TotalContract",
    "No of",
    "No of Arbiter Cases",
    "Total"
}

    Private Function GetCaseCountColumnPatterns() As IEnumerable(Of String)
        Dim list As New List(Of String)(BaseCaseCountColumnPatterns)

        Dim tagText As String = If(cmbDocketTag?.Text, "").Trim()
        If tagText <> "" Then
            list.Add($"No of {tagText} Cases")
        End If

        Return list
    End Function

    ' =========================================
    ' NUMERIC PARSER
    ' =========================================
    Private Function GetNumericCellValue(val As Object) As Decimal
        If val Is Nothing OrElse val Is DBNull.Value Then Return 0D

        Dim s As String = val.ToString().Trim()
        If s = "" Then Return 0D

        Dim dec As Decimal
        If Decimal.TryParse(s, dec) Then Return dec

        s = s.Replace(",", "")
        If Decimal.TryParse(s, dec) Then Return dec

        Return 0D
    End Function

    ' =========================================
    ' STRICT COLUMN LIST (exact match)
    ' =========================================
    Private ReadOnly StrictCountColumns As String() = {
    "No of Cases",
    "No of Disposition",
    "TotalContract",
    "No of Arbiter Cases",
    "Total Cases",
    "ATotal Cases",
    "Total",
    "Arbiter Total",
    "TotalDocketCases"
}

    Private Function GetStrictCountColumns() As IEnumerable(Of String)
        Dim list As New List(Of String)(StrictCountColumns)

        ' optional dynamic exact column title
        Dim tagText As String = If(cmbDocketTag?.Text, "").Trim()
        If tagText <> "" Then
            list.Add($"No of {tagText} Cases")
        End If

        Return list
    End Function

    Private Function SumColumnsByExactNames(grid As DataGridView, exactNames As IEnumerable(Of String)) As Decimal
        If grid Is Nothing OrElse exactNames Is Nothing Then Return 0D
        If grid.Columns.Count = 0 Then Return 0D

        Dim setExact As New HashSet(Of String)(
        exactNames.
            Where(Function(x) Not String.IsNullOrWhiteSpace(x)).
            Select(Function(x) x.Trim().ToLowerInvariant())
    )

        If setExact.Count = 0 Then Return 0D

        Dim sum As Decimal = 0D

        For Each col As DataGridViewColumn In grid.Columns
            Dim nameL As String = If(col.Name, "").Trim().ToLowerInvariant()
            Dim headerL As String = If(col.HeaderText, "").Trim().ToLowerInvariant()

            ' STRICT: must exactly match either Name or HeaderText
            If Not (setExact.Contains(nameL) OrElse setExact.Contains(headerL)) Then Continue For

            For Each r As DataGridViewRow In grid.Rows
                If r.IsNewRow Then Continue For
                sum += GetNumericCellValue(r.Cells(col.Index).Value)
            Next
        Next

        Return sum
    End Function

    ' =========================================
    ' UPDATED LABEL UPDATER (rows + list-based sum)
    ' =========================================
    Private Sub UpdateGridRowCountLabel(
    grid As DataGridView,
    lbl As Label,
    Optional prefix As String = "Total Rows: ",
    Optional sumLabel As Label = Nothing,
    Optional sumPrefix As String = "Total: ",
    Optional sumPatterns As IEnumerable(Of String) = Nothing
)
        If grid Is Nothing OrElse lbl Is Nothing Then Exit Sub

        Dim rowCount As Integer =
        grid.Rows.Cast(Of DataGridViewRow)().
        Count(Function(r) Not r.IsNewRow)

        If rowCount <= 0 Then
            lbl.Visible = False
            lbl.Text = ""
            If sumLabel IsNot Nothing Then
                sumLabel.Visible = False
                sumLabel.Text = ""
            End If
            Exit Sub
        End If

        lbl.Text = prefix & rowCount.ToString()
        lbl.Visible = True

        If sumLabel IsNot Nothing Then
            Dim exactList As IEnumerable(Of String) = If(sumPatterns, GetStrictCountColumns())
            Dim total As Decimal = SumColumnsByExactNames(grid, exactList)

            sumLabel.Text = sumPrefix & total.ToString("N0")
            sumLabel.Visible = True
        End If
    End Sub

    ' =========================================
    ' UPDATED BINDER (binds both labels)
    ' =========================================
    Private Sub BindRowCountLabel(
    grid As DataGridView,
    lbl As Label,
    Optional prefix As String = "Total Rows: ",
    Optional sumLabel As Label = Nothing,
    Optional sumPrefix As String = "Total: ",
    Optional sumPatterns As IEnumerable(Of String) = Nothing
)
        If grid Is Nothing OrElse lbl Is Nothing Then Exit Sub

        lbl.Visible = False
        lbl.Text = ""
        If sumLabel IsNot Nothing Then
            sumLabel.Visible = False
            sumLabel.Text = ""
        End If

        Dim refresh As Action =
        Sub()
            UpdateGridRowCountLabel(grid, lbl, prefix, sumLabel, sumPrefix, sumPatterns)
        End Sub

        AddHandler grid.DataBindingComplete,
        Sub(sender As Object, e As DataGridViewBindingCompleteEventArgs)
            refresh()
        End Sub

        AddHandler grid.RowsAdded,
        Sub(sender As Object, e As DataGridViewRowsAddedEventArgs)
            refresh()
        End Sub

        AddHandler grid.RowsRemoved,
        Sub(sender As Object, e As DataGridViewRowsRemovedEventArgs)
            refresh()
        End Sub

        AddHandler grid.Sorted,
        Sub(sender As Object, e As EventArgs)
            refresh()
        End Sub
    End Sub

    ' Toggle dropdown panel
    Private Sub btnDropRAB_Click(sender As Object, e As EventArgs) Handles btnDropRABDrop.Click
        If pnlDrop.Visible Then
            pnlDrop.Visible = False
        Else
            pnlDrop.Visible = True
            pnlDrop.BringToFront()
        End If
    End Sub


    Private Sub btnCAAActionDrop_Click(sender As Object, e As EventArgs) Handles btnCAAActionDrop.Click
        If pnlDrop2.Visible Then
            pnlDrop2.Visible = False
        Else
            pnlDrop2.Visible = True
            pnlDrop2.BringToFront()
        End If
    End Sub

    ' Update textbox whenever checks change
    Private Sub clbMulti_ItemCheck(sender As Object, e As ItemCheckEventArgs) Handles clbCAARAB.ItemCheck
        ' ItemCheck fires before the check state updates, so defer update
        BeginInvoke(New Action(AddressOf UpdateMultiText))
    End Sub

    Private Sub UpdateMultiText()
        Dim selected As New List(Of String)

        For Each item In clbCAARAB.CheckedItems
            selected.Add(item.ToString())
        Next

        tbCAARAB.Text = String.Join(", ", selected)
    End Sub

    ' Hide dropdown when clicking outside
    Protected Overrides Sub OnMouseDown(e As MouseEventArgs)
        MyBase.OnMouseDown(e)
        HideMultiDropDownIfOutside(Me.PointToClient(MousePosition))
    End Sub

    Private Sub HideMultiDropDownIfOutside(mousePoint As Point)
        If pnlDrop.Visible Then
            Dim p As Point = pnlDrop.PointToClient(MousePosition)
            If Not pnlDrop.ClientRectangle.Contains(p) AndAlso Not btnCAAActionDrop.Bounds.Contains(PointToClient(MousePosition)) Then
                pnlDrop.Visible = False
            End If
        End If
    End Sub

    Private Class ColMeta
        Public Property Key As String                 ' PivotKey (unique)
        Public Property Display As String             ' Docket Number
        Public Property SortDate As DateTime          ' ColSortDate
        Public Property IsTransfer As Boolean
        Public Property TransferDate As DateTime?
    End Class

    Private Sub btnCAAInsert_Click(sender As Object, e As EventArgs) Handles btnCAAInsert.Click
        Try
            EnsureCAASearchColumns()

            If dvgCAAList.SelectedRows Is Nothing OrElse dvgCAAList.SelectedRows.Count = 0 Then
                MessageBox.Show("Please select one or more Action Causes from the list first.",
                            "No Selection", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim insertedNames As New List(Of String)

            Dim rows = dvgCAAList.SelectedRows.Cast(Of DataGridViewRow)().
                   Where(Function(r) Not r.IsNewRow).
                   OrderBy(Function(r) r.Index)

            For Each srcRow As DataGridViewRow In rows
                Dim idObj = srcRow.Cells("ID").Value
                Dim nameObj = srcRow.Cells("Name").Value

                Dim actionId As String = If(idObj Is Nothing, "", idObj.ToString().Trim())
                Dim actionName As String = If(nameObj Is Nothing, "", nameObj.ToString().Trim())

                If actionName = "" Then Continue For

                ' Prevent duplicates by NAME
                If IsCAAAlreadyAddedByName(actionName) Then
                    Continue For
                End If

                ' Keep both columns in dvgCAASearch (ID still stored, but textbox uses Name)
                dvgCAASearch.Rows.Add(actionId, actionName)
                insertedNames.Add(actionName)
            Next

            If insertedNames.Count > 0 Then
                dvgCAASearch.ClearSelection()
                Dim lastIndex As Integer = dvgCAASearch.Rows.Count - 1
                If lastIndex >= 0 Then
                    dvgCAASearch.Rows(lastIndex).Selected = True
                    dvgCAASearch.CurrentCell = dvgCAASearch.Rows(lastIndex).Cells(0)
                End If
            End If

            ' Fill tbCAAActions with MULTIPLE NAMES (comma separated)
            tbCAAActions.Text = String.Join(",", GetAllCAASearchNames())

            If insertedNames.Count = 0 Then
                MessageBox.Show("No new Action Causes were added (possibly duplicates).",
                            "Info", MessageBoxButtons.OK, MessageBoxIcon.Information)
            End If

        Catch ex As Exception
            MessageBox.Show("Error inserting Action Cause: " & ex.Message,
                        "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub EnsureCAASearchColumns()
        ' Setup dvgCAAList for multi-select (safe to call repeatedly)
        dvgCAAList.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        dvgCAAList.MultiSelect = True

        If dvgCAASearch.Columns.Count > 0 Then Exit Sub

        dvgCAASearch.AllowUserToAddRows = False
        dvgCAASearch.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        dvgCAASearch.MultiSelect = False
        dvgCAASearch.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells

        dvgCAASearch.Columns.Add("ID", "ID")
        dvgCAASearch.Columns.Add("Name", "Name")
    End Sub

    Private Function IsCAAAlreadyAddedByName(actionName As String) As Boolean
        If actionName Is Nothing Then Return False
        actionName = actionName.Trim()

        For Each r As DataGridViewRow In dvgCAASearch.Rows
            If r.IsNewRow Then Continue For
            Dim existingName As String = If(r.Cells("Name").Value, "").ToString().Trim()
            If existingName.Equals(actionName, StringComparison.OrdinalIgnoreCase) Then
                Return True
            End If
        Next

        Return False
    End Function

    Private Function GetAllCAASearchNames() As List(Of String)
        Dim names As New List(Of String)

        For Each r As DataGridViewRow In dvgCAASearch.Rows
            If r.IsNewRow Then Continue For
            Dim n As String = If(r.Cells("Name").Value, "").ToString().Trim()
            If n <> "" Then names.Add(n)
        Next

        Return names
    End Function

    Private Sub btnCAARemove_Click(sender As Object, e As EventArgs) Handles btnCAARemove.Click
        Try
            If dvgCAASearch.Rows.Count = 0 Then Exit Sub

            If dvgCAASearch.SelectedRows Is Nothing OrElse dvgCAASearch.SelectedRows.Count = 0 Then
                MessageBox.Show("Please select row(s) to remove.",
                            "No Selection", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            ' Collect selected row indexes first (avoid modifying collection while iterating)
            Dim idxs As New List(Of Integer)
            For Each r As DataGridViewRow In dvgCAASearch.SelectedRows
                If Not r.IsNewRow Then idxs.Add(r.Index)
            Next

            ' Remove from bottom to top to avoid index shifting
            idxs.Sort()
            idxs.Reverse()
            For Each i In idxs
                dvgCAASearch.Rows.RemoveAt(i)
            Next

            ' Rebuild tbCAAActions from remaining IDs
            RebuildCAAActionsTextbox()

        Catch ex As Exception
            MessageBox.Show("Error removing Action Cause: " & ex.Message,
                        "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub RebuildCAAActionsTextbox()
        Dim ids As New List(Of String)

        For Each r As DataGridViewRow In dvgCAASearch.Rows
            If r.IsNewRow Then Continue For

            Dim idStr As String = Convert.ToString(r.Cells("ID").Value).Trim()
            If idStr <> "" Then ids.Add(idStr)
        Next

        ' Choose your separator (comma shown here)
        tbCAAActions.Text = String.Join(",", ids)
    End Sub

    Private Sub ApplyCAAListFilter()
        Dim keyword As String = If(tbSearchList.Text, "").Trim().Replace("'", "''")

        Dim dt As DataTable = TryCast(dvgCAAList.DataSource, DataTable)
        If dt Is Nothing Then
            MessageBox.Show("dvgCAAList must be bound to a DataTable for this filter method.",
                        "Search not supported", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Exit Sub
        End If

        If keyword = "" Then
            dt.DefaultView.RowFilter = ""
        Else
            dt.DefaultView.RowFilter =
            $"Convert(ID, 'System.String') LIKE '%{keyword}%' OR Name LIKE '%{keyword}%'"
        End If
    End Sub
    Private Sub btnCAASearchList_Click(sender As Object, e As EventArgs) Handles btnCAASearchList.Click
        ApplyCAAListFilter()
    End Sub

    Private Sub tbSearchList_Keydown(sender As Object, e As KeyEventArgs) Handles tbSearchList.KeyDown
        If e.KeyCode = Keys.Enter Then
            e.SuppressKeyPress = True
            ApplyCAAListFilter()
        End If
    End Sub

    ' Filters dvgCAASearch by hiding rows (works even if grid starts empty)
    Private Sub ApplyCAASearchFilter_Unbound()
        Dim keyword As String = If(tbSearchSearch.Text, "").Trim()

        ' If no rows yet, just exit quietly (no error)
        If dvgCAASearch.Rows.Count = 0 Then Exit Sub

        ' Show all if blank
        If keyword = "" Then
            For Each r As DataGridViewRow In dvgCAASearch.Rows
                If r.IsNewRow Then Continue For
                r.Visible = True
            Next
            Exit Sub
        End If

        Dim kw As String = keyword.ToUpperInvariant()

        For Each r As DataGridViewRow In dvgCAASearch.Rows
            If r.IsNewRow Then Continue For

            Dim idText As String = Convert.ToString(r.Cells("ID").Value)
            Dim nameText As String = Convert.ToString(r.Cells("Name").Value)

            Dim hay As String = (If(idText, "") & " " & If(nameText, "")).ToUpperInvariant()

            r.Visible = hay.Contains(kw)
        Next
    End Sub

    Private Sub btnCAASearchSearch_Click(sender As Object, e As EventArgs) Handles btnCAASearchSearch.Click
        ApplyCAASearchFilter_Unbound()
    End Sub

    Private Sub tbSearchSearch_KeyDown(sender As Object, e As KeyEventArgs) Handles tbSearchSearch.KeyDown
        If e.KeyCode = Keys.Enter Then
            e.SuppressKeyPress = True
            ApplyCAASearchFilter_Unbound()
        End If
    End Sub

    Private Async Sub btnCAARawData_Click(sender As Object, e As EventArgs) Handles btnCAARawData.Click
        Try
            If dvgCauseandAction Is Nothing Then Exit Sub
            If dtpCAAFROM Is Nothing OrElse dtpCAATO Is Nothing Then
                MessageBox.Show("Date pickers are missing.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Sub
            End If

            If clbCAARAB Is Nothing Then
                MessageBox.Show("RAB checklist was not found.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Sub
            End If

            If tbCAAActions Is Nothing Then
                MessageBox.Show("Actions textbox was not found.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Sub
            End If

            If String.IsNullOrWhiteSpace(ms_connection2) Then
                MessageBox.Show("Database connection string is missing.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Sub
            End If

            If _caaRawLoader Is Nothing Then
                Throw New Exception("CAA raw loader is not initialized.")
            End If

            If _caaRawLoader.IsLoading Then Exit Sub

            _caaRawLoader.Reset()

            Dim DEBUG_SQL As Boolean = False

            Dim dateFrom As DateTime = dtpCAAFROM.Value.Date
            Dim dateTo As DateTime = dtpCAATO.Value.Date

            If dateTo < dateFrom Then
                MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
                Exit Sub
            End If

            Dim dateToExclusive As DateTime = dateTo.AddDays(1)

            Dim selectedRabs As New List(Of String)
            Dim hasAll As Boolean = False

            For Each item In clbCAARAB.CheckedItems
                Dim v As String = If(item, "").ToString().Trim()
                If v.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then
                    hasAll = True
                    Exit For
                End If
                If v <> "" Then selectedRabs.Add(v)
            Next

            If hasAll Then selectedRabs.Clear()

            Dim selectedActionIds As New List(Of Integer)
            Dim actionKeywords As New List(Of String)

            Dim actionText As String = If(tbCAAActions.Text, "").Trim()
            If actionText <> "" Then
                For Each piece As String In actionText.Split(","c)
                    Dim token As String = piece.Trim()
                    If token = "" Then Continue For

                    Dim id As Integer
                    If Integer.TryParse(token, id) Then
                        If Not selectedActionIds.Contains(id) Then selectedActionIds.Add(id)
                    Else
                        If Not actionKeywords.Any(Function(x) x.Equals(token, StringComparison.OrdinalIgnoreCase)) Then
                            actionKeywords.Add(token)
                        End If
                    End If
                Next
            End If

            Dim dtFinal As DataTable = Await Task.Run(Function()
                                                          Dim dt As New DataTable()
                                                          Dim DB As String = "ects"

                                                          Dim sql As String =
$"SELECT 
    c.case_id,
    d.docket_number AS `Docket number`,
    c.case_type_code AS `Case type`,
    c.case_title AS `Case title`,
    d.org_code AS `Rab`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Date Filed`,
    IFNULL(cac.actioni, 'None') AS `Nature of case`,
    IFNULL(dd.date_disposed, 'Pending') AS `Date disposed`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`
FROM {DB}.cases c
LEFT JOIN {DB}.dockets d 
    ON d.docket_id = c.docket_id

LEFT JOIN (
    SELECT 
        aaa.case_id, 
        GROUP_CONCAT(DISTINCT 
            IF(bbb.others_flag = 'Y', 
                CONCAT(bbb.action_cause_name, ' - ', aaa.action_cause_others), 
                bbb.action_cause_name
            )
            ORDER BY bbb.action_cause_name
            SEPARATOR '|'
        ) AS actioni
    FROM {DB}.case_action_causes aaa
    JOIN {DB}.param_action_causes bbb 
        ON bbb.action_cause_id = aaa.action_cause_id
    GROUP BY aaa.case_id
) cac 
    ON c.case_id = cac.case_id

{{ACTION_JOIN}}

LEFT JOIN (
    SELECT bb.*
    FROM {DB}.docket_disposition AS bb
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MinID
        FROM {DB}.docket_disposition
        GROUP BY docket_id
    ) xm
        ON bb.docket_id = xm.docket_id
       AND bb.disposition_id = xm.MinID
) AS dd
    ON dd.docket_id = d.docket_id

LEFT JOIN {DB}.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    UPPER(TRIM(c.case_type_code)) = 'CASE'
    AND c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToExclusive
    AND c.process_by IS NOT NULL
"

                                                          If selectedRabs.Count > 0 Then
                                                              Dim rabParams As New List(Of String)
                                                              For i As Integer = 0 To selectedRabs.Count - 1
                                                                  rabParams.Add("@RAB" & i)
                                                              Next

                                                              sql &= " AND UPPER(TRIM(IFNULL(d.org_code,''))) IN (" &
                                                                 String.Join(",", rabParams.Select(Function(x) "UPPER(TRIM(" & x & "))")) &
                                                                 ")" & vbCrLf
                                                          End If

                                                          Dim actionJoin As String = ""
                                                          If selectedActionIds.Count > 0 Then
                                                              Dim actParams As New List(Of String)
                                                              For i As Integer = 0 To selectedActionIds.Count - 1
                                                                  actParams.Add("@ACT" & i)
                                                              Next

                                                              actionJoin =
$"LEFT JOIN (
    SELECT case_id
    FROM {DB}.case_action_causes
    WHERE action_cause_id IN ({String.Join(",", actParams)})
    GROUP BY case_id
) actMatch
    ON actMatch.case_id = c.case_id
"
                                                          End If

                                                          sql = sql.Replace("{ACTION_JOIN}", actionJoin)

                                                          If selectedActionIds.Count > 0 OrElse actionKeywords.Count > 0 Then
                                                              Dim parts As New List(Of String)

                                                              If selectedActionIds.Count > 0 Then
                                                                  parts.Add("actMatch.case_id IS NOT NULL")
                                                              End If

                                                              If actionKeywords.Count > 0 Then
                                                                  Dim kwParts As New List(Of String)
                                                                  For i As Integer = 0 To actionKeywords.Count - 1
                                                                      kwParts.Add("UPPER(IFNULL(cac.actioni,'')) LIKE CONCAT('%', UPPER(@KW" & i & "), '%')")
                                                                  Next
                                                                  parts.Add("(" & String.Join(" OR ", kwParts) & ")")
                                                              End If

                                                              sql &= " AND (" & String.Join(" OR ", parts) & ")" & vbCrLf
                                                          End If

                                                          sql &= " ORDER BY c.filed_date ASC;"

                                                          Using conn As New MySqlConnection(ms_connection2),
                                                            cmd As New MySqlCommand(sql, conn)

                                                              cmd.CommandTimeout = 0

                                                              cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                                                              cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive

                                                              For i As Integer = 0 To selectedRabs.Count - 1
                                                                  cmd.Parameters.Add("@RAB" & i, MySqlDbType.VarChar).Value = selectedRabs(i)
                                                              Next

                                                              For i As Integer = 0 To selectedActionIds.Count - 1
                                                                  cmd.Parameters.Add("@ACT" & i, MySqlDbType.Int32).Value = selectedActionIds(i)
                                                              Next

                                                              For i As Integer = 0 To actionKeywords.Count - 1
                                                                  cmd.Parameters.Add("@KW" & i, MySqlDbType.VarChar).Value = actionKeywords(i)
                                                              Next

                                                              If DEBUG_SQL Then
                                                                  Dim dbg As New System.Text.StringBuilder()
                                                                  dbg.AppendLine(sql)
                                                                  dbg.AppendLine("---- PARAMS ----")
                                                                  For Each p As MySqlParameter In cmd.Parameters
                                                                      dbg.AppendLine($"{p.ParameterName} = {p.Value}")
                                                                  Next
                                                                  MessageBox.Show(dbg.ToString(), "CAA DEBUG")
                                                              End If

                                                              Using da As New MySqlDataAdapter(cmd)
                                                                  conn.Open()
                                                                  da.Fill(dt)
                                                              End Using
                                                          End Using

                                                          Return dt
                                                      End Function)

            _caaRawLoader.Start(dtFinal, "Loading CAA raw data...")

            For Each col As DataGridViewColumn In dvgCauseandAction.Columns
                col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft
            Next
            dvgCauseandAction.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft
            dvgCauseandAction.RowHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft

        Catch ex As Exception
            MessageBox.Show("Error loading CAA Raw Data: " & ex.Message,
                    "Database Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub btnCAAPurelySearch_Click(sender As Object, e As EventArgs) Handles btnCAAPurelySearch.Click
        Try
            UpdateGridRowCountLabel(dvgCauseandAction, lblCAAResults, "Viewer Results: ")
            ClearGrid(dvgCauseandAction)

            ' --- Date range ---
            Dim dateFrom As DateTime = dtpCAAFROM.Value.Date
            Dim dateTo As DateTime = dtpCAATO.Value.Date

            If dateTo < dateFrom Then
                MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                            "Invalid Date Range", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Exit Sub
            End If

            Dim dateToExclusive As DateTime = dateTo.AddDays(1)

            ' --- RAB checklist (supports ALL) ---
            Dim selectedRabs As New List(Of String)
            Dim hasAll As Boolean = False

            For Each item In clbCAARAB.CheckedItems
                Dim v As String = If(item, "").ToString().Trim()
                If v.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then
                    hasAll = True
                    Exit For
                End If
                If v <> "" Then selectedRabs.Add(v)
            Next

            If hasAll Then selectedRabs.Clear()

            ' --- Action bucket(s) input: comma-separated NAMES ---
            Dim actionText As String = If(tbCAAActions.Text, "").Trim()
            If String.IsNullOrWhiteSpace(actionText) Then
                MessageBox.Show("Please enter one or more Action Cause keywords (comma-separated). Example: Illegal Dismissal, Money Claims",
                            "Missing Action", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim buckets As List(Of String) =
            actionText.Split(","c).
            Select(Function(x) x.Trim()).
            Where(Function(x) Not String.IsNullOrWhiteSpace(x)).
            Distinct(StringComparer.OrdinalIgnoreCase).
            ToList()

            If buckets.Count = 0 Then Exit Sub

            ' --- Bucket KEY per choice = LAST WORD ---
            Dim bucketKeys As List(Of String) =
            buckets.Select(Function(s)
                               Dim parts = s.Split(New Char() {" "c}, StringSplitOptions.RemoveEmptyEntries)
                               Return parts(parts.Length - 1)
                           End Function).ToList()

            ' --- Build a derived table for buckets: (BucketName, Keyword, Pattern) ---
            Dim bucketSqlParts As New List(Of String)
            For i As Integer = 0 To buckets.Count - 1
                bucketSqlParts.Add(
                "SELECT @BName" & i & " AS BucketName, @BKey" & i & " AS Keyword, CONCAT('%', @BKey" & i & ", '%') AS Pattern"
            )
            Next

            Dim bucketsDerivedSql As String = String.Join(vbCrLf & "UNION ALL" & vbCrLf, bucketSqlParts)

            Dim sql As String =
$"
SELECT
    d.docket_number AS `Docket number`,
    c.case_type_code AS `Case type`,
    c.case_title AS `Case title`,
    d.org_code AS `Rab`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Date Filed`,
    IFNULL(dd.no_of_males, 0) AS `No of males benefitted`,
    IFNULL(dd.no_of_females, 0) AS `No of females benefitted`,
    IFNULL(rp.req_count, 0) AS `Requesting Party count`,
    IFNULL(dd.date_disposed, 'Pending') AS `Date disposed`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`,
    dd.amount_awarded AS `Amount awarded`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IFNULL(u.mname,''))) AS `LA`,
    cac.BucketName AS `Action Bucket`,
    cac.actioni AS `Nature of case`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id
JOIN ects_core.users u
    ON u.user_id = c.process_by

LEFT JOIN (
    SELECT case_id, COUNT(*) AS req_count
    FROM ects.case_parties
    WHERE case_party_type LIKE 'P%'
    GROUP BY case_id
) rp
    ON rp.case_id = c.case_id

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    JOIN (
        SELECT docket_id, MIN(disposition_id) AS disposition_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
      ON bb.docket_id = x.docket_id
     AND bb.disposition_id = x.disposition_id
) dd
    ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

/* ✅ STRICT bucket (per choice): match by LAST WORD, and NO other action causes allowed */
JOIN (
    SELECT
        ca.case_id,
        b.BucketName,
        GROUP_CONCAT(
            DISTINCT IF(pac.others_flag='Y',
                CONCAT(pac.action_cause_name,' - ', ca.action_cause_others),
                pac.action_cause_name
            )
            ORDER BY pac.action_cause_name
            SEPARATOR ' | '
        ) AS actioni
    FROM ects.case_action_causes ca
    JOIN ects.param_action_causes pac
        ON pac.action_cause_id = ca.action_cause_id
    JOIN (
        {bucketsDerivedSql}
    ) b
      ON (
            UPPER(TRIM(SUBSTRING_INDEX(TRIM(pac.action_cause_name), ' ', -1))) LIKE UPPER(TRIM(b.Pattern))
         OR UPPER(TRIM(SUBSTRING_INDEX(TRIM(IFNULL(pac.action_cause_short_name,'')), ' ', -1))) LIKE UPPER(TRIM(b.Pattern))
         )
    GROUP BY ca.case_id, b.BucketName, b.Pattern
    HAVING
        actioni IS NOT NULL AND TRIM(actioni) <> ''
        AND NOT EXISTS (
            SELECT 1
            FROM ects.case_action_causes ca2
            JOIN ects.param_action_causes pac2
                ON pac2.action_cause_id = ca2.action_cause_id
            WHERE ca2.case_id = ca.case_id
              AND NOT (
                    UPPER(TRIM(SUBSTRING_INDEX(TRIM(pac2.action_cause_name), ' ', -1))) LIKE UPPER(TRIM(b.Pattern))
                 OR UPPER(TRIM(SUBSTRING_INDEX(TRIM(IFNULL(pac2.action_cause_short_name,'')), ' ', -1))) LIKE UPPER(TRIM(b.Pattern))
              )
        )
) cac
  ON cac.case_id = c.case_id

WHERE
    c.process_by IS NOT NULL
    AND c.case_type_code = 'CASE'
    AND d.org_code IS NOT NULL
    AND d.docket_number IS NOT NULL
    AND c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToExclusive
    AND cac.actioni IS NOT NULL
    AND TRIM(cac.actioni) <> ''
"

            ' --- Optional RAB filter (if not ALL) ---
            If selectedRabs.Count > 0 Then
                Dim rabParams As New List(Of String)
                For i As Integer = 0 To selectedRabs.Count - 1
                    rabParams.Add("@RAB" & i)
                Next

                sql &= " AND UPPER(TRIM(d.org_code)) IN (" &
                   String.Join(",", rabParams.Select(Function(p) "UPPER(TRIM(" & p & "))")) &
                   ")" & vbCrLf
            End If

            sql &= " ORDER BY c.filed_date ASC;"

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive

                ' Bucket params: full name + last-word key
                For i As Integer = 0 To buckets.Count - 1
                    cmd.Parameters.Add("@BName" & i, MySqlDbType.VarChar).Value = buckets(i)
                    cmd.Parameters.Add("@BKey" & i, MySqlDbType.VarChar).Value = bucketKeys(i)
                Next

                For i As Integer = 0 To selectedRabs.Count - 1
                    cmd.Parameters.Add("@RAB" & i, MySqlDbType.VarChar).Value = selectedRabs(i)
                Next

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgCauseandAction.DataSource = dt
                dvgCauseandAction.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgCauseandAction.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                ' Hide bucket column (if present)
                If dvgCauseandAction.Columns.Contains("Action Bucket") Then
                    dvgCauseandAction.Columns("Action Bucket").Visible = False
                End If
                If dvgCauseandAction.Columns.Contains("Active Bucket") Then
                    dvgCauseandAction.Columns("Active Bucket").Visible = False
                End If

                UpdateGridRowCountLabel(dvgCauseandAction, lblCAAResults, "Viewer Results: ")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading CAA results: " & ex.Message,
                        "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub



    Private Sub BuildCAAActionFilter(ByVal DB As String,
                                 ByVal strict As Boolean,
                                 ByVal selectedActionIds As List(Of Integer),
                                 ByVal actionKeywords As List(Of String),
                                 ByRef actionJoin As String,
                                 ByRef actionWhere As String)

        actionJoin = ""
        actionWhere = ""

        If (selectedActionIds Is Nothing OrElse selectedActionIds.Count = 0) AndAlso
       (actionKeywords Is Nothing OrElse actionKeywords.Count = 0) Then
            Exit Sub
        End If

        Dim parts As New List(Of String)

        ' ===== IDs =====
        If selectedActionIds IsNot Nothing AndAlso selectedActionIds.Count > 0 Then
            Dim actParams As New List(Of String)
            For i As Integer = 0 To selectedActionIds.Count - 1
                actParams.Add("@ACT" & i)
            Next

            ' In strict mode: require ALL IDs -> matchCount = number of selected IDs
            ' In loose mode: require ANY ID -> matchCount > 0
            actionJoin =
$"LEFT JOIN (
    SELECT case_id, COUNT(DISTINCT action_cause_id) AS matchCount
    FROM {DB}.case_action_causes
    WHERE action_cause_id IN ({String.Join(",", actParams)})
    GROUP BY case_id
) actMatch
    ON actMatch.case_id = c.case_id
"

            If strict Then
                parts.Add("IFNULL(actMatch.matchCount,0) = " & selectedActionIds.Count)
            Else
                parts.Add("IFNULL(actMatch.matchCount,0) > 0")
            End If
        End If

        ' ===== Keywords (Nature of case text) =====
        If actionKeywords IsNot Nothing AndAlso actionKeywords.Count > 0 Then
            Dim kwParts As New List(Of String)

            For i As Integer = 0 To actionKeywords.Count - 1
                Dim clause As String =
                "UPPER(IFNULL(cac.actioni,'')) LIKE CONCAT('%', UPPER(@KW" & i & "), '%')"
                kwParts.Add(clause)
            Next

            If strict Then
                ' ALL keywords must match
                parts.Add("(" & String.Join(" AND ", kwParts) & ")")
            Else
                ' ANY keyword can match
                parts.Add("(" & String.Join(" OR ", kwParts) & ")")
            End If
        End If

        ' Combine:
        ' - strict: must satisfy ALL parts (IDs condition AND keyword condition)
        ' - loose: satisfy ANY part (IDs condition OR keyword condition)
        If strict Then
            actionWhere = " AND (" & String.Join(" AND ", parts) & ")" & vbCrLf
        Else
            actionWhere = " AND (" & String.Join(" OR ", parts) & ")" & vbCrLf
        End If
    End Sub

    Private Sub btnCAARABCount_Click(sender As Object, e As EventArgs) Handles btnCAARABCount.Click
        Try
            ' --- Date range ---
            Dim dateFrom As DateTime = dtpCAAFROM.Value.Date
            Dim dateTo As DateTime = dtpCAATO.Value.Date

            If dateTo < dateFrom Then
                MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                            "Invalid Date Range", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Exit Sub
            End If

            ' exclusive end
            Dim dateToExclusive As DateTime = dateTo.AddDays(1)

            ' --- Action IDs textbox (tbCAAActions) comma-separated ---
            Dim selectedActionIds As New List(Of Integer)
            Dim actionText As String = If(tbCAAActions.Text, "").Trim()

            If actionText <> "" Then
                For Each piece As String In actionText.Split(","c)
                    Dim token As String = piece.Trim()
                    If token = "" Then Continue For

                    Dim id As Integer
                    If Integer.TryParse(token, id) Then
                        If Not selectedActionIds.Contains(id) Then selectedActionIds.Add(id)
                    End If
                Next
            End If

            ' --- SQL (counts per RAB; shows ALL org_code; no RAB filter) ---
            Dim sql As String =
    "SELECT
    d.org_code AS `RAB`,
    COUNT(DISTINCT c.case_id) AS `No of Cases`
FROM cases c
JOIN dockets d
    ON d.docket_id = c.docket_id
{ACTION_JOIN}
WHERE
    c.case_type_code = 'CASE'
    AND c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToExclusive
GROUP BY
    d.org_code
ORDER BY
    d.org_code;"

            ' Friendly action filter (ANY match): if actions provided, require at least one match
            Dim actionJoin As String = ""
            If selectedActionIds.Count > 0 Then
                Dim actParams As New List(Of String)
                For i As Integer = 0 To selectedActionIds.Count - 1
                    actParams.Add("@ACT" & i)
                Next

                actionJoin =
    "INNER JOIN (
    SELECT DISTINCT case_id
    FROM case_action_causes
    WHERE action_cause_id IN (" & String.Join(",", actParams) & ")
) actMatch
    ON actMatch.case_id = c.case_id
"
            End If

            sql = sql.Replace("{ACTION_JOIN}", actionJoin)

            ' --- Run query ---
            Using conn As New MySqlConnection(ms_connection2),
                  cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@DateFrom", dateFrom)
                cmd.Parameters.AddWithValue("@DateToExclusive", dateToExclusive)

                ' Action parameters
                For i As Integer = 0 To selectedActionIds.Count - 1
                    cmd.Parameters.AddWithValue("@ACT" & i, selectedActionIds(i))
                Next

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                ' ✅ Change dvgCAA to your intended grid if needed
                dvgCauseandAction.DataSource = dt
                dvgCauseandAction.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgCauseandAction.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading CAA RAB Count: " & ex.Message,
                        "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub rbIndustryClassRAB_CheckedChanged(sender As Object, e As EventArgs) Handles rbIndustryClassRAB.CheckedChanged
        If rbIndustryClassRAB.Checked Then
            Panel23.Visible = True
            Panel23.BringToFront()
            cmbIndustryRAB.Visible = False
            Label26.Visible = False
            Label23.Visible = True
            dtpIndustryClassFROM.Visible = True
            Label22.Visible = True
            dtpIndustryClassTO.Visible = True
            Label24.Visible = True
            cmbIndustryClass.Visible = True
        Else
            Panel23.Visible = False
        End If
    End Sub

    Private Sub rbIndustryClassArbiter_CheckedChanged(sender As Object, e As EventArgs) Handles rbIndustryClassArbiter.CheckedChanged
        If rbIndustryClassArbiter.Checked Then
            Panel23.Visible = True
            Panel23.BringToFront()
            cmbIndustryRAB.Visible = True
            Label26.Visible = True
            Label23.Visible = True
            dtpIndustryClassFROM.Visible = True
            Label22.Visible = True
            dtpIndustryClassTO.Visible = True
            Label24.Visible = True
            cmbIndustryClass.Visible = True
        Else
            Panel23.Visible = False
        End If
    End Sub

    Private Sub rbIndustryClassIndustry_CheckedChanged(sender As Object, e As EventArgs) Handles rbIndustryClassIndustry.CheckedChanged
        If rbIndustryClassIndustry.Checked Then
            Panel23.Visible = True
            Panel23.BringToFront()
            cmbIndustryRAB.Visible = True
            Label26.Visible = True
            Label23.Visible = True
            dtpIndustryClassFROM.Visible = True
            Label22.Visible = True
            dtpIndustryClassTO.Visible = True
            Label24.Visible = False
            cmbIndustryClass.Visible = False
        Else
            Panel23.Visible = False
        End If
    End Sub

    Private Sub rbIndustryClassDisposition_CheckedChanged(sender As Object, e As EventArgs) Handles rbIndustryClassDisposition.CheckedChanged
        If rbIndustryClassDisposition.Checked Then
            Panel23.Visible = True
            Panel23.BringToFront()
            cmbIndustryRAB.Visible = True
            Label26.Visible = True
            Label23.Visible = True
            dtpIndustryClassFROM.Visible = True
            Label22.Visible = True
            dtpIndustryClassTO.Visible = True
            Label24.Visible = True
            cmbIndustryClass.Visible = True
        Else
            Panel23.Visible = False
        End If
    End Sub

    Private Async Sub btnIndustryClassSearch_Click(sender As Object, e As EventArgs) Handles btnIndustryClassSearch.Click
        Dim controllerName As String =
        If(btnIndustryClassSearch.Name.StartsWith("btn"),
           btnIndustryClassSearch.Name.Substring(3),
           btnIndustryClassSearch.Name)

        Dim routeName As String = btnIndustryClassSearch.Name
        Dim paramsValue As String = BuildIndustryClassAuditParams(0)

        Try
            If dtpIndustryClassFROM.Value.Date > dtpIndustryClassTO.Value.Date Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "The FROM date cannot be later than the TO date."
            )

                MessageBox.Show("The FROM date cannot be later than the TO date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            If rbIndustryClassRawData IsNot Nothing AndAlso rbIndustryClassRawData.Checked Then
                routeName = rbIndustryClassRawData.Name & " / " & btnIndustryClassSearch.Name

                Await LoadIndustryClassRawDataAsync()

                Dim resultCount As Integer = GetIndustryClassResultCountForAudit()
                paramsValue = BuildIndustryClassAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbIndustryClassRAB IsNot Nothing AndAlso rbIndustryClassRAB.Checked Then
                routeName = rbIndustryClassRAB.Name & " / " & btnIndustryClassSearch.Name

                LoadIndustryClassRABSummary()

                Dim resultCount As Integer = GetIndustryClassResultCountForAudit()
                paramsValue = BuildIndustryClassAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbIndustryClassArbiter IsNot Nothing AndAlso rbIndustryClassArbiter.Checked Then
                routeName = rbIndustryClassArbiter.Name & " / " & btnIndustryClassSearch.Name

                LoadIndustryClassArbiterSummary()

                Dim resultCount As Integer = GetIndustryClassResultCountForAudit()
                paramsValue = BuildIndustryClassAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbIndustryClassIndustry IsNot Nothing AndAlso rbIndustryClassIndustry.Checked Then
                routeName = rbIndustryClassIndustry.Name & " / " & btnIndustryClassSearch.Name

                LoadIndustryClassIndustryCount()

                Dim resultCount As Integer = GetIndustryClassResultCountForAudit()
                paramsValue = BuildIndustryClassAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbIndustryClassDisposition IsNot Nothing AndAlso rbIndustryClassDisposition.Checked Then
                routeName = rbIndustryClassDisposition.Name & " / " & btnIndustryClassSearch.Name

                LoadIndustryClassDisposition()

                Dim resultCount As Integer = GetIndustryClassResultCountForAudit()
                paramsValue = BuildIndustryClassAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            routeName = btnIndustryClassSearch.Name
            paramsValue = BuildIndustryClassAuditParams(0)

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            "Please select a report option first."
        )

            MessageBox.Show("Please select a report option first.",
                        "No Selection",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information)

        Catch ex As Exception
            If String.IsNullOrWhiteSpace(routeName) Then
                routeName = btnIndustryClassSearch.Name
            End If

            If String.IsNullOrWhiteSpace(paramsValue) Then
                paramsValue = BuildIndustryClassAuditParams(0)
            End If

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading industry classification report: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function BuildIndustryClassAuditParams(Optional resultCount As Integer = 0) As String
        Dim dateFromText As String = ""
        Dim dateToText As String = ""
        Dim rabText As String = ""
        Dim industryText As String = ""

        If dtpIndustryClassFROM IsNot Nothing Then
            dateFromText = dtpIndustryClassFROM.Value.ToString("yyyy-MM-dd")
        End If

        If dtpIndustryClassTO IsNot Nothing Then
            dateToText = dtpIndustryClassTO.Value.ToString("yyyy-MM-dd")
        End If

        If cmbIndustryRAB IsNot Nothing Then
            rabText = If(cmbIndustryRAB.Text, "").Trim()
        End If

        If cmbIndustryClass IsNot Nothing Then
            industryText = If(cmbIndustryClass.Text, "").Trim()
        End If

        Return "DateFrom=" & dateFromText &
           "; DateTo=" & dateToText &
           "; RAB=" & rabText &
           "; IndustryClass=" & industryText &
           "; Result=" & resultCount.ToString()
    End Function

    Private Function GetIndustryClassResultCountForAudit() As Integer
        If dvgIndustryClass Is Nothing Then Return 0

        If TypeOf dvgIndustryClass.DataSource Is DataTable Then
            Return DirectCast(dvgIndustryClass.DataSource, DataTable).Rows.Count
        End If

        If TypeOf dvgIndustryClass.DataSource Is DataView Then
            Return DirectCast(dvgIndustryClass.DataSource, DataView).Count
        End If

        Dim rowCount As Integer = 0

        For Each row As DataGridViewRow In dvgIndustryClass.Rows
            If Not row.IsNewRow Then rowCount += 1
        Next

        Return rowCount
    End Function

    ' ================================
    ' Industry Class Raw Data (called by btnSearch when rbIndustryClassRawData is checked)
    ' ================================
    Private Async Function LoadIndustryClassRawDataAsync() As Task
        Try
            ' VALIDATION
            If dvgIndustryClass Is Nothing Then Exit Function
            If dtpIndustryClassFROM Is Nothing OrElse dtpIndustryClassTO Is Nothing Then
                MessageBox.Show("Date filters are not available.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Function
            End If

            If String.IsNullOrWhiteSpace(ms_connection2) Then
                MessageBox.Show("Database connection string is missing.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Function
            End If

            If _industryRawLoader Is Nothing Then
                Throw New Exception("Industry raw loader is not initialized.")
            End If

            If _industryRawLoader.IsLoading Then Exit Function

            _industryRawLoader.Reset()

            Dim dateFrom As DateTime = dtpIndustryClassFROM.Value.Date
            Dim dateToExclusive As DateTime = dtpIndustryClassTO.Value.Date.AddDays(1)

            If dateToExclusive <= dateFrom Then
                MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
                Exit Function
            End If

            ' Optional RAB filter
            Dim orgCode As String = ""
            If cmbIndustryRAB IsNot Nothing Then
                If cmbIndustryRAB.SelectedValue IsNot Nothing Then
                    orgCode = Convert.ToString(cmbIndustryRAB.SelectedValue).Trim()
                Else
                    orgCode = If(cmbIndustryRAB.Text, "").Trim()
                End If
            End If

            If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""
            orgCode = orgCode.Trim().ToUpperInvariant()

            ' Optional industry filter
            Dim industryId As Integer = 0
            If cmbIndustryClass IsNot Nothing AndAlso cmbIndustryClass.SelectedValue IsNot Nothing Then
                Integer.TryParse(Convert.ToString(cmbIndustryClass.SelectedValue), industryId)
            End If

            Dim dtFinal As DataTable = Await Task.Run(Function()
                                                          Dim sql As String =
"SELECT
    c.case_id AS `Case ID`,
    d.docket_number AS `Docket number`,
    YEAR(c.filed_date)  AS `Filed Year`,
    MONTH(c.filed_date) AS `Filed Month`,
    DAY(c.filed_date)   AS `Filed Day`,

    GROUP_CONCAT(
        DISTINCT
        CASE
            WHEN p.company_name IS NOT NULL AND p.company_name <> ''
                THEN p.company_name
            ELSE CONCAT(IFNULL(p.last_name,''), ', ', IFNULL(p.first_name,''))
        END
        ORDER BY
            CASE
                WHEN p.company_name IS NOT NULL AND p.company_name <> ''
                    THEN p.company_name
                ELSE p.last_name
            END
        SEPARATOR ' / '
    ) AS `Company name`,

    GROUP_CONCAT(
        DISTINCT pic.industry_classification_name
        ORDER BY pic.industry_classification_name
        SEPARATOR ' / '
    ) AS `Industry class`,

    d.org_code AS `RAB`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IFNULL(u.mname,''))) AS `Labor Arbiter`,
    IFNULL(cacd.actioni, 'NO ACTION CAUSE') AS `Nature of case`,
    COUNT(DISTINCT pw.party_id) AS `No of workers involved`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`,
    IFNULL(dd.date_disposed, 'Pending') AS `Date disposed`,
    dd.amount_awarded AS `Amount awarded`

FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id

LEFT JOIN ects_core.users u
    ON u.user_id = c.process_by

LEFT JOIN ects.case_parties cp
    ON cp.case_id = c.case_id
   AND cp.case_party_type LIKE 'C%'

LEFT JOIN ects.parties p
    ON p.party_id = cp.party_id

LEFT JOIN ects.party_companies pc
    ON pc.party_id = p.party_id

LEFT JOIN ects.param_industry_classifications pic
    ON pic.industry_classification_id = pc.industry_classification_id

LEFT JOIN ects.case_parties pw
    ON pw.case_id = c.case_id
   AND pw.case_party_type LIKE 'P%'

LEFT JOIN (
    SELECT
        aaa.case_id,
        GROUP_CONCAT(
            DISTINCT
            IF(
                bbb.others_flag = 'Y',
                CONCAT(bbb.action_cause_name, ' - ', aaa.action_cause_others),
                bbb.action_cause_name
            )
            ORDER BY bbb.action_cause_name
            SEPARATOR ' | '
        ) AS actioni
    FROM ects.case_action_causes aaa
    LEFT JOIN ects.param_action_causes bbb
        ON aaa.action_cause_id = bbb.action_cause_id
    GROUP BY aaa.case_id
) cacd
    ON cacd.case_id = c.case_id

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MinID
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
        ON x.docket_id = bb.docket_id
       AND x.MinID = bb.disposition_id
) dd
    ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    c.case_type_code = 'CASE'
    AND c.process_by IS NOT NULL
    AND c.filed_date >= @DateFrom
    AND c.filed_date < @DateToExclusive
    AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
    AND (@IndustryId = 0 OR pc.industry_classification_id = @IndustryId)
    {RAB_MODULE_FILTER}

GROUP BY
    c.case_id,
    d.docket_number,
    YEAR(c.filed_date),
    MONTH(c.filed_date),
    DAY(c.filed_date),
    d.org_code,
    u.lname, u.fname, u.mname,
    cacd.actioni,
    pdt.disposition_type,
    dd.date_disposed,
    dd.amount_awarded

ORDER BY
    c.filed_date ASC,
    d.docket_number ASC;"

                                                          Dim dt As New DataTable()

                                                          Using conn As New MySqlConnection(ms_connection2),
                                                            cmd As New MySqlCommand()

                                                              cmd.Connection = conn

                                                              Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                                                              Dim rabModuleClause As String = ""
                                                              AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                                                              sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                                                              cmd.CommandText = sql
                                                              cmd.CommandTimeout = 0

                                                              cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                                                              cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                                                              cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode
                                                              cmd.Parameters.Add("@IndustryId", MySqlDbType.Int32).Value = industryId

                                                              Using da As New MySqlDataAdapter(cmd)
                                                                  conn.Open()
                                                                  da.Fill(dt)
                                                              End Using
                                                          End Using

                                                          Return dt
                                                      End Function)

            _industryRawLoader.Start(dtFinal, "Loading Industry Class raw data...")

        Catch ex As Exception
            MessageBox.Show("Error loading Industry Class raw data: " & ex.Message,
                    "Database Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Function

    Private Sub LoadIndustryClassRABSummary()
        ClearGrid(dvgIndustryClass)
        UpdateGridRowCountLabel(dvgIndustryClass, lblIndustryResults, "No of Rows: ", lblIndustryTotalCase, "Total No of Cases: ")

        Try
            'VALIDATION
            If dvgIndustryClass Is Nothing Then Exit Sub
            If dtpIndustryClassFROM Is Nothing OrElse dtpIndustryClassTO Is Nothing Then
                MessageBox.Show("Date filters are not available.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            ' --- Date range ---
            Dim dateFrom As DateTime = dtpIndustryClassFROM.Value.Date
            Dim dateToExclusive As DateTime = dtpIndustryClassTO.Value.Date.AddDays(1)

            If dateToExclusive <= dateFrom Then
                MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            ' --- Optional industry filter (0 = ALL) ---
            Dim industryId As Integer = 0
            If cmbIndustryClass IsNot Nothing AndAlso cmbIndustryClass.SelectedValue IsNot Nothing Then
                Integer.TryParse(Convert.ToString(cmbIndustryClass.SelectedValue), industryId)
            Else
                Dim t As String = If(cmbIndustryClass?.Text, "").Trim()
                If Not String.IsNullOrWhiteSpace(t) Then Integer.TryParse(t, industryId)
            End If

            Dim sql As String =
"SELECT
    d.org_code AS `RAB`,
    pc.industry_classification_id AS `IndustryID`,
    pic.industry_classification_name AS `Industry Class`,
    COUNT(DISTINCT c.case_id) AS `TotalDocketCases`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id

JOIN ects.case_parties cpC
    ON cpC.case_id = c.case_id
   AND cpC.case_party_type LIKE 'C%'

JOIN ects.party_companies pc
    ON pc.party_id = cpC.party_id

JOIN ects.param_industry_classifications pic
    ON pic.industry_classification_id = pc.industry_classification_id

WHERE
    c.case_type_code = 'CASE'
    AND c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToExclusive
    AND (@IndustryId = 0 OR pc.industry_classification_id = @IndustryId)
    {RAB_MODULE_FILTER}

GROUP BY
    d.org_code
ORDER BY
    d.org_code ASC,
    `TotalDocketCases` DESC,
    `Industry Class` ASC;"

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand()

                cmd.Connection = conn

                Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                Dim rabModuleClause As String = ""
                AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                cmd.CommandText = sql

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@IndustryId", MySqlDbType.Int32).Value = industryId

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgIndustryClass.DataSource = Nothing
                dvgIndustryClass.DataSource = dt
                dvgIndustryClass.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgIndustryClass.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                If dvgIndustryClass.Columns.Contains("IndustryID") Then
                    dvgIndustryClass.Columns("IndustryID").Visible = False
                End If

                RemoveHandler dvgIndustryClass.CellClick, AddressOf dvgConstruction_CaseCounts_CellClick
                AddHandler dvgIndustryClass.CellClick, AddressOf dvgConstruction_CaseCounts_CellClick

                UpdateGridRowCountLabel(dvgIndustryClass, lblIndustryResults, "No of Rows: ", lblIndustryTotalCase, "Total No of Cases: ")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading Industry RAB summary: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub LoadIndustryClassArbiterSummary()
        UpdateGridRowCountLabel(dvgIndustryClass, lblIndustryResults, "No of Rows: ", lblIndustryTotalCase, "Total No of Cases: ")
        ClearGrid(dvgIndustryClass)

        Try
            'VALIDATION
            If dvgIndustryClass Is Nothing Then Exit Sub
            If dtpIndustryClassFROM Is Nothing OrElse dtpIndustryClassTO Is Nothing Then
                MessageBox.Show("Date filters are not available.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim dateFrom As DateTime = dtpIndustryClassFROM.Value.Date
            Dim dateTo As DateTime = dtpIndustryClassTO.Value.Date

            If dateTo < dateFrom Then
                MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            Dim dateToExclusive As DateTime = dateTo.AddDays(1)

            Dim orgCode As String = If(GetSelectedOrgCode(), "").Trim()
            If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""
            orgCode = orgCode.Trim().ToUpperInvariant()

            Dim industryId As Integer = GetSelectedIndustryId() ' 0 = ALL

            Dim sql As String =
"SELECT
    d.org_code AS `RAB`,
    u.user_id AS `ArbiterId`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IF(u.mname = '' OR u.mname IS NULL, '', u.mname))) AS `LA`,
    COUNT(DISTINCT c.case_id) AS `ATotalDocketCases`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id

JOIN ects.case_parties cpC
    ON cpC.case_id = c.case_id
   AND cpC.case_party_type LIKE 'C%'

JOIN ects.party_companies pc
    ON pc.party_id = cpC.party_id

JOIN ects_core.users u
    ON u.user_id = c.process_by

WHERE
    c.case_type_code = 'CASE'
    AND c.filed_date >= @DateFrom
    AND c.filed_date < @DateToExclusive
    AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
    AND (@IndustryId = 0 OR pc.industry_classification_id = @IndustryId)
    {RAB_MODULE_FILTER}

GROUP BY
    d.org_code,
    u.user_id, u.lname, u.fname, u.mname

ORDER BY
    d.org_code ASC,
    `ATotalDocketCases` DESC,
    `LA` ASC;"

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand()

                cmd.Connection = conn

                Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                Dim rabModuleClause As String = ""
                AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                cmd.CommandText = sql

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode
                cmd.Parameters.Add("@IndustryId", MySqlDbType.Int32).Value = industryId

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgIndustryClass.DataSource = Nothing
                dvgIndustryClass.DataSource = dt
                dvgIndustryClass.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgIndustryClass.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                If dvgIndustryClass.Columns.Contains("ArbiterId") Then
                    dvgIndustryClass.Columns("ArbiterId").Visible = False
                End If

                If dvgIndustryClass.Columns.Contains("ATotalDocketCases") Then
                    dvgIndustryClass.Columns("ATotalDocketCases").DefaultCellStyle.ForeColor = Color.Blue
                    dvgIndustryClass.Columns("ATotalDocketCases").DefaultCellStyle.Font =
                    New Font(dvgIndustryClass.Font, FontStyle.Underline)
                End If

                RemoveHandler dvgIndustryClass.CellClick, AddressOf dvgConstruction_CaseCounts_CellClick
                AddHandler dvgIndustryClass.CellClick, AddressOf dvgConstruction_CaseCounts_CellClick

                UpdateGridRowCountLabel(dvgIndustryClass, lblIndustryResults, "No of Rows: ", lblIndustryTotalCase, "Total No of Cases: ")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading Industry Arbiter summary: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    ' ==========================================
    ' 1) Extracted loader for rbIndustryClassIndustry
    ' ==========================================
    Private Sub LoadIndustryClassIndustryCount()
        UpdateGridRowCountLabel(dvgIndustryClass, lblIndustryResults, "No of Rows: ", lblIndustryTotalCase, "Total No of Cases: ")
        ClearGrid(dvgIndustryClass)

        Try
            'VALIDATION
            If dvgIndustryClass Is Nothing Then Exit Sub
            If dtpIndustryClassFROM Is Nothing OrElse dtpIndustryClassTO Is Nothing Then
                MessageBox.Show("Date filters are not available.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim dateFrom As DateTime = dtpIndustryClassFROM.Value.Date
            Dim dateTo As DateTime = dtpIndustryClassTO.Value.Date

            If dateTo < dateFrom Then
                MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            Dim dateToExclusive As DateTime = dateTo.AddDays(1)

            ' RAB filter (blank = ALL)
            Dim orgCode As String = ""
            If cmbIndustryRAB IsNot Nothing Then
                If cmbIndustryRAB.SelectedValue IsNot Nothing Then
                    orgCode = Convert.ToString(cmbIndustryRAB.SelectedValue).Trim()
                Else
                    orgCode = If(cmbIndustryRAB.Text, "").Trim()
                End If
            End If

            If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""
            orgCode = orgCode.Trim().ToUpperInvariant()

            ' Industry filter (0 = ALL)
            Dim industryId As Integer = GetSelectedIndustryId()

            Dim sql As String =
"SELECT
    d.org_code AS `RAB`,
    pic.industry_classification_name AS `Industry Class`,
    COUNT(DISTINCT c.case_id) AS `No of Cases`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id

JOIN ects.case_parties cp
    ON cp.case_id = c.case_id
   AND cp.case_party_type LIKE 'C%'

JOIN ects.parties p
    ON p.party_id = cp.party_id

LEFT JOIN ects.party_companies pc
    ON pc.party_id = p.party_id

LEFT JOIN ects.param_industry_classifications pic
    ON pic.industry_classification_id = pc.industry_classification_id

WHERE
    c.case_type_code = 'CASE'
    AND c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToExclusive
    AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
    AND (@IndustryId = 0 OR pc.industry_classification_id = @IndustryId)
    AND pic.industry_classification_name IS NOT NULL
    AND TRIM(pic.industry_classification_name) <> ''
    {RAB_MODULE_FILTER}

GROUP BY
    d.org_code,
    pic.industry_classification_name

ORDER BY
    d.org_code ASC,
    `No of Cases` DESC,
    `Industry Class` ASC;"

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand()

                cmd.Connection = conn

                Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                Dim rabModuleClause As String = ""
                AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                cmd.CommandText = sql

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode
                cmd.Parameters.Add("@IndustryId", MySqlDbType.Int32).Value = industryId

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgIndustryClass.DataSource = Nothing
                dvgIndustryClass.DataSource = dt
                dvgIndustryClass.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgIndustryClass.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                dvgIndustryClass.Tag = "COUNT_BY_INDUSTRY_RAB"

                RemoveHandler dvgIndustryClass.CellClick, AddressOf dvgConstruction_NoCases_CellClick
                AddHandler dvgIndustryClass.CellClick, AddressOf dvgConstruction_NoCases_CellClick

                UpdateGridRowCountLabel(dvgIndustryClass, lblIndustryResults, "No of Rows: ", lblIndustryTotalCase, "Total No of Cases: ")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading Industry Class count: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    ' ==========================================
    ' 1) Extracted loader for rbIndustryClassDisposition
    ' ==========================================
    Private Sub LoadIndustryClassDisposition()
        UpdateGridRowCountLabel(dvgIndustryClass, lblIndustryResults, "No of Rows: ", lblIndustryTotalCase, "Total No of Cases: ")
        ClearGrid(dvgIndustryClass)

        Try
            'VALIDATION
            If dvgIndustryClass Is Nothing Then Exit Sub
            If dtpIndustryClassFROM Is Nothing OrElse dtpIndustryClassTO Is Nothing Then
                MessageBox.Show("Date filters are not available.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim dateFrom As DateTime = dtpIndustryClassFROM.Value.Date
            Dim dateTo As DateTime = dtpIndustryClassTO.Value.Date

            If dateTo < dateFrom Then
                MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            Dim dateToExclusive As DateTime = dateTo.AddDays(1)

            Dim orgCode As String = If(GetSelectedOrgCode(), "").Trim()
            If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""
            orgCode = orgCode.Trim().ToUpperInvariant()

            Dim industryId As Integer = GetSelectedIndustryId()

            Dim sql As String =
"SELECT
    YEAR(c.filed_date) AS `Year`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`,
    COUNT(DISTINCT c.case_id) AS `No of Disposition`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id

LEFT JOIN (
    SELECT
        bb.docket_id,
        bb.disposition_type_id,
        bb.date_disposed,
        bb.amount_awarded
    FROM ects.docket_disposition bb
    INNER JOIN (
        SELECT docket_id, MAX(disposition_id) AS MaxID
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
        ON x.docket_id = bb.docket_id
       AND x.MaxID = bb.disposition_id
) dd
    ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    c.case_type_code = 'CASE'
    AND c.filed_date >= @DateFrom
    AND c.filed_date < @DateToExclusive
    AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
    AND (
        @IndustryId = 0
        OR EXISTS (
            SELECT 1
            FROM ects.case_parties cp
            JOIN ects.party_companies pc
                ON pc.party_id = cp.party_id
            WHERE cp.case_id = c.case_id
              AND cp.case_party_type LIKE 'C%'
              AND pc.industry_classification_id = @IndustryId
        )
    )
    {RAB_MODULE_FILTER}

GROUP BY
    YEAR(c.filed_date),
    IFNULL(pdt.disposition_type, 'Pending')

ORDER BY
    `Year` ASC,
    `Disposition type` ASC;"

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand()

                cmd.Connection = conn

                Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                Dim rabModuleClause As String = ""
                AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                cmd.CommandText = sql

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode
                cmd.Parameters.Add("@IndustryId", MySqlDbType.Int32).Value = industryId

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgIndustryClass.DataSource = Nothing
                dvgIndustryClass.DataSource = dt

                RemoveHandler dvgIndustryClass.CellClick, AddressOf dvgConstruction_Disposition_CellClick
                AddHandler dvgIndustryClass.CellClick, AddressOf dvgConstruction_Disposition_CellClick

                dvgIndustryClass.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgIndustryClass.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                UpdateGridRowCountLabel(dvgIndustryClass, lblIndustryResults, "No of Rows: ", lblIndustryTotalCase, "Total No of Cases: ")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading construction disposition data: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub rbOthersRAB_CheckedChanged(sender As Object, e As EventArgs) Handles rbOthersRAB.CheckedChanged
        If rbOthersRAB.Checked Then
            Panel36.Visible = True
            Panel36.BringToFront()
            cmbOtherRAB.Visible = False
            Label7.Visible = True
            Label10.Visible = False
            dtpOtherCategoriesFROM.Visible = True
            Label8.Visible = True
            dtpOtherCategoriesTO.Visible = True
            Label12.Visible = True
            cmbDocketTag.Visible = True
        Else
            Panel36.Visible = False
        End If
    End Sub

    Private Sub rbOthersArbiter_CheckedChanged(sender As Object, e As EventArgs) Handles rbOthersArbiter.CheckedChanged
        If rbOthersArbiter.Checked Then
            Panel36.Visible = True
            Panel36.BringToFront()
            cmbOtherRAB.Visible = True
            Label7.Visible = True
            Label10.Visible = True
            dtpOtherCategoriesFROM.Visible = True
            Label8.Visible = True
            dtpOtherCategoriesTO.Visible = True
            Label12.Visible = True
            cmbDocketTag.Visible = True
        Else
            Panel36.Visible = False
        End If
    End Sub

    '--------------- OTHERS RAW ROW-INCREMENTAL FIELDS ------------------------
    Private _othersRawFull As DataTable = Nothing
    Private _othersRawView As DataTable = Nothing
    Private _othersRawNextRowIndex As Integer = 0

    Private _othersRawTimer As System.Windows.Forms.Timer = Nothing
    Private _othersRawIsLoading As Boolean = False
    Private _othersRawCancelRequested As Boolean = False

    Private Const OTHERS_RAW_ROWS_PER_TICK As Integer = 200
    Private Const OTHERS_RAW_TICK_MS As Integer = 300

    ' ==========================================
    ' Loader for "Others > Raw Data" (rbOthersRawData)
    ' ==========================================
    Private Async Function LoadOthersRawDataAsync() As Task
        Try
            If dvgOtherCategories Is Nothing Then Exit Function
            If _othersRawLoader Is Nothing Then Throw New Exception("Others loader is not initialized.")

            If _othersRawLoader.IsLoading Then Exit Function

            Dim dateFrom As DateTime = dtpOtherCategoriesFROM.Value.Date
            Dim dateToExclusive As DateTime = dtpOtherCategoriesTO.Value.Date.AddDays(1)

            If dateToExclusive <= dateFrom Then
                MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
                Exit Function
            End If

            Dim orgCode As String = ""
            If cmbOtherRAB IsNot Nothing Then
                If cmbOtherRAB.SelectedValue IsNot Nothing Then
                    orgCode = Convert.ToString(cmbOtherRAB.SelectedValue).Trim()
                Else
                    orgCode = If(cmbOtherRAB.Text, "").Trim()
                End If
            End If

            If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""
            orgCode = orgCode.Trim().ToUpperInvariant()

            Dim tagId As Integer
            If cmbDocketTag Is Nothing OrElse cmbDocketTag.SelectedValue Is Nothing OrElse
           Not Integer.TryParse(cmbDocketTag.SelectedValue.ToString(), tagId) Then
                MessageBox.Show("Please select a valid docket tag.",
                        "Invalid Tag",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Function
            End If

            Dim dtFinal As DataTable = Await Task.Run(Function()
                                                          Dim sql As String =
"SELECT
    c.case_id AS `Case ID`,
    d.docket_number AS `Docket Number`,
    d.org_code AS `RAB`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Filed Date`,

    UPPER(CONCAT(
        eu.lname, ', ', eu.fname,
        IF(eu.mname IS NULL OR eu.mname = '', '', CONCAT(' ', eu.mname))
    )) AS `Arbiter`,

    /* ✅ Docket tag NAME(s) excluding ids 9,10,11 */
    IFNULL(tg.docket_tag_names, '') AS `Docket Tag`,

    IFNULL(pdt.disposition_type, 'Pending') AS `Case Status`

FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id

JOIN ects_core.users eu
    ON eu.user_id = c.process_by
JOIN ects_core.user_roles ur
    ON ur.user_id = eu.user_id

LEFT JOIN (
    SELECT
        dt.docket_id,
        GROUP_CONCAT(
            DISTINCT UPPER(TRIM(pdtg.docket_tag_name))
            ORDER BY UPPER(TRIM(pdtg.docket_tag_name))
            SEPARATOR ' / '
        ) AS docket_tag_names
    FROM ects.docket_tags dt
    JOIN ects.param_docket_tags pdtg
        ON pdtg.docket_tag_id = dt.docket_tag_id
    WHERE dt.docket_tag_id NOT IN (9,10,11)
    GROUP BY dt.docket_id
) tg
    ON tg.docket_id = d.docket_id

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MinID
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
        ON x.docket_id = bb.docket_id
       AND x.MinID = bb.disposition_id
) dd
    ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    c.case_type_code = 'CASE'
    AND c.process_by IS NOT NULL
    AND ur.role_code = 'LABOR_ARBITER'
    AND eu.status = 'STATUS_ACTIVE'
    AND c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToExclusive
    AND (@OrgCode = '' OR d.org_code = @OrgCode)

    /* ✅ Tag filter also excludes 9,10,11 */
    AND (
        @TagId = 0
        OR EXISTS (
            SELECT 1
            FROM ects.docket_tags dtf
            WHERE dtf.docket_id = d.docket_id
              AND dtf.docket_tag_id = @TagId
              AND dtf.docket_tag_id NOT IN (9,10,11)
        )
    )
ORDER BY
    d.org_code ASC,
    eu.lname ASC,
    c.filed_date ASC;"

                                                          Dim dt As New DataTable()

                                                          Using conn As New MySqlConnection(ms_connection2),
                                                            cmd As New MySqlCommand()

                                                              cmd.Connection = conn

                                                              Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                                                              Dim rabModuleClause As String = ""
                                                              AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                                                              sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                                                              cmd.CommandText = sql
                                                              cmd.CommandTimeout = 0

                                                              cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                                                              cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                                                              cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode
                                                              cmd.Parameters.Add("@TagId", MySqlDbType.Int32).Value = tagId

                                                              Using da As New MySqlDataAdapter(cmd)
                                                                  conn.Open()
                                                                  da.Fill(dt)
                                                              End Using
                                                          End Using

                                                          Return dt
                                                      End Function)

            _othersRawLoader.Start(dtFinal, "Loading Others raw data...")

        Catch ex As Exception
            MessageBox.Show("Error loading Others Raw Data: " & ex.Message,
                    "Database Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Function
    Private Sub LoadOthersRAB()
        UpdateGridRowCountLabel(dvgOtherCategories, lblOtherResults, "No of Rows: ", lblDocketCases, "Total No of Cases: ")
        ClearGrid(dvgOtherCategories)

        Try
            'VALIDATION
            If dvgOtherCategories Is Nothing Then Exit Sub
            If dtpOtherCategoriesFROM Is Nothing OrElse dtpOtherCategoriesTO Is Nothing Then
                MessageBox.Show("Date filters are not available.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim dateFrom As DateTime = dtpOtherCategoriesFROM.Value.Date
            Dim dateToExclusive As DateTime = dtpOtherCategoriesTO.Value.Date.AddDays(1)

            If dateToExclusive <= dateFrom Then
                MessageBox.Show("The TO date cannot be earlier than the FROM date. Please check the selected dates.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            If cmbDocketTag Is Nothing OrElse cmbDocketTag.SelectedValue Is Nothing OrElse Not IsNumeric(cmbDocketTag.SelectedValue) Then
                MessageBox.Show("Please select a docket tag first.",
                            "Missing Docket Tag",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim docketTagId As Integer = CInt(cmbDocketTag.SelectedValue) ' 0 = ALL

            Dim sql As String =
"SELECT
    q.RAB,
    q.TotalCases,
    q.TotalContract,
    CASE
        WHEN q.TotalCases = 0 THEN 0
        ELSE ROUND((q.TotalContract * 100.0) / q.TotalCases, 2)
    END AS `Percentage`
FROM (
    SELECT
        d.org_code AS RAB,

        COUNT(DISTINCT CASE
            WHEN (
                @DocketTagId = 0 AND EXISTS (
                    SELECT 1
                    FROM ects.docket_tags dtAnyTotal
                    WHERE dtAnyTotal.docket_id = d.docket_id
                      AND dtAnyTotal.docket_tag_id NOT IN (9,10,11)
                )
            )
            OR (
                @DocketTagId <> 0 AND EXISTS (
                    SELECT 1
                    FROM ects.docket_tags dtSelTotal
                    WHERE dtSelTotal.docket_id = d.docket_id
                      AND dtSelTotal.docket_tag_id = @DocketTagId
                      AND dtSelTotal.docket_tag_id NOT IN (9,10,11)
                )
            )
            THEN c.case_id
        END) AS TotalCases,

        COUNT(DISTINCT CASE
            WHEN (
                @DocketTagId = 0 AND EXISTS (
                    SELECT 1
                    FROM ects.docket_tags dtAny
                    WHERE dtAny.docket_id = d.docket_id
                      AND dtAny.docket_tag_id NOT IN (9,10,11)
                )
            )
            OR (
                @DocketTagId <> 0 AND EXISTS (
                    SELECT 1
                    FROM ects.docket_tags dt
                    WHERE dt.docket_id = d.docket_id
                      AND dt.docket_tag_id = @DocketTagId
                      AND dt.docket_tag_id NOT IN (9,10,11)
                )
            )
            THEN c.case_id
        END) AS TotalContract

    FROM ects.cases c
    JOIN ects.dockets d
        ON c.docket_id = d.docket_id
    WHERE
        c.case_type_code = 'CASE'
        AND c.filed_date >= @DateFrom
        AND c.filed_date < @DateToExclusive
        {RAB_MODULE_FILTER}
    GROUP BY
        d.org_code
) AS q
ORDER BY
    q.RAB;"

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand()

                cmd.Connection = conn

                Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                Dim rabModuleClause As String = ""
                AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                cmd.CommandText = sql

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@DocketTagId", MySqlDbType.Int32).Value = docketTagId

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgOtherCategories.DataSource = Nothing
                dvgOtherCategories.DataSource = dt

                If dvgOtherCategories.Columns.Contains("Percentage") Then
                    dvgOtherCategories.Columns("Percentage").HeaderText = "Percentage(%)"
                    dvgOtherCategories.Columns("Percentage").DefaultCellStyle.Format = "N2"
                End If

                dvgOtherCategories.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgOtherCategories.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                UpdateGridRowCountLabel(dvgOtherCategories, lblOtherResults, "No of Rows: ", lblDocketCases, "Total No of Cases: ")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading RAB Contract Count: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub LoadOthersArbiter()
        UpdateGridRowCountLabel(dvgOtherCategories, lblOtherResults, "No of Rows: ", lblDocketCases, "Total No of Cases: ")
        ClearGrid(dvgOtherCategories)

        Try
            'VALIDATION
            If dvgOtherCategories Is Nothing Then Exit Sub
            If dtpOtherCategoriesFROM Is Nothing OrElse dtpOtherCategoriesTO Is Nothing Then
                MessageBox.Show("Date filters are not available.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim dateFrom As DateTime = dtpOtherCategoriesFROM.Value.Date
            Dim dateToExclusive As DateTime = dtpOtherCategoriesTO.Value.Date.AddDays(1)

            If dateToExclusive <= dateFrom Then
                MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            Dim orgCode As String = ""
            If cmbOtherRAB IsNot Nothing Then
                If cmbOtherRAB.SelectedValue IsNot Nothing Then
                    orgCode = Convert.ToString(cmbOtherRAB.SelectedValue).Trim()
                Else
                    orgCode = If(cmbOtherRAB.Text, "").Trim()
                End If
            End If

            If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""
            orgCode = orgCode.Trim().ToUpperInvariant()

            If cmbDocketTag Is Nothing OrElse cmbDocketTag.SelectedValue Is Nothing OrElse String.IsNullOrWhiteSpace(cmbDocketTag.SelectedValue.ToString()) Then
                MessageBox.Show("Please select a docket tag (or ALL).",
                            "Missing Tag",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim tagId As Integer
            If Not Integer.TryParse(cmbDocketTag.SelectedValue.ToString(), tagId) Then
                MessageBox.Show("Invalid docket tag selection.",
                            "Invalid Tag",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            Dim sql As String =
"SELECT
    q.RAB,
    q.ArbiterId,
    q.Arbiter,
    q.TotalCases,
    q.TotalContract,
    CASE
        WHEN q.TotalCases = 0 THEN 0
        ELSE ROUND((q.TotalContract * 100.0) / q.TotalCases, 2)
    END AS `Percentage`
FROM (
    SELECT
        d.org_code AS RAB,
        eu.user_id AS ArbiterId,
        UPPER(CONCAT(
            eu.lname, ', ', eu.fname,
            IF(eu.mname IS NULL OR eu.mname = '', '', CONCAT(' ', eu.mname))
        )) AS Arbiter,

        COUNT(DISTINCT CASE
            WHEN (
                @TagId = 0 AND EXISTS (
                    SELECT 1
                    FROM ects.docket_tags dtAnyTotal
                    WHERE dtAnyTotal.docket_id = d.docket_id
                      AND dtAnyTotal.docket_tag_id NOT IN (9,10,11)
                )
            )
            OR (
                @TagId <> 0 AND EXISTS (
                    SELECT 1
                    FROM ects.docket_tags dtSelTotal
                    WHERE dtSelTotal.docket_id = d.docket_id
                      AND dtSelTotal.docket_tag_id = @TagId
                      AND dtSelTotal.docket_tag_id NOT IN (9,10,11)
                )
            )
            THEN c.case_id
        END) AS TotalCases,

        COUNT(DISTINCT CASE
            WHEN (
                @TagId = 0 AND EXISTS (
                    SELECT 1
                    FROM ects.docket_tags dtAny
                    WHERE dtAny.docket_id = d.docket_id
                      AND dtAny.docket_tag_id NOT IN (9,10,11)
                )
            )
            OR (
                @TagId <> 0 AND EXISTS (
                    SELECT 1
                    FROM ects.docket_tags dt2
                    WHERE dt2.docket_id = d.docket_id
                      AND dt2.docket_tag_id = @TagId
                      AND dt2.docket_tag_id NOT IN (9,10,11)
                )
            )
            THEN c.case_id
        END) AS TotalContract

    FROM ects.cases c
    JOIN ects.dockets d
        ON c.docket_id = d.docket_id

    JOIN ects_core.users eu
        ON eu.user_id = c.process_by
    JOIN ects_core.user_roles ur
        ON ur.user_id = eu.user_id

    WHERE
        c.case_type_code = 'CASE'
        AND c.process_by IS NOT NULL
        AND ur.role_code = 'LABOR_ARBITER'
        AND eu.status = 'STATUS_ACTIVE'
        AND c.filed_date >= @DateFrom
        AND c.filed_date < @DateToExclusive
        AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
        {RAB_MODULE_FILTER}

    GROUP BY
        d.org_code,
        eu.user_id, eu.lname, eu.fname, eu.mname
) AS q
ORDER BY
    q.RAB,
    q.Arbiter;"

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand()

                cmd.Connection = conn

                Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                Dim rabModuleClause As String = ""
                AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                cmd.CommandText = sql

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode
                cmd.Parameters.Add("@TagId", MySqlDbType.Int32).Value = tagId

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgOtherCategories.DataSource = Nothing
                dvgOtherCategories.DataSource = dt
                dvgOtherCategories.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgOtherCategories.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                If dvgOtherCategories.Columns.Contains("ArbiterId") Then
                    dvgOtherCategories.Columns("ArbiterId").Visible = False
                End If

                If dvgOtherCategories.Columns.Contains("Percentage") Then
                    dvgOtherCategories.Columns("Percentage").HeaderText = "Percentage(%)"
                    dvgOtherCategories.Columns("Percentage").DefaultCellStyle.Format = "N2"
                End If

                If dvgOtherCategories.Columns.Contains("TotalContract") Then
                    dvgOtherCategories.Columns("TotalContract").DefaultCellStyle.ForeColor = Color.Blue
                    dvgOtherCategories.Columns("TotalContract").DefaultCellStyle.Font = New Font(dvgOtherCategories.Font, FontStyle.Underline)
                End If

                UpdateGridRowCountLabel(dvgOtherCategories, lblOtherResults, "No of Rows: ", lblDocketCases, "Total No of Cases: ")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading arbiter counts: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub


    Private Async Sub btnOthersSearch_Click(sender As Object, e As EventArgs) Handles btnOthersSearch.Click
        Dim controllerName As String =
        If(btnOthersSearch.Name.StartsWith("btn"),
           btnOthersSearch.Name.Substring(3),
           btnOthersSearch.Name)

        Dim routeName As String = btnOthersSearch.Name
        Dim paramsValue As String = BuildOthersAuditParams(0)

        Try
            If dtpOtherCategoriesFROM.Value.Date > dtpOtherCategoriesTO.Value.Date Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "The FROM date cannot be later than the TO date."
            )

                MessageBox.Show("The FROM date cannot be later than the TO date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            If rbOthersRAB IsNot Nothing AndAlso rbOthersRAB.Checked Then
                routeName = rbOthersRAB.Name & " / " & btnOthersSearch.Name

                LoadOthersRAB()

                Dim resultCount As Integer = GetOthersResultCountForAudit()
                paramsValue = BuildOthersAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbOthersArbiter IsNot Nothing AndAlso rbOthersArbiter.Checked Then
                routeName = rbOthersArbiter.Name & " / " & btnOthersSearch.Name

                LoadOthersArbiter()

                Dim resultCount As Integer = GetOthersResultCountForAudit()
                paramsValue = BuildOthersAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbOthersRawData IsNot Nothing AndAlso rbOthersRawData.Checked Then
                routeName = rbOthersRawData.Name & " / " & btnOthersSearch.Name

                Await LoadOthersRawDataAsync()

                Dim resultCount As Integer = GetOthersResultCountForAudit()
                paramsValue = BuildOthersAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            routeName = btnOthersSearch.Name
            paramsValue = BuildOthersAuditParams(0)

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            "Please select an Others report option first."
        )

            MessageBox.Show("Please select an Others report option first.",
                        "No Selection",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information)

        Catch ex As Exception
            If String.IsNullOrWhiteSpace(routeName) Then
                routeName = btnOthersSearch.Name
            End If

            If String.IsNullOrWhiteSpace(paramsValue) Then
                paramsValue = BuildOthersAuditParams(0)
            End If

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading Others report: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function BuildOthersAuditParams(Optional resultCount As Integer = 0) As String
        Dim dateFromText As String = ""
        Dim dateToText As String = ""
        Dim rabText As String = ""
        Dim docketTagText As String = ""

        If dtpOtherCategoriesFROM IsNot Nothing Then
            dateFromText = dtpOtherCategoriesFROM.Value.ToString("yyyy-MM-dd")
        End If

        If dtpOtherCategoriesTO IsNot Nothing Then
            dateToText = dtpOtherCategoriesTO.Value.ToString("yyyy-MM-dd")
        End If

        If cmbOtherRAB IsNot Nothing Then
            rabText = If(cmbOtherRAB.Text, "").Trim()
        End If

        If cmbDocketTag IsNot Nothing Then
            docketTagText = If(cmbDocketTag.Text, "").Trim()
        End If

        Return "DateFrom=" & dateFromText &
           "; DateTo=" & dateToText &
           "; RAB=" & rabText &
           "; DocketTag=" & docketTagText &
           "; Result=" & resultCount.ToString()
    End Function

    Private Function GetOthersResultCountForAudit() As Integer
        If dvgOtherCategories Is Nothing Then Return 0

        If TypeOf dvgOtherCategories.DataSource Is DataTable Then
            Return DirectCast(dvgOtherCategories.DataSource, DataTable).Rows.Count
        End If

        If TypeOf dvgOtherCategories.DataSource Is DataView Then
            Return DirectCast(dvgOtherCategories.DataSource, DataView).Count
        End If

        Dim rowCount As Integer = 0

        For Each row As DataGridViewRow In dvgOtherCategories.Rows
            If Not row.IsNewRow Then rowCount += 1
        Next

        Return rowCount
    End Function

    Private Sub rbSBLBRABCount_CheckedChanged(sender As Object, e As EventArgs) Handles rbSBLBRABCount.CheckedChanged
        If rbOthersArbiter.Checked Then
            Label38.Visible = False
            cmbSBLBRAB.Visible = False
        Else
            Label38.Visible = True
            cmbSBLBRAB.Visible = True
        End If
    End Sub
    ' ==========================================
    ' Extracted loader: Seabased Raw Data
    ' (used when rbSeabasedRawData is checked)
    ' ==========================================
    '--------------- SEABASED RAW ROW-INCREMENTAL FIELDS ------------------------

    Private Async Function LoadSeabasedRawDataAsync() As Task
        Try
            'VALIDATION
            If dvgSeabasedLandbased Is Nothing Then Exit Function
            If dtpSBLBFROM Is Nothing OrElse dtpSBLBTO Is Nothing Then
                MessageBox.Show("Date filters are not available.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Function
            End If

            If String.IsNullOrWhiteSpace(ms_connection2) Then
                MessageBox.Show("Database connection string is missing.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Function
            End If

            If _seabasedRawLoader Is Nothing Then
                Throw New Exception("Seabased raw loader is not initialized.")
            End If

            If _seabasedRawLoader.IsLoading Then Exit Function

            _seabasedRawLoader.Reset()

            Dim dateFrom As Date = dtpSBLBFROM.Value.Date
            Dim dateTo As Date = dtpSBLBTO.Value.Date

            If dateTo < dateFrom Then
                MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
                Exit Function
            End If

            Dim dateToExclusive As Date = dateTo.AddDays(1)

            Dim orgCode As String = ""
            If cmbSBLBRAB IsNot Nothing Then
                If cmbSBLBRAB.SelectedValue IsNot Nothing Then
                    orgCode = Convert.ToString(cmbSBLBRAB.SelectedValue).Trim()
                Else
                    orgCode = If(cmbSBLBRAB.Text, "").Trim()
                End If
            End If

            If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""
            orgCode = orgCode.Trim().ToUpperInvariant()

            Dim dtFinal As DataTable = Await Task.Run(Function()
                                                          Dim sql As String =
"SELECT
    d.docket_number                         AS `Docket number`,
    c.case_id                              AS `Case ID`,
    p.party_id,
    c.case_title                           AS `Case title`,
    c.case_type_code                       AS `Case type`,
    c.employment_type_flag                 AS `Employment type`,
    CONCAT(
        p.first_name,
        IF(p.middle_name IS NULL OR p.middle_name = '', '', CONCAT(' ', p.middle_name)),
        ' ',
        p.last_name
    )                                      AS `Complainant`,
    IF(
        p2.company_name IS NULL OR p2.company_name = '',
        CONCAT(p2.last_name, ', ', p2.first_name),
        p2.company_name
    )                                      AS `Respondent`,
    d.org_code                             AS `Rab`,
    pe.deploy_nature_code                  AS `Deploy nature code`,
    c.filed_date                           AS `Filed date`,
    CONCAT(u.lname, ', ', u.fname)         AS `Labor Arbiter`,
    IFNULL(noc.nature_of_case, 'NO ACTION CAUSE') AS `Nature of case`,
    COUNT(DISTINCT p.party_id)             AS `No of workers involved`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`,
    IFNULL(dd.date_disposed, 'Pending')    AS `Date disposed`,
    p.position                             AS `Position`,
    dd.amount_awarded                      AS `Amount awarded`
FROM ects.cases c
JOIN ects.dockets d
  ON d.docket_id = c.docket_id

JOIN ects.case_parties cp
  ON cp.case_id = c.case_id
 AND cp.case_party_type LIKE 'P%'

JOIN ects.party_employments pe
  ON pe.party_id = cp.party_id
 AND pe.deploy_nature_code = 'SB'

JOIN ects.parties p
  ON p.party_id = cp.party_id

LEFT JOIN ects.case_parties cp2
  ON cp2.case_id = c.case_id
 AND cp2.case_party_type LIKE 'C%'

LEFT JOIN ects.parties p2
  ON p2.party_id = cp2.party_id

LEFT JOIN ects_core.users u
  ON u.user_id = c.process_by

LEFT JOIN (
    SELECT
        ca.case_id,
        GROUP_CONCAT(
            DISTINCT
            IF(
                pac.others_flag = 'Y',
                CONCAT(pac.action_cause_short_name, ' - ', ca.action_cause_others),
                pac.action_cause_short_name
            )
            SEPARATOR ' | '
        ) AS nature_of_case
    FROM ects.case_action_causes ca
    INNER JOIN ects.param_action_causes pac
        ON pac.action_cause_id = ca.action_cause_id
    GROUP BY ca.case_id
) noc ON noc.case_id = c.case_id

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    JOIN (
        SELECT docket_id, MIN(disposition_id) AS MinID
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x ON x.docket_id = bb.docket_id
       AND x.MinID = bb.disposition_id
) dd ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
  ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    c.case_type_code = 'CASE'
    AND c.process_by IS NOT NULL
    AND c.employment_type_flag = 'OFW'
    AND c.filed_date >= @DateFrom
    AND c.filed_date < @DateToExclusive
    AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
    {RAB_MODULE_FILTER}

GROUP BY
    c.case_id,
    d.docket_number,
    pe.deploy_nature_code

ORDER BY d.docket_number ASC;"

                                                          Dim dt As New DataTable()

                                                          Using conn As New MySqlConnection(ms_connection2),
                                                            cmd As New MySqlCommand()

                                                              cmd.Connection = conn

                                                              Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                                                              Dim rabModuleClause As String = ""
                                                              AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                                                              sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                                                              cmd.CommandText = sql
                                                              cmd.CommandTimeout = 0

                                                              cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                                                              cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                                                              cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                                                              Using da As New MySqlDataAdapter(cmd)
                                                                  conn.Open()
                                                                  da.Fill(dt)
                                                              End Using
                                                          End Using

                                                          Return dt
                                                      End Function)

            _seabasedRawLoader.Start(dtFinal, "Loading seabased raw data...")

        Catch ex As Exception
            MessageBox.Show("Error loading seabased raw data: " & ex.Message,
                    "Database Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Function

    Private Async Function LoadLandbasedRawDataAsync() As Task
        Try
            'VALIDATION
            If dvgSeabasedLandbased Is Nothing Then Exit Function
            If dtpSBLBFROM Is Nothing OrElse dtpSBLBTO Is Nothing Then
                MessageBox.Show("Date filters are not available.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Function
            End If

            If String.IsNullOrWhiteSpace(ms_connection2) Then
                MessageBox.Show("Database connection string is missing.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Function
            End If

            If _landbasedRawLoader Is Nothing Then
                Throw New Exception("Landbased raw loader is not initialized.")
            End If

            If _landbasedRawLoader.IsLoading Then Exit Function

            _landbasedRawLoader.Reset()

            Dim dateFrom As Date = dtpSBLBFROM.Value.Date
            Dim dateTo As Date = dtpSBLBTO.Value.Date

            If dateTo < dateFrom Then
                MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
                Exit Function
            End If

            Dim dateToInclusive As Date = dateTo.AddDays(1)

            Dim orgCode As String = ""
            If cmbSBLBRAB IsNot Nothing Then
                If cmbSBLBRAB.SelectedValue IsNot Nothing Then
                    orgCode = Convert.ToString(cmbSBLBRAB.SelectedValue).Trim()
                Else
                    orgCode = If(cmbSBLBRAB.Text, "").Trim()
                End If
            End If

            If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""
            orgCode = orgCode.Trim().ToUpperInvariant()

            Dim dtFinal As DataTable = Await Task.Run(Function()
                                                          Dim sql As String =
"SELECT
    d.docket_number                         AS `Docket number`,
    c.case_id                              AS `Case ID`,
    p.party_id,
    c.case_title                           AS `Case title`,
    c.case_type_code                       AS `Case type`,
    c.employment_type_flag                 AS `Employment type`,
    CONCAT(
        p.first_name,
        IF(p.middle_name IS NULL OR p.middle_name = '', '', CONCAT(' ', p.middle_name)),
        ' ',
        p.last_name
    )                                      AS `Complainant`,
    IF(
        p2.company_name IS NULL OR p2.company_name = '',
        CONCAT(p2.last_name, ', ', p2.first_name),
        p2.company_name
    )                                      AS `Respondent`,
    d.org_code                             AS `Rab`,
    pe.deploy_nature_code                  AS `Deploy nature code`,
    c.filed_date                           AS `Filed date`,
    CONCAT(u.lname, ', ', u.fname)         AS `Labor Arbiter`,
    IFNULL(noc.nature_of_case, 'NO ACTION CAUSE') AS `Nature of case`,
    COUNT(DISTINCT p.party_id)             AS `No of workers involved`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`,
    IFNULL(dd.date_disposed, 'Pending')    AS `Date disposed`,
    p.position                             AS `Position`,
    dd.amount_awarded                      AS `Amount awarded`
FROM ects.cases c
JOIN ects.dockets d
  ON d.docket_id = c.docket_id

JOIN ects.case_parties cp
  ON cp.case_id = c.case_id
 AND cp.case_party_type LIKE 'P%'

JOIN ects.party_employments pe
  ON pe.party_id = cp.party_id
 AND pe.deploy_nature_code = 'LB'

JOIN ects.parties p
  ON p.party_id = cp.party_id

LEFT JOIN ects.case_parties cp2
  ON cp2.case_id = c.case_id
 AND cp2.case_party_type LIKE 'C%'

LEFT JOIN ects.parties p2
  ON p2.party_id = cp2.party_id

LEFT JOIN ects_core.users u
  ON u.user_id = c.process_by

LEFT JOIN (
    SELECT
        ca.case_id,
        GROUP_CONCAT(
            DISTINCT
            IF(
                pac.others_flag = 'Y',
                CONCAT(pac.action_cause_short_name, ' - ', ca.action_cause_others),
                pac.action_cause_short_name
            )
            SEPARATOR ' | '
        ) AS nature_of_case
    FROM ects.case_action_causes ca
    INNER JOIN ects.param_action_causes pac
        ON pac.action_cause_id = ca.action_cause_id
    GROUP BY ca.case_id
) noc ON noc.case_id = c.case_id

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    JOIN (
        SELECT docket_id, MIN(disposition_id) AS MinID
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x ON x.docket_id = bb.docket_id
       AND x.MinID = bb.disposition_id
) dd ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
  ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    c.case_type_code = 'CASE'
    AND c.process_by IS NOT NULL
    AND c.employment_type_flag = 'OFW'
    AND c.filed_date >= @DateFrom
    AND c.filed_date < @DateToInclusive
    AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
    {RAB_MODULE_FILTER}

GROUP BY
    c.case_id,
    d.docket_number,
    pe.deploy_nature_code

ORDER BY d.docket_number ASC;"

                                                          Dim dt As New DataTable()

                                                          Using conn As New MySqlConnection(ms_connection2),
                                                            cmd As New MySqlCommand()

                                                              cmd.Connection = conn

                                                              Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                                                              Dim rabModuleClause As String = ""
                                                              AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                                                              sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                                                              cmd.CommandText = sql
                                                              cmd.CommandTimeout = 0

                                                              cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                                                              cmd.Parameters.Add("@DateToInclusive", MySqlDbType.DateTime).Value = dateToInclusive
                                                              cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                                                              Using da As New MySqlDataAdapter(cmd)
                                                                  conn.Open()
                                                                  da.Fill(dt)
                                                              End Using
                                                          End Using

                                                          Return dt
                                                      End Function)

            _landbasedRawLoader.Start(dtFinal, "Loading landbased raw data...")

        Catch ex As Exception
            MessageBox.Show("Error loading land cases: " & ex.Message,
                    "Database Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Function

    ' ==========================================
    ' Extracted loader: Sea/Land Count by RAB
    ' (used when rbSBLBRABCount is checked)
    ' ==========================================
    Private Sub LoadSBLBRABCount()
        UpdateGridRowCountLabel(dvgSeabasedLandbased, lblSBLBResults, "No of Rows: ", lblSBLBCases, "Total No of Cases: ")
        ClearGrid(dvgSeabasedLandbased)

        'VALIDATION
        If dvgSeabasedLandbased Is Nothing Then Exit Sub
        If dtpSBLBFROM Is Nothing OrElse dtpSBLBTO Is Nothing Then
            MessageBox.Show("Date filters are not available.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' --- Read FROM/TO dates from DateTimePickers ---
        Dim dateFrom As Date = dtpSBLBFROM.Value.Date
        Dim dateTo As Date = dtpSBLBTO.Value.Date

        ' --- Validate date range ---
        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' Include the whole TO day (handles filed_date with time)
        Dim dateToInclusive As Date = dateTo.AddDays(1)

        Dim sql As String =
"SELECT
    d.org_code AS `RAB`,
    SUM(CASE WHEN pe.deploy_nature_code = 'SB' THEN 1 ELSE 0 END) AS `Seabased`,
    SUM(CASE WHEN pe.deploy_nature_code = 'LB' THEN 1 ELSE 0 END) AS `Landbased`,
    COUNT(DISTINCT c.case_id) AS `Total`
FROM ects.cases c
JOIN ects.dockets d
  ON d.docket_id = c.docket_id

JOIN ects.case_parties cp
  ON cp.case_id = c.case_id
 AND cp.case_party_type LIKE 'P%'

JOIN ects.party_employments pe
  ON pe.party_id = cp.party_id
 AND pe.deploy_nature_code IN ('SB','LB')

WHERE
    c.case_type_code = 'CASE'
    AND c.process_by IS NOT NULL
    AND c.employment_type_flag = 'OFW'
    AND c.filed_date >= @DateFrom
    AND c.filed_date < @DateToInclusive
    {RAB_MODULE_FILTER}

GROUP BY
    d.org_code
ORDER BY
    d.org_code ASC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand()

                cmd.Connection = conn

                Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                Dim rabModuleClause As String = ""
                AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                cmd.CommandText = sql

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToInclusive", MySqlDbType.DateTime).Value = dateToInclusive

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgSeabasedLandbased.DataSource = Nothing
                dvgSeabasedLandbased.DataSource = dt
                dvgSeabasedLandbased.Tag = "COUNT"

                RemoveHandler dvgSeabasedLandbased.CellClick, AddressOf dvgSBLB_CellClick_Main
                AddHandler dvgSeabasedLandbased.CellClick, AddressOf dvgSBLB_CellClick_Main

                dvgSeabasedLandbased.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgSeabasedLandbased.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                UpdateGridRowCountLabel(dvgSeabasedLandbased, lblSBLBResults, "No of Rows: ", lblSBLBCases, "Total No of Cases: ")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading sea/land count: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    ' ==========================================
    ' Extracted loader: Sea/Land Disposition Count by Arbiter (per RAB)
    ' (used when rbSBLBDispositionCount is checked)
    ' ==========================================
    Private Sub LoadSBLBArbiterCount()
        UpdateGridRowCountLabel(dvgSeabasedLandbased, lblSBLBResults, "No of Rows: ", lblSBLBCases, "Total No of Cases: ")
        ClearGrid(dvgSeabasedLandbased)

        'VALIDATION
        If dvgSeabasedLandbased Is Nothing Then Exit Sub
        If dtpSBLBFROM Is Nothing OrElse dtpSBLBTO Is Nothing Then
            MessageBox.Show("Date filters are not available.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' --- Read FROM/TO dates from DateTimePickers ---
        Dim dateFrom As Date = dtpSBLBFROM.Value.Date
        Dim dateTo As Date = dtpSBLBTO.Value.Date

        ' --- Validate date range ---
        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' Make TO inclusive (covers filed_date with time)
        Dim dateToInclusive As Date = dateTo.AddDays(1)

        ' Optional org filter: "ALL" => blank direct filter
        Dim orgCode As String = ""
        If cmbSBLBRAB IsNot Nothing Then
            If cmbSBLBRAB.SelectedValue IsNot Nothing Then
                orgCode = Convert.ToString(cmbSBLBRAB.SelectedValue).Trim()
            Else
                orgCode = If(cmbSBLBRAB.Text, "").Trim()
            End If
        End If

        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""
        orgCode = orgCode.Trim().ToUpperInvariant()

        Dim sql As String =
"SELECT
    d.org_code AS `RAB`,
    u.user_id  AS `ArbiterId`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IFNULL(u.mname,''))) AS `Arbiter`,
    COUNT(DISTINCT CASE WHEN pe.deploy_nature_code = 'SB' THEN c.case_id END) AS `ASeabased`,
    COUNT(DISTINCT CASE WHEN pe.deploy_nature_code = 'LB' THEN c.case_id END) AS `ALandbased`,
    COUNT(DISTINCT c.case_id) AS `Total`
FROM ects.cases c
JOIN ects.dockets d
  ON d.docket_id = c.docket_id

JOIN ects_core.users u
  ON u.user_id = c.process_by

JOIN ects.case_parties cp
  ON cp.case_id = c.case_id
 AND cp.case_party_type LIKE 'P%'

JOIN ects.party_employments pe
  ON pe.party_id = cp.party_id
 AND pe.deploy_nature_code IN ('SB','LB')

WHERE
    c.case_type_code = 'CASE'
    AND c.process_by IS NOT NULL
    AND c.employment_type_flag = 'OFW'
    AND c.filed_date >= @DateFrom
    AND c.filed_date < @DateToInclusive
    AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
    {RAB_MODULE_FILTER}

GROUP BY
    d.org_code,
    u.user_id, u.lname, u.fname, u.mname
ORDER BY
    d.org_code ASC,
    `Total` DESC,
    `Arbiter` ASC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand()

                cmd.Connection = conn

                Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                Dim rabModuleClause As String = ""
                AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                cmd.CommandText = sql

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToInclusive", MySqlDbType.DateTime).Value = dateToInclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgSeabasedLandbased.DataSource = Nothing
                dvgSeabasedLandbased.DataSource = dt

                dvgSeabasedLandbased.Tag = "DISPOSITION"
                RemoveHandler dvgSeabasedLandbased.CellClick, AddressOf dvgSBLB_CellClick_Main
                AddHandler dvgSeabasedLandbased.CellClick, AddressOf dvgSBLB_CellClick_Main

                dvgSeabasedLandbased.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgSeabasedLandbased.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                MakeSeaLandDispositionColumnsClickable()

                If dvgSeabasedLandbased.Columns.Contains("ArbiterId") Then
                    dvgSeabasedLandbased.Columns("ArbiterId").Visible = False
                End If

                UpdateGridRowCountLabel(dvgSeabasedLandbased, lblSBLBResults, "No of Rows: ", lblSBLBCases, "Total No of Cases: ")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading sea/land disposition count: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub
    Private Async Sub btnSBLBSearch_Click(sender As Object, e As EventArgs) Handles btnSBLBSearch.Click
        Dim controllerName As String =
        If(btnSBLBSearch.Name.StartsWith("btn"),
           btnSBLBSearch.Name.Substring(3),
           btnSBLBSearch.Name)

        Dim routeName As String = btnSBLBSearch.Name
        Dim paramsValue As String = BuildSBLBAuditParams(0)

        Try
            If dtpSBLBFROM.Value.Date > dtpSBLBTO.Value.Date Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "The FROM date cannot be later than the TO date."
            )

                MessageBox.Show("The FROM date cannot be later than the TO date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            If rbSeabasedRawData IsNot Nothing AndAlso rbSeabasedRawData.Checked Then
                routeName = rbSeabasedRawData.Name & " / " & btnSBLBSearch.Name

                Await LoadSeabasedRawDataAsync()

                Dim resultCount As Integer = GetSBLBResultCountForAudit()
                paramsValue = BuildSBLBAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbLandbasedRawData IsNot Nothing AndAlso rbLandbasedRawData.Checked Then
                routeName = rbLandbasedRawData.Name & " / " & btnSBLBSearch.Name

                Await LoadLandbasedRawDataAsync()

                Dim resultCount As Integer = GetSBLBResultCountForAudit()
                paramsValue = BuildSBLBAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbSBLBRABCount IsNot Nothing AndAlso rbSBLBRABCount.Checked Then
                routeName = rbSBLBRABCount.Name & " / " & btnSBLBSearch.Name

                LoadSBLBRABCount()

                Dim resultCount As Integer = GetSBLBResultCountForAudit()
                paramsValue = BuildSBLBAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbSBLBArbiterCount IsNot Nothing AndAlso rbSBLBArbiterCount.Checked Then
                routeName = rbSBLBArbiterCount.Name & " / " & btnSBLBSearch.Name

                LoadSBLBArbiterCount()

                Dim resultCount As Integer = GetSBLBResultCountForAudit()
                paramsValue = BuildSBLBAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            routeName = btnSBLBSearch.Name
            paramsValue = BuildSBLBAuditParams(0)

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            "Please select an option first."
        )

            MessageBox.Show("Please select an option first.",
                        "No Selection",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information)

        Catch ex As Exception
            If String.IsNullOrWhiteSpace(routeName) Then
                routeName = btnSBLBSearch.Name
            End If

            If String.IsNullOrWhiteSpace(paramsValue) Then
                paramsValue = BuildSBLBAuditParams(0)
            End If

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading SBLB report: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function BuildSBLBAuditParams(Optional resultCount As Integer = 0) As String
        Dim dateFromText As String = ""
        Dim dateToText As String = ""
        Dim rabText As String = ""

        If dtpSBLBFROM IsNot Nothing Then
            dateFromText = dtpSBLBFROM.Value.ToString("yyyy-MM-dd")
        End If

        If dtpSBLBTO IsNot Nothing Then
            dateToText = dtpSBLBTO.Value.ToString("yyyy-MM-dd")
        End If

        If cmbSBLBRAB IsNot Nothing Then
            rabText = If(cmbSBLBRAB.Text, "").Trim()
        End If

        Return "DateFrom=" & dateFromText &
           "; DateTo=" & dateToText &
           "; RAB=" & rabText &
           "; Result=" & resultCount.ToString()
    End Function

    Private Function GetSBLBResultCountForAudit() As Integer
        If dvgSeabasedLandbased Is Nothing Then Return 0

        If TypeOf dvgSeabasedLandbased.DataSource Is DataTable Then
            Return DirectCast(dvgSeabasedLandbased.DataSource, DataTable).Rows.Count
        End If

        If TypeOf dvgSeabasedLandbased.DataSource Is DataView Then
            Return DirectCast(dvgSeabasedLandbased.DataSource, DataView).Count
        End If

        Dim rowCount As Integer = 0

        For Each row As DataGridViewRow In dvgSeabasedLandbased.Rows
            If Not row.IsNewRow Then rowCount += 1
        Next

        Return rowCount
    End Function

    Private Sub rbRABCount_CheckedChanged(sender As Object, e As EventArgs) Handles rbSBLBRABCount.CheckedChanged
        If rbSBLBRABCount.Checked Then
            Label56.Visible = False
            cmbLocalOFWRAB.Visible = False
        Else
            Label56.Visible = True
            cmbLocalOFWRAB.Visible = True
        End If
    End Sub
    ' ==========================================
    ' Extracted loader: Local Raw Data
    ' (used when rbLocalRawData is checked)
    ' ==========================================
    Private Async Function LoadLocalRawDataAsync() As Task
        Try
            If dvgLocalOFW Is Nothing Then Exit Function
            If dtpLocalOFWFROM Is Nothing OrElse dtpLocalOFWTO Is Nothing Then
                MessageBox.Show("Date filters are not available.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Function
            End If

            If String.IsNullOrWhiteSpace(ms_connection2) Then
                MessageBox.Show("Database connection string is missing.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Function
            End If

            If _localRawLoader Is Nothing Then
                Throw New Exception("Local raw loader is not initialized.")
            End If

            If _localRawLoader.IsLoading Then Exit Function

            _localRawLoader.Reset()

            Dim dateFrom As Date = dtpLocalOFWFROM.Value.Date
            Dim dateTo As Date = dtpLocalOFWTO.Value.Date

            If dateTo < dateFrom Then
                MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
                Exit Function
            End If

            Dim dateToExclusive As Date = dateTo.AddDays(1)

            Dim orgCode As String = ""
            If cmbLocalOFWRAB IsNot Nothing Then
                If cmbLocalOFWRAB.SelectedValue IsNot Nothing Then
                    orgCode = Convert.ToString(cmbLocalOFWRAB.SelectedValue).Trim()
                Else
                    orgCode = If(cmbLocalOFWRAB.Text, "").Trim()
                End If
            End If

            If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""
            orgCode = orgCode.Trim().ToUpperInvariant()

            Dim dtFinal As DataTable = Await Task.Run(Function()
                                                          Dim sql As String =
"SELECT
    d.docket_number                         AS `Docket number`,
    c.case_id                              AS `Case ID`,
    p.party_id,
    c.case_title                           AS `Case title`,
    c.case_type_code                       AS `Case type`,
    c.employment_type_flag                 AS `Employment type`,
    CONCAT(
        p.first_name,
        IF(p.middle_name IS NULL OR p.middle_name = '', '', CONCAT(' ', p.middle_name)),
        ' ',
        p.last_name
    )                                      AS `Complainant`,
    IF(
        p2.company_name IS NULL OR p2.company_name = '',
        CONCAT(p2.last_name, ', ', p2.first_name),
        p2.company_name
    )                                      AS `Respondent`,
    d.org_code                             AS `Rab`,
    pe.deploy_nature_code                  AS `Deploy nature code`,
    c.filed_date                           AS `Filed date`,
    CONCAT(u.lname, ', ', u.fname)         AS `Labor Arbiter`,
    IFNULL(noc.nature_of_case, 'NO ACTION CAUSE') AS `Nature of case`,
    COUNT(DISTINCT p.party_id)             AS `No of workers involved`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`,
    IFNULL(dd.date_disposed, 'Pending')    AS `Date disposed`,
    p.position                             AS `Position`,
    dd.amount_awarded                      AS `Amount awarded`
FROM ects.cases c
JOIN ects.dockets d
  ON d.docket_id = c.docket_id

JOIN ects.case_parties cp
  ON cp.case_id = c.case_id
 AND cp.case_party_type LIKE 'P%'

JOIN ects.party_employments pe
  ON pe.party_id = cp.party_id
 AND pe.deploy_nature_code = 'LO'

JOIN ects.parties p
  ON p.party_id = cp.party_id

LEFT JOIN ects.case_parties cp2
  ON cp2.case_id = c.case_id
 AND cp2.case_party_type LIKE 'C%'

LEFT JOIN ects.parties p2
  ON p2.party_id = cp2.party_id

LEFT JOIN ects_core.users u
  ON u.user_id = c.process_by

LEFT JOIN (
    SELECT
        ca.case_id,
        GROUP_CONCAT(
            DISTINCT
            IF(
                pac.others_flag = 'Y',
                CONCAT(pac.action_cause_short_name, ' - ', ca.action_cause_others),
                pac.action_cause_short_name
            )
            SEPARATOR ' | '
        ) AS nature_of_case
    FROM ects.case_action_causes ca
    INNER JOIN ects.param_action_causes pac
        ON pac.action_cause_id = ca.action_cause_id
    GROUP BY ca.case_id
) noc ON noc.case_id = c.case_id

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    JOIN (
        SELECT docket_id, MIN(disposition_id) AS MinID
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x ON x.docket_id = bb.docket_id
       AND x.MinID = bb.disposition_id
) dd ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
  ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    c.filed_date >= @DateFrom
    AND c.filed_date < @DateToExclusive
    AND c.employment_type_flag = 'LO'
    AND c.case_type_code = 'CASE'
    AND c.process_by IS NOT NULL
    AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
    {RAB_MODULE_FILTER}

GROUP BY
    c.case_id,
    d.docket_number,
    pe.deploy_nature_code

ORDER BY d.docket_number ASC;"

                                                          Dim dt As New DataTable()

                                                          Using conn As New MySqlConnection(ms_connection2),
                                                            cmd As New MySqlCommand()

                                                              cmd.Connection = conn

                                                              Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                                                              Dim rabModuleClause As String = ""
                                                              AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                                                              sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                                                              cmd.CommandText = sql
                                                              cmd.CommandTimeout = 0

                                                              cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                                                              cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                                                              cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                                                              Using da As New MySqlDataAdapter(cmd)
                                                                  conn.Open()
                                                                  da.Fill(dt)
                                                              End Using
                                                          End Using

                                                          Return dt
                                                      End Function)

            _localRawLoader.Start(dtFinal, "Loading Local raw data...")

        Catch ex As Exception
            MessageBox.Show("Error loading Local raw data: " & ex.Message,
                    "Database Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Function

    ' ==========================================
    ' Extracted loader: OFW Raw Data (SB/LB)
    ' (used when rbOFWRawData is checked)
    ' ==========================================
    Private Async Function LoadOFWRawDataAsync() As Task
        Try
            If dvgLocalOFW Is Nothing Then Exit Function
            If dtpLocalOFWFROM Is Nothing OrElse dtpLocalOFWTO Is Nothing Then
                MessageBox.Show("Date filters are not available.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Function
            End If

            If String.IsNullOrWhiteSpace(ms_connection2) Then
                MessageBox.Show("Database connection string is missing.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Function
            End If

            If _ofwRawLoader Is Nothing Then
                Throw New Exception("OFW raw loader is not initialized.")
            End If

            If _ofwRawLoader.IsLoading Then Exit Function

            _ofwRawLoader.Reset()

            Dim dateFrom As Date = dtpLocalOFWFROM.Value.Date
            Dim dateTo As Date = dtpLocalOFWTO.Value.Date

            If dateTo < dateFrom Then
                MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
                Exit Function
            End If

            Dim dateToExclusive As Date = dateTo.AddDays(1)

            Dim orgCode As String = ""
            If cmbLocalOFWRAB IsNot Nothing Then
                If cmbLocalOFWRAB.SelectedValue IsNot Nothing Then
                    orgCode = Convert.ToString(cmbLocalOFWRAB.SelectedValue).Trim()
                Else
                    orgCode = If(cmbLocalOFWRAB.Text, "").Trim()
                End If
            End If

            If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""
            orgCode = orgCode.Trim().ToUpperInvariant()

            Dim dtFinal As DataTable = Await Task.Run(Function()
                                                          Dim sql As String =
"SELECT
    d.docket_number                         AS `Docket number`,
    c.case_id                              AS `Case ID`,
    p.party_id,
    c.case_title                           AS `Case title`,
    c.case_type_code                       AS `Case type`,
    c.employment_type_flag                 AS `Employment type`,
    CONCAT(
        p.first_name,
        IF(p.middle_name IS NULL OR p.middle_name = '', '', CONCAT(' ', p.middle_name)),
        ' ',
        p.last_name
    )                                      AS `Complainant`,
    IF(
        p2.company_name IS NULL OR p2.company_name = '',
        CONCAT(p2.last_name, ', ', p2.first_name),
        p2.company_name
    )                                      AS `Respondent`,
    d.org_code                             AS `Rab`,
    pe.deploy_nature_code                  AS `Deploy nature code`,
    c.filed_date                           AS `Filed date`,
    CONCAT(u.lname, ', ', u.fname)         AS `Labor Arbiter`,
    IFNULL(noc.nature_of_case, 'NO ACTION CAUSE') AS `Nature of case`,
    COUNT(DISTINCT p.party_id)             AS `No of workers involved`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`,
    IFNULL(dd.date_disposed, 'Pending')    AS `Date disposed`,
    p.position                             AS `Position`,
    dd.amount_awarded                      AS `Amount awarded`
FROM ects.cases c
JOIN ects.dockets d
  ON d.docket_id = c.docket_id

JOIN ects.case_parties cp
  ON cp.case_id = c.case_id
 AND cp.case_party_type LIKE 'P%'

JOIN ects.party_employments pe
  ON pe.party_id = cp.party_id
 AND pe.deploy_nature_code IN ('SB','LB')

JOIN ects.parties p
  ON p.party_id = cp.party_id

LEFT JOIN ects.case_parties cp2
  ON cp2.case_id = c.case_id
 AND cp2.case_party_type LIKE 'C%'

LEFT JOIN ects.parties p2
  ON p2.party_id = cp2.party_id

LEFT JOIN ects_core.users u
  ON u.user_id = c.process_by

LEFT JOIN (
    SELECT
        ca.case_id,
        GROUP_CONCAT(
            DISTINCT
            IF(
                pac.others_flag = 'Y',
                CONCAT(pac.action_cause_short_name, ' - ', ca.action_cause_others),
                pac.action_cause_short_name
            )
            SEPARATOR ' | '
        ) AS nature_of_case
    FROM ects.case_action_causes ca
    INNER JOIN ects.param_action_causes pac
        ON pac.action_cause_id = ca.action_cause_id
    GROUP BY ca.case_id
) noc ON noc.case_id = c.case_id

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    JOIN (
        SELECT docket_id, MIN(disposition_id) AS MinID
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x ON x.docket_id = bb.docket_id
       AND x.MinID = bb.disposition_id
) dd ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
  ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    c.filed_date >= @DateFrom
    AND c.filed_date < @DateToExclusive
    AND c.employment_type_flag = 'OFW'
    AND c.case_type_code = 'CASE'
    AND c.process_by IS NOT NULL
    AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
    {RAB_MODULE_FILTER}

GROUP BY
    c.case_id,
    d.docket_number,
    pe.deploy_nature_code

ORDER BY d.docket_number ASC;"

                                                          Dim dt As New DataTable()

                                                          Using conn As New MySqlConnection(ms_connection2),
                                                            cmd As New MySqlCommand()

                                                              cmd.Connection = conn

                                                              Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                                                              Dim rabModuleClause As String = ""
                                                              AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                                                              sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                                                              cmd.CommandText = sql
                                                              cmd.CommandTimeout = 0

                                                              cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                                                              cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                                                              cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                                                              Using da As New MySqlDataAdapter(cmd)
                                                                  conn.Open()
                                                                  da.Fill(dt)
                                                              End Using
                                                          End Using

                                                          Return dt
                                                      End Function)

            _ofwRawLoader.Start(dtFinal, "Loading OFW raw data...")

        Catch ex As Exception
            MessageBox.Show("Error loading OFW raw data: " & ex.Message,
                    "Database Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Function


    ' ==========================================
    ' Extracted loader: RAB Local vs OFW Count
    ' (used when rbRABCount is checked)
    ' ==========================================
    Private Sub LoadRABLocalOFWCount()
        ' Clear old data
        UpdateGridRowCountLabel(dvgLocalOFW, lblLocalOFWResults, "No of Rows: ")
        ClearGrid(dvgLocalOFW)

        'VALIDATION
        If dvgLocalOFW Is Nothing Then Exit Sub
        If dtpLocalOFWFROM Is Nothing OrElse dtpLocalOFWTO Is Nothing Then
            MessageBox.Show("Date filters are not available.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' --- Read FROM/TO dates from DateTimePickers ---
        Dim dateFrom As Date = dtpLocalOFWFROM.Value.Date
        Dim dateTo As Date = dtpLocalOFWTO.Value.Date

        ' --- Validate range ---
        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' [DateFrom, DateToExclusive)
        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' Optional RAB filter ("ALL" = blank direct filter)
        Dim orgCode As String = ""
        If cmbLocalOFWRAB IsNot Nothing Then
            If cmbLocalOFWRAB.SelectedValue IsNot Nothing Then
                orgCode = Convert.ToString(cmbLocalOFWRAB.SelectedValue).Trim()
            Else
                orgCode = If(cmbLocalOFWRAB.Text, "").Trim()
            End If
        End If

        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""
        orgCode = orgCode.Trim().ToUpperInvariant()

        Dim sql As String =
"SELECT
    d.org_code AS `RAB`,
    SUM(CASE WHEN c.employment_type_flag = 'OFW' THEN 1 ELSE 0 END) AS `OFW`,
    SUM(CASE WHEN c.employment_type_flag = 'LO'  THEN 1 ELSE 0 END) AS `LOCAL`,
    COUNT(*) AS `TOTAL`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id
WHERE
    c.filed_date >= @DateFrom
    AND c.filed_date < @DateToExclusive
    AND c.employment_type_flag IN ('OFW','LO')
    AND c.process_by IS NOT NULL
    AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
    {RAB_MODULE_FILTER}
GROUP BY
    d.org_code
ORDER BY
    d.org_code ASC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand()

                cmd.Connection = conn

                Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                Dim rabModuleClause As String = ""
                AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                cmd.CommandText = sql

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgLocalOFW.DataSource = Nothing
                dvgLocalOFW.DataSource = dt
                dvgLocalOFW.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgLocalOFW.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                MakeColumnsClickable(dvgLocalOFW, "OFW", "LOCAL")
                UpdateGridRowCountLabel(dvgLocalOFW, lblLocalOFWResults, "No of Rows: ")

            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading RAB Local/OFW count: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    ' ==========================================
    ' Extracted loader: Arbiter Local vs OFW Count (per RAB)
    ' (used when rbArbiterCount is checked)
    ' ==========================================
    Private Sub LoadArbiterLocalOFWCount()
        UpdateGridRowCountLabel(dvgLocalOFW, lblLocalOFWResults, "No of Rows: ")
        ClearGrid(dvgLocalOFW)

        'VALIDATION
        If dvgLocalOFW Is Nothing Then Exit Sub
        If dtpLocalOFWFROM Is Nothing OrElse dtpLocalOFWTO Is Nothing Then
            MessageBox.Show("Date filters are not available.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' --- Read FROM/TO dates from DateTimePickers ---
        Dim dateFrom As Date = dtpLocalOFWFROM.Value.Date
        Dim dateTo As Date = dtpLocalOFWTO.Value.Date

        ' --- Validate range ---
        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' [DateFrom, DateToExclusive)
        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' Optional RAB filter ("ALL" = blank direct filter)
        Dim orgCode As String = ""
        If cmbLocalOFWRAB IsNot Nothing Then
            If cmbLocalOFWRAB.SelectedValue IsNot Nothing Then
                orgCode = Convert.ToString(cmbLocalOFWRAB.SelectedValue).Trim()
            Else
                orgCode = If(cmbLocalOFWRAB.Text, "").Trim()
            End If
        End If

        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""
        orgCode = orgCode.Trim().ToUpperInvariant()

        Dim sql As String =
"SELECT
    d.org_code AS `RAB`,
    u.user_id AS `ArbiterId`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IF(u.mname IS NULL OR u.mname = '', '', u.mname))) AS `Arbiter`,
    SUM(CASE WHEN c.employment_type_flag = 'OFW' THEN 1 ELSE 0 END) AS `AOFW`,
    SUM(CASE WHEN c.employment_type_flag = 'LO' THEN 1 ELSE 0 END) AS `ALOCAL`,
    COUNT(*) AS `TOTAL`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id
JOIN ects_core.users u
    ON u.user_id = c.process_by
WHERE
    c.filed_date >= @DateFrom
    AND c.filed_date < @DateToExclusive
    AND c.employment_type_flag IN ('OFW','LO')
    AND c.process_by IS NOT NULL
    AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
    {RAB_MODULE_FILTER}
GROUP BY
    d.org_code,
    u.user_id, u.lname, u.fname, u.mname
ORDER BY
    d.org_code ASC,
    `TOTAL` DESC,
    `Arbiter` ASC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand()

                cmd.Connection = conn

                Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                Dim rabModuleClause As String = ""
                AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                cmd.CommandText = sql

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgLocalOFW.DataSource = Nothing
                dvgLocalOFW.DataSource = dt
                dvgLocalOFW.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgLocalOFW.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                If dvgLocalOFW.Columns.Contains("ArbiterId") Then
                    dvgLocalOFW.Columns("ArbiterId").Visible = False
                End If

                If dvgLocalOFW.Columns.Contains("AOFW") Then
                    dvgLocalOFW.Columns("AOFW").DefaultCellStyle.ForeColor = Color.Blue
                End If
                If dvgLocalOFW.Columns.Contains("ALOCAL") Then
                    dvgLocalOFW.Columns("ALOCAL").DefaultCellStyle.ForeColor = Color.Blue
                End If

                dvgLocalOFW.Cursor = Cursors.Hand

                RemoveHandler dvgLocalOFW.CellClick, AddressOf dvgLocalOFW_EmpCount_CellClick
                AddHandler dvgLocalOFW.CellClick, AddressOf dvgLocalOFW_EmpCount_CellClick

                UpdateGridRowCountLabel(dvgLocalOFW, lblLocalOFWResults, "No of Rows: ")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading Arbiter Local/OFW count: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub
    Private Async Sub btnLocalOFWSearch_Click(sender As Object, e As EventArgs) Handles btnLocalOFWSearch.Click
        Dim controllerName As String =
        If(btnLocalOFWSearch.Name.StartsWith("btn"),
           btnLocalOFWSearch.Name.Substring(3),
           btnLocalOFWSearch.Name)

        Dim routeName As String = btnLocalOFWSearch.Name
        Dim paramsValue As String = BuildLocalOFWAuditParams(0)

        Try
            If dtpLocalOFWFROM.Value.Date > dtpLocalOFWTO.Value.Date Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "The FROM date cannot be later than the TO date."
            )

                MessageBox.Show("The FROM date cannot be later than the TO date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            If rbLocalRawData IsNot Nothing AndAlso rbLocalRawData.Checked Then
                routeName = rbLocalRawData.Name & " / " & btnLocalOFWSearch.Name

                Await LoadLocalRawDataAsync()

                Dim resultCount As Integer = GetLocalOFWResultCountForAudit()
                paramsValue = BuildLocalOFWAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbOFWRawData IsNot Nothing AndAlso rbOFWRawData.Checked Then
                routeName = rbOFWRawData.Name & " / " & btnLocalOFWSearch.Name

                Await LoadOFWRawDataAsync()

                Dim resultCount As Integer = GetLocalOFWResultCountForAudit()
                paramsValue = BuildLocalOFWAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbRABCount IsNot Nothing AndAlso rbRABCount.Checked Then
                routeName = rbRABCount.Name & " / " & btnLocalOFWSearch.Name

                LoadRABLocalOFWCount()

                Dim resultCount As Integer = GetLocalOFWResultCountForAudit()
                paramsValue = BuildLocalOFWAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbArbiterCount IsNot Nothing AndAlso rbArbiterCount.Checked Then
                routeName = rbArbiterCount.Name & " / " & btnLocalOFWSearch.Name

                LoadArbiterLocalOFWCount()

                Dim resultCount As Integer = GetLocalOFWResultCountForAudit()
                paramsValue = BuildLocalOFWAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            routeName = btnLocalOFWSearch.Name
            paramsValue = BuildLocalOFWAuditParams(0)

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            "Please select an option first."
        )

            MessageBox.Show("Please select an option first.",
                        "No Selection",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information)

        Catch ex As Exception
            If String.IsNullOrWhiteSpace(routeName) Then
                routeName = btnLocalOFWSearch.Name
            End If

            If String.IsNullOrWhiteSpace(paramsValue) Then
                paramsValue = BuildLocalOFWAuditParams(0)
            End If

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading Local/OFW report: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function BuildLocalOFWAuditParams(Optional resultCount As Integer = 0) As String
        Dim dateFromText As String = ""
        Dim dateToText As String = ""
        Dim rabText As String = ""

        If dtpLocalOFWFROM IsNot Nothing Then
            dateFromText = dtpLocalOFWFROM.Value.ToString("yyyy-MM-dd")
        End If

        If dtpLocalOFWTO IsNot Nothing Then
            dateToText = dtpLocalOFWTO.Value.ToString("yyyy-MM-dd")
        End If

        If cmbLocalOFWRAB IsNot Nothing Then
            rabText = If(cmbLocalOFWRAB.Text, "").Trim()
        End If

        Return "DateFrom=" & dateFromText &
           "; DateTo=" & dateToText &
           "; RAB=" & rabText &
           "; Result=" & resultCount.ToString()
    End Function

    Private Function GetLocalOFWResultCountForAudit() As Integer
        If dvgLocalOFW Is Nothing Then Return 0

        If TypeOf dvgLocalOFW.DataSource Is DataTable Then
            Return DirectCast(dvgLocalOFW.DataSource, DataTable).Rows.Count
        End If

        If TypeOf dvgLocalOFW.DataSource Is DataView Then
            Return DirectCast(dvgLocalOFW.DataSource, DataView).Count
        End If

        Dim rowCount As Integer = 0

        For Each row As DataGridViewRow In dvgLocalOFW.Rows
            If Not row.IsNewRow Then rowCount += 1
        Next

        Return rowCount
    End Function

    ' ==========================================
    ' Extracted loader: SPM Raw Data
    ' (used when rbSPMRawData is checked)
    ' ==========================================
    Private Async Function LoadSPMRawDataAsync() As Task
        Try
            If dvgSalaryPaymentMethod Is Nothing Then Exit Function
            If dtpSPMFROM Is Nothing OrElse dtpSPMTO Is Nothing Then
                MessageBox.Show("Date filters are not available.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Function
            End If

            If String.IsNullOrWhiteSpace(ms_connection2) Then
                MessageBox.Show("Database connection string is missing.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                Exit Function
            End If

            If _spmRawLoader Is Nothing Then
                Throw New Exception("SPM raw loader is not initialized.")
            End If

            If _spmRawLoader.IsLoading Then Exit Function

            _spmRawLoader.Reset()

            Dim dateFrom As Date = dtpSPMFROM.Value.Date
            Dim dateTo As Date = dtpSPMTO.Value.Date

            If dateTo < dateFrom Then
                MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
                Exit Function
            End If

            Dim dateToExclusive As Date = dateTo.AddDays(1)

            Dim salaryPayment As String = ""
            If cmbSPMSalaryMode IsNot Nothing Then
                If cmbSPMSalaryMode.SelectedValue IsNot Nothing Then
                    salaryPayment = Convert.ToString(cmbSPMSalaryMode.SelectedValue).Trim()
                Else
                    salaryPayment = If(cmbSPMSalaryMode.Text, "").Trim()
                End If
            End If
            If salaryPayment.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then salaryPayment = ""

            Dim rab As String = ""
            If cmbSPMRAB IsNot Nothing Then
                If cmbSPMRAB.SelectedValue IsNot Nothing Then
                    rab = Convert.ToString(cmbSPMRAB.SelectedValue).Trim()
                Else
                    rab = If(cmbSPMRAB.Text, "").Trim()
                End If
            End If
            If rab.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then rab = ""
            rab = rab.Trim().ToUpperInvariant()

            Dim dtFinal As DataTable = Await Task.Run(Function()
                                                          Dim sql As String =
"SELECT
    DISTINCT
    d.docket_number AS `Docket_number`,
    c.case_type_code AS `Case type`,
    c.case_title AS `Case title`,
    d.org_code AS `Rab`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Date_Filed`,
    DATE_FORMAT(c.filed_date, '%Y') AS `Year Filed`,
    DATE_FORMAT(c.filed_date, '%m') AS `Month Filed`,
    DATE_FORMAT(c.filed_date, '%d') AS `Day Filed`,
    IFNULL(dd.no_of_males, 0) AS `No of males benefitted`,
    IFNULL(dd.no_of_females, 0) AS `No of females benefitted`,
    (SELECT COUNT(*)
     FROM ects.case_parties
     WHERE case_id = c.case_id AND case_party_type LIKE 'P%') AS `Requesting Party count`,
    IFNULL(dd.date_disposed, 'Pending') AS `Date disposed`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`,
    IFNULL(dd.amount_awarded, 'NA') AS `Amount awarded`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IF(u.mname = '' OR u.mname IS NULL, '', u.mname))) AS `LA`,
    cac.actioni AS `Nature of case`,
    part.perioni AS `Company name`,
    IFNULL(partt.perioni, 'NA') AS `Industry class`,
    pinfo.full_names      AS `Names`,
    pinfo.positions       AS `Positions`,
    pinfo.salary_payments AS `Salary payments`,
    pinfo.salary_rates    AS `Salary rates`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id
JOIN ects_core.users u
    ON u.user_id = c.process_by

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition AS bb
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MaxDate
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) xm ON bb.docket_id = xm.docket_id AND bb.disposition_id = xm.MaxDate
) AS dd
    ON dd.docket_id = d.docket_id
LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

LEFT JOIN (
    SELECT
        aaa.case_id,
        GROUP_CONCAT(DISTINCT
            IF(bbb.others_flag = 'Y',
               CONCAT(bbb.action_cause_name, ' - ', aaa.action_cause_others),
               bbb.action_cause_name
            )
            SEPARATOR '|'
        ) AS actioni
    FROM ects.case_action_causes AS aaa
    LEFT JOIN ects.param_action_causes AS bbb
        ON aaa.action_cause_id = bbb.action_cause_id
    GROUP BY aaa.case_id
) AS cac
    ON c.case_id = cac.case_id

LEFT JOIN (
    SELECT cpp.case_id,
           GROUP_CONCAT(ppp.company_name SEPARATOR ' | ') AS perioni
    FROM ects.parties AS ppp
    JOIN ects.case_parties AS cpp
      ON cpp.party_id = ppp.party_id
    GROUP BY cpp.case_id
) AS part
    ON part.case_id = c.case_id

LEFT JOIN (
    SELECT cpp.case_id,
           GROUP_CONCAT(pic.industry_classification_name SEPARATOR ' | ') AS perioni
    FROM ects.party_companies AS pppc
    JOIN ects.case_parties AS cpp
      ON cpp.party_id = pppc.party_id
    LEFT JOIN ects.param_industry_classifications AS pic
      ON pppc.industry_classification_id = pic.industry_classification_id
    GROUP BY cpp.case_id
) AS partt
    ON partt.case_id = c.case_id

LEFT JOIN (
    SELECT
        cp.case_id,
        GROUP_CONCAT(
          DISTINCT TRIM(CONCAT(
            IFNULL(p.last_name, ''), ', ',
            IFNULL(p.first_name, ''),
            IF(p.middle_name IS NULL OR p.middle_name = '', '', CONCAT(' ', p.middle_name))
          ))
          ORDER BY p.last_name, p.first_name
          SEPARATOR ' | '
        ) AS full_names,
        GROUP_CONCAT(DISTINCT p.position ORDER BY p.position SEPARATOR ' | ') AS positions,
        GROUP_CONCAT(DISTINCT spm.salary_payment ORDER BY spm.salary_payment SEPARATOR ' | ') AS salary_payments,
        GROUP_CONCAT(DISTINCT pe.salary_rate ORDER BY pe.salary_rate SEPARATOR ' | ') AS salary_rates
    FROM ects.case_parties cp
    JOIN ects.parties p
      ON p.party_id = cp.party_id
    JOIN ects.party_employments pe
      ON pe.party_id = cp.party_id
    JOIN ects.param_salary_payment_modes spm
      ON spm.salary_payment_mode_id = pe.salary_payment_id
    WHERE cp.case_party_type LIKE 'P%'
      AND (@SalaryPayment = '' OR spm.salary_payment = @SalaryPayment)
    GROUP BY cp.case_id
) pinfo
  ON pinfo.case_id = c.case_id

WHERE c.case_type_code = 'CASE'
  AND c.filed_date >= @DateFrom
  AND c.filed_date <  @DateToExclusive
  AND c.process_by IS NOT NULL
  AND (@RAB = '' OR UPPER(TRIM(d.org_code)) = @RAB)
  AND pinfo.case_id IS NOT NULL
{RAB_MODULE_FILTER}
ORDER BY c.filed_date, d.docket_number;"

                                                          Dim dt As New DataTable()

                                                          Using conn As New MySqlConnection(ms_connection2),
                                                            cmd As New MySqlCommand()

                                                              cmd.Connection = conn

                                                              Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                                                              Dim rabModuleClause As String = ""
                                                              AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                                                              sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                                                              cmd.CommandText = sql
                                                              cmd.CommandTimeout = 0

                                                              cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                                                              cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                                                              cmd.Parameters.Add("@SalaryPayment", MySqlDbType.VarChar).Value = salaryPayment
                                                              cmd.Parameters.Add("@RAB", MySqlDbType.VarChar).Value = rab

                                                              Using da As New MySqlDataAdapter(cmd)
                                                                  conn.Open()
                                                                  da.Fill(dt)
                                                              End Using
                                                          End Using

                                                          Return dt
                                                      End Function)

            _spmRawLoader.Start(dtFinal, "Loading SPM raw data...")

        Catch ex As Exception
            MessageBox.Show("Error loading SPM raw data: " & ex.Message,
                    "Database Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Function
    ' ==========================================
    ' Extracted loader: SPM Count (by Salary Payment)
    ' (used when rbSPMCount is checked)
    ' ==========================================
    Private Sub LoadSPMCount()
        UpdateGridRowCountLabel(dvgSalaryPaymentMethod, lblSPMResults, "No of Rows: ", lblSPMCases, "Total No of Cases: ")
        ClearGrid(dvgSalaryPaymentMethod)

        'VALIDATION
        If dvgSalaryPaymentMethod Is Nothing Then Exit Sub
        If dtpSPMFROM Is Nothing OrElse dtpSPMTO Is Nothing Then
            MessageBox.Show("Date filters are not available.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' --- Read FROM/TO dates from DateTimePickers ---
        Dim dateFrom As Date = dtpSPMFROM.Value.Date
        Dim dateTo As Date = dtpSPMTO.Value.Date

        ' --- Validate range ---
        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' [DateFrom, DateToExclusive)
        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' Optional org filter (blank = ALL)
        Dim orgCode As String = ""
        If cmbSPMRAB IsNot Nothing Then
            If cmbSPMRAB.SelectedValue IsNot Nothing Then
                orgCode = Convert.ToString(cmbSPMRAB.SelectedValue).Trim()
            Else
                orgCode = If(cmbSPMRAB.Text, "").Trim()
            End If
        End If

        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""
        orgCode = orgCode.Trim().ToUpperInvariant()

        Dim sql As String =
"SELECT
    spm.salary_payment AS `Salary Payment`,
    COUNT(DISTINCT c.case_id) AS `No of Cases`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id

/* only include cases that have at least one P% party with a salary payment mode */
JOIN ects.case_parties cp
    ON cp.case_id = c.case_id
   AND cp.case_party_type LIKE 'P%'

JOIN ects.party_employments pe
    ON pe.party_id = cp.party_id

JOIN ects.param_salary_payment_modes spm
    ON spm.salary_payment_mode_id = pe.salary_payment_id

WHERE
    c.case_type_code = 'CASE'
    AND c.process_by IS NOT NULL
    AND c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToExclusive
    AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
    {RAB_MODULE_FILTER}

GROUP BY
    spm.salary_payment
ORDER BY
    `No of Cases` DESC,
    spm.salary_payment ASC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand()

                cmd.Connection = conn

                Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                Dim rabModuleClause As String = ""
                AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                cmd.CommandText = sql

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgSalaryPaymentMethod.DataSource = Nothing
                dvgSalaryPaymentMethod.DataSource = dt
                dvgSalaryPaymentMethod.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgSalaryPaymentMethod.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                RemoveHandler dvgSalaryPaymentMethod.CellClick, AddressOf dvgSPM_NoCases_CellClick
                AddHandler dvgSalaryPaymentMethod.CellClick, AddressOf dvgSPM_NoCases_CellClick

                UpdateGridRowCountLabel(dvgSalaryPaymentMethod, lblSPMResults, "No of Rows: ", lblSPMCases, "Total No of Cases: ")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading SPM count: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub
    Private Async Sub btnSPMSearch_Click(sender As Object, e As EventArgs) Handles btnSPMSearch.Click
        Dim controllerName As String =
        If(btnSPMSearch.Name.StartsWith("btn"),
           btnSPMSearch.Name.Substring(3),
           btnSPMSearch.Name)

        Dim routeName As String = btnSPMSearch.Name
        Dim paramsValue As String = BuildSPMAuditParams(0)

        Try
            If dtpSPMFROM.Value.Date > dtpSPMTO.Value.Date Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "The FROM date cannot be later than the TO date."
            )

                MessageBox.Show("The FROM date cannot be later than the TO date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            If rbSPMRawData IsNot Nothing AndAlso rbSPMRawData.Checked Then
                routeName = rbSPMRawData.Name & " / " & btnSPMSearch.Name

                Await LoadSPMRawDataAsync()

                Dim resultCount As Integer = GetSPMResultCountForAudit()
                paramsValue = BuildSPMAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbSPMCount IsNot Nothing AndAlso rbSPMCount.Checked Then
                routeName = rbSPMCount.Name & " / " & btnSPMSearch.Name

                LoadSPMCount()

                Dim resultCount As Integer = GetSPMResultCountForAudit()
                paramsValue = BuildSPMAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            routeName = btnSPMSearch.Name
            paramsValue = BuildSPMAuditParams(0)

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            "Please select an SPM option first."
        )

            MessageBox.Show("Please select an SPM option first.",
                        "No Selection",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information)

        Catch ex As Exception
            If String.IsNullOrWhiteSpace(routeName) Then
                routeName = btnSPMSearch.Name
            End If

            If String.IsNullOrWhiteSpace(paramsValue) Then
                paramsValue = BuildSPMAuditParams(0)
            End If

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading SPM report: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function BuildSPMAuditParams(Optional resultCount As Integer = 0) As String
        Dim dateFromText As String = ""
        Dim dateToText As String = ""
        Dim rabText As String = ""
        Dim salaryModeText As String = ""

        If dtpSPMFROM IsNot Nothing Then
            dateFromText = dtpSPMFROM.Value.ToString("yyyy-MM-dd")
        End If

        If dtpSPMTO IsNot Nothing Then
            dateToText = dtpSPMTO.Value.ToString("yyyy-MM-dd")
        End If

        If cmbSPMRAB IsNot Nothing Then
            rabText = If(cmbSPMRAB.Text, "").Trim()
        End If

        If cmbSPMSalaryMode IsNot Nothing Then
            salaryModeText = If(cmbSPMSalaryMode.Text, "").Trim()
        End If

        Return "DateFrom=" & dateFromText &
           "; DateTo=" & dateToText &
           "; RAB=" & rabText &
           "; SalaryMode=" & salaryModeText &
           "; Result=" & resultCount.ToString()
    End Function

    Private Function GetSPMResultCountForAudit() As Integer
        If dvgSalaryPaymentMethod Is Nothing Then Return 0

        If TypeOf dvgSalaryPaymentMethod.DataSource Is DataTable Then
            Return DirectCast(dvgSalaryPaymentMethod.DataSource, DataTable).Rows.Count
        End If

        If TypeOf dvgSalaryPaymentMethod.DataSource Is DataView Then
            Return DirectCast(dvgSalaryPaymentMethod.DataSource, DataView).Count
        End If

        Dim rowCount As Integer = 0

        For Each row As DataGridViewRow In dvgSalaryPaymentMethod.Rows
            If Not row.IsNewRow Then rowCount += 1
        Next

        Return rowCount
    End Function

    Private Sub rbDispositionRABCount_CheckedChanged(sender As Object, e As EventArgs) Handles rbDispositionRABCount.CheckedChanged
        If rbDispositionRABCount.Checked Then
            Label74.Visible = False
            cmbDispositionRAB.Visible = False
        Else
            Label74.Visible = True
            cmbDispositionRAB.Visible = True
        End If
    End Sub
    ' ==========================================
    ' Extracted loader: Disposition RAB Count
    ' (used when rbDispositionRABCount is checked)
    ' ==========================================
    Private Sub LoadDispositionRABCount()
        UpdateGridRowCountLabel(dvgDisposition, lblDispositionResults, "No of Rows: ", lblDispositionCases, "Total No of Cases: ")
        ClearGrid(dvgDisposition)

        If dvgDisposition Is Nothing Then Exit Sub
        If dtpDispositionFROM Is Nothing OrElse dtpDispositionTO Is Nothing Then
            MessageBox.Show("Date filters are not available.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim dateFrom As Date = dtpDispositionFROM.Value.Date
        Dim dateTo As Date = dtpDispositionTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dateToExclusive As Date = dateTo.AddDays(1)

        Dim rab As String = ""
        If cmbDispositionRAB IsNot Nothing Then
            If cmbDispositionRAB.SelectedValue IsNot Nothing Then
                rab = Convert.ToString(cmbDispositionRAB.SelectedValue).Trim()
            Else
                rab = If(cmbDispositionRAB.Text, "").Trim()
            End If
        End If

        If rab.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then rab = ""
        rab = rab.Trim().ToUpperInvariant()

        Dim sql As String =
"SELECT
    d.docket_type_code AS `Docket Type`,
    d.org_code AS `RAB`,
    COUNT(DISTINCT CASE WHEN dd.date_disposed IS NOT NULL THEN d.docket_id END) AS `Updated`,
    COUNT(DISTINCT d.docket_id) AS `Total cases`,
    CASE
        WHEN COUNT(DISTINCT d.docket_id) = 0 THEN 0
        ELSE ROUND(
            (COUNT(DISTINCT CASE WHEN dd.date_disposed IS NOT NULL THEN d.docket_id END) * 100.0)
            / COUNT(DISTINCT d.docket_id)
        , 2)
    END AS `Percentage`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    JOIN (
        SELECT docket_id, MAX(disposition_id) AS disposition_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) xm
      ON bb.docket_id = xm.docket_id
     AND bb.disposition_id = xm.disposition_id
) dd
    ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    c.process_by IS NOT NULL
    AND c.case_type_code = 'CASE'
    AND c.filed_date >= @DateFrom
    AND c.filed_date < @DateToExclusive
    AND (@RAB = '' OR UPPER(TRIM(d.org_code)) = @RAB)
    {RAB_MODULE_FILTER}

GROUP BY
    d.org_code, d.docket_type_code
ORDER BY
    d.org_code ASC, d.docket_type_code ASC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand()

                cmd.Connection = conn

                Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                Dim rabModuleClause As String = ""
                AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                cmd.CommandText = sql

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@RAB", MySqlDbType.VarChar).Value = rab

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgDisposition.DataSource = Nothing
                dvgDisposition.DataSource = dt
                dvgDisposition.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgDisposition.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                If dvgDisposition.Columns.Contains("Percentage") Then
                    dvgDisposition.Columns("Percentage").HeaderText = "Percentage(%)"
                    dvgDisposition.Columns("Percentage").DefaultCellStyle.Format = "N2"
                End If

                UpdateGridRowCountLabel(dvgDisposition, lblDispositionResults, "No of Rows: ", lblDispositionCases, "Total No of Cases: ")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading disposition RAB count: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub
    ' ==========================================
    ' Extracted loader: Disposition Arbiter Count (per selected RAB)
    ' (used when rbDispositionArbiterCount is checked)
    ' ==========================================
    Private Sub LoadDispositionArbiterCount()
        UpdateGridRowCountLabel(dvgDisposition, lblDispositionResults, "No of Rows: ", lblDispositionCases, "Total No of Cases: ")
        ClearGrid(dvgDisposition)

        If dvgDisposition Is Nothing Then Exit Sub
        If dtpDispositionFROM Is Nothing OrElse dtpDispositionTO Is Nothing Then
            MessageBox.Show("Date filters are not available.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim dateFrom As Date = dtpDispositionFROM.Value.Date
        Dim dateTo As Date = dtpDispositionTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dateToExclusive As Date = dateTo.AddDays(1)

        Dim orgCode As String = ""
        If cmbDispositionRAB IsNot Nothing Then
            If cmbDispositionRAB.SelectedValue IsNot Nothing Then
                orgCode = Convert.ToString(cmbDispositionRAB.SelectedValue).Trim()
            Else
                orgCode = If(cmbDispositionRAB.Text, "").Trim()
            End If
        End If

        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""
        orgCode = orgCode.Trim().ToUpperInvariant()

        Dim userStatus As String = ResolveDispositionUserStatus()

        Dim sql As String =
"SELECT
    x.`RAB`,
    x.`ArbiterUserId`,
    x.`Full Name`,
    x.Updated AS `AUpdated`,
    x.TotalCases AS `ATotal cases`,
    CASE WHEN x.TotalCases = 0 THEN 0 ELSE ROUND((x.Updated * 100.0) / x.TotalCases, 2) END AS `Percentage`
FROM (
    SELECT
        d.org_code AS `RAB`,
        c.process_by AS `ArbiterUserId`,
        UPPER(CONCAT(u.lname, ', ', u.fname)) AS `Full Name`,
        COUNT(DISTINCT CASE WHEN dd.date_disposed IS NOT NULL THEN d.docket_id END) AS Updated,
        COUNT(DISTINCT d.docket_id) AS TotalCases
    FROM ects.cases c
    JOIN ects.dockets d
        ON d.docket_id = c.docket_id

    LEFT JOIN (
        SELECT bb.*
        FROM ects.docket_disposition bb
        INNER JOIN (
            SELECT docket_id, MAX(disposition_id) AS disposition_id
            FROM ects.docket_disposition
            GROUP BY docket_id
        ) xm
          ON bb.docket_id = xm.docket_id
         AND bb.disposition_id = xm.disposition_id
    ) dd
      ON dd.docket_id = d.docket_id

    JOIN ects_core.users u
      ON u.user_id = c.process_by
    JOIN ects_core.user_roles ur
      ON ur.user_id = u.user_id

    WHERE
        c.process_by IS NOT NULL
        AND c.case_type_code = 'CASE'
        AND ur.role_code = 'LABOR_ARBITER'
        AND u.status = @UserStatus
        AND c.filed_date >= @DateFrom
        AND c.filed_date < @DateToExclusive
        AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
        {RAB_MODULE_FILTER}

    GROUP BY
        d.org_code, c.process_by, u.lname, u.fname
) x
ORDER BY x.`RAB`, x.`Full Name`;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand()

                cmd.Connection = conn

                Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                Dim rabModuleClause As String = ""
                AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                cmd.CommandText = sql

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode
                cmd.Parameters.Add("@UserStatus", MySqlDbType.VarChar).Value = userStatus

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgDisposition.DataSource = Nothing
                dvgDisposition.DataSource = dt
                dvgDisposition.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgDisposition.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                If dvgDisposition.Columns.Contains("ArbiterUserId") Then
                    dvgDisposition.Columns("ArbiterUserId").Visible = False
                End If

                If dvgDisposition.Columns.Contains("Percentage") Then
                    dvgDisposition.Columns("Percentage").HeaderText = "Percentage(%)"
                    dvgDisposition.Columns("Percentage").DefaultCellStyle.Format = "N2"
                End If

                UpdateGridRowCountLabel(dvgDisposition, lblDispositionResults, "No of Rows: ", lblDispositionCases, "Total No of Cases: ")

            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading arbiter disposed/total counts: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function ResolveDispositionUserStatus() As String
        'DEFAULT
        Dim result As String = "STATUS_ACTIVE"

        'VALIDATION
        If cmbDispositionStatus Is Nothing Then Return result

        '-----------------------------------------
        ' 1) Try SelectedValue first
        '-----------------------------------------
        If cmbDispositionStatus.SelectedValue IsNot Nothing Then
            Dim sv As String = cmbDispositionStatus.SelectedValue.ToString().Trim()

            If sv = "0" Then Return "STATUS_ACTIVE"
            If sv = "1" Then Return "STATUS_INACTIVE"

            If sv.Equals("ACTIVE", StringComparison.OrdinalIgnoreCase) Then Return "STATUS_ACTIVE"
            If sv.Equals("INACTIVE", StringComparison.OrdinalIgnoreCase) Then Return "STATUS_INACTIVE"

            If sv.Equals("STATUS_ACTIVE", StringComparison.OrdinalIgnoreCase) Then Return "STATUS_ACTIVE"
            If sv.Equals("STATUS_INACTIVE", StringComparison.OrdinalIgnoreCase) Then Return "STATUS_INACTIVE"
        End If

        '-----------------------------------------
        ' 2) Try Text
        '-----------------------------------------
        Dim txt As String = If(cmbDispositionStatus.Text, "").Trim()

        If txt = "0" Then Return "STATUS_ACTIVE"
        If txt = "1" Then Return "STATUS_INACTIVE"

        If txt.Equals("ACTIVE", StringComparison.OrdinalIgnoreCase) Then Return "STATUS_ACTIVE"
        If txt.Equals("INACTIVE", StringComparison.OrdinalIgnoreCase) Then Return "STATUS_INACTIVE"

        If txt.Equals("STATUS_ACTIVE", StringComparison.OrdinalIgnoreCase) Then Return "STATUS_ACTIVE"
        If txt.Equals("STATUS_INACTIVE", StringComparison.OrdinalIgnoreCase) Then Return "STATUS_INACTIVE"

        Return result
    End Function
    ' ==========================================
    ' Extracted loader: Disposition Count (by Year + Disposition Type, per selected RAB)
    ' (used when rbDispositionCount is checked)
    ' ==========================================
    Private Sub LoadDispositionCount()
        UpdateGridRowCountLabel(dvgDisposition, lblOtherResults, "No of Rows: ", lblDispositionCases, "Total No of Cases: ")
        ClearGrid(dvgDisposition)

        If dvgDisposition Is Nothing Then Exit Sub
        If dtpDispositionFROM Is Nothing OrElse dtpDispositionTO Is Nothing Then
            MessageBox.Show("Date filters are not available.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim dateFrom As Date = dtpDispositionFROM.Value.Date
        Dim dateTo As Date = dtpDispositionTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dateToExclusive As Date = dateTo.AddDays(1)

        Dim orgCode As String = ""
        If cmbDispositionRAB IsNot Nothing Then
            If cmbDispositionRAB.SelectedValue IsNot Nothing Then
                orgCode = Convert.ToString(cmbDispositionRAB.SelectedValue).Trim()
            Else
                orgCode = If(cmbDispositionRAB.Text, "").Trim()
            End If
        End If

        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""
        orgCode = orgCode.Trim().ToUpperInvariant()

        Dim sql As String =
"SELECT
    YEAR(dd.created_date) AS `Year`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition Type`,
    COUNT(DISTINCT c.case_id) AS `No of Cases`
FROM ects.cases c
JOIN ects.dockets d
    ON c.docket_id = d.docket_id
LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition AS bb
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS disposition_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) xm
        ON bb.docket_id = xm.docket_id
       AND bb.disposition_id = xm.disposition_id
) AS dd
    ON dd.docket_id = d.docket_id
LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id
WHERE
    dd.date_disposed IS NOT NULL
    AND c.filed_date >= @DateFrom
    AND c.filed_date < @DateToExclusive
    AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
    {RAB_MODULE_FILTER}
GROUP BY
    YEAR(dd.created_date),
    `Disposition Type`
ORDER BY
    `Year`,
    `Disposition Type`;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand()

                cmd.Connection = conn

                Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                Dim rabModuleClause As String = ""
                AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                cmd.CommandText = sql

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgDisposition.DataSource = Nothing
                dvgDisposition.DataSource = dt
                dvgDisposition.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgDisposition.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                UpdateGridRowCountLabel(dvgDisposition, lblOtherResults, "No of Rows: ", lblDispositionCases, "Total No of Cases: ")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading disposition counts: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub
    ' ==========================================
    ' Extracted loader: Case Disposition Duration (raw list)
    ' (used when rbDispositionDuration is checked)
    ' ==========================================
    Private Sub LoadDispositionDuration()
        UpdateGridRowCountLabel(dvgDisposition, lblDispositionResults, "No of Rows: ")
        ClearGrid(dvgDisposition)

        'VALIDATION
        If dvgDisposition Is Nothing Then Exit Sub
        If dtpDispositionFROM Is Nothing OrElse dtpDispositionTO Is Nothing Then
            MessageBox.Show("Date filters are not available.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' --- Date range ---
        Dim dateFrom As Date = dtpDispositionFROM.Value.Date
        Dim dateTo As Date = dtpDispositionTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' [DateFrom, DateToExclusive)
        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' RAB filter ("ALL" = blank direct filter)
        Dim rab As String = ""
        If cmbDispositionRAB IsNot Nothing Then
            If cmbDispositionRAB.SelectedValue IsNot Nothing Then
                rab = Convert.ToString(cmbDispositionRAB.SelectedValue).Trim()
            Else
                rab = If(cmbDispositionRAB.Text, "").Trim()
            End If
        End If

        If rab.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then rab = ""
        rab = rab.Trim().ToUpperInvariant()

        Dim sql As String =
"SELECT DISTINCT
    d.docket_number AS `Docket Number`,
    d.org_code AS `RAB`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IFNULL(u.mname,''))) AS `Arbiter`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Filed Date`,
    DATE_FORMAT(dd.created_date, '%Y-%m-%d %H:%i:%s') AS `Created Date`,
    DATE_FORMAT(dd.date_disposed, '%Y-%m-%d %H:%i:%s') AS `Disposed Date`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Status`,
    TIMESTAMPDIFF(DAY, c.filed_date, dd.date_disposed) AS `Delayed (days)`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id
JOIN ects_core.users u
    ON u.user_id = c.process_by
LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    JOIN (
        SELECT docket_id, MIN(disposition_id) AS disposition_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) xm
        ON bb.docket_id = xm.docket_id
       AND bb.disposition_id = xm.disposition_id
) dd
    ON dd.docket_id = d.docket_id
LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id
WHERE
    c.process_by IS NOT NULL
    AND c.case_type_code = 'CASE'
    AND (@RAB = '' OR UPPER(TRIM(d.org_code)) = @RAB)
    AND dd.date_disposed IS NOT NULL
    AND dd.created_date >= @DateFrom
    AND dd.created_date < @DateToExclusive
    {RAB_MODULE_FILTER}
ORDER BY dd.created_date DESC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand()

                cmd.Connection = conn

                Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                Dim rabModuleClause As String = ""
                AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                cmd.CommandText = sql

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@RAB", MySqlDbType.VarChar).Value = rab

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgDisposition.DataSource = Nothing
                dvgDisposition.DataSource = dt
                dvgDisposition.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgDisposition.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                UpdateGridRowCountLabel(dvgDisposition, lblDispositionResults, "No of Rows: ")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading case disposition duration: " & ex.Message,
                        "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub
    Private Sub btnDispositionSearch_Click(sender As Object, e As EventArgs) Handles btnDispositionSearch.Click
        Dim controllerName As String =
        If(btnDispositionSearch.Name.StartsWith("btn"),
           btnDispositionSearch.Name.Substring(3),
           btnDispositionSearch.Name)

        Dim routeName As String = btnDispositionSearch.Name
        Dim paramsValue As String = BuildDispositionAuditParams(0)

        Try
            If dtpDispositionFROM.Value.Date > dtpDispositionTO.Value.Date Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "The FROM date cannot be later than the TO date."
            )

                MessageBox.Show("The FROM date cannot be later than the TO date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            If rbDispositionRABCount IsNot Nothing AndAlso rbDispositionRABCount.Checked Then
                routeName = rbDispositionRABCount.Name & " / " & btnDispositionSearch.Name

                LoadDispositionRABCount()

                Dim resultCount As Integer = GetDispositionResultCountForAudit()
                paramsValue = BuildDispositionAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbDispositionArbiterCount IsNot Nothing AndAlso rbDispositionArbiterCount.Checked Then
                routeName = rbDispositionArbiterCount.Name & " / " & btnDispositionSearch.Name

                LoadDispositionArbiterCount()

                Dim resultCount As Integer = GetDispositionResultCountForAudit()
                paramsValue = BuildDispositionAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbDispositionCount IsNot Nothing AndAlso rbDispositionCount.Checked Then
                routeName = rbDispositionCount.Name & " / " & btnDispositionSearch.Name

                LoadDispositionCount()

                Dim resultCount As Integer = GetDispositionResultCountForAudit()
                paramsValue = BuildDispositionAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbDispositionDuration IsNot Nothing AndAlso rbDispositionDuration.Checked Then
                routeName = rbDispositionDuration.Name & " / " & btnDispositionSearch.Name

                LoadDispositionDuration()

                Dim resultCount As Integer = GetDispositionResultCountForAudit()
                paramsValue = BuildDispositionAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            routeName = btnDispositionSearch.Name
            paramsValue = BuildDispositionAuditParams(0)

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            "Please select a disposition option first."
        )

            MessageBox.Show("Please select a disposition option first.",
                        "No Selection",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information)

        Catch ex As Exception
            If String.IsNullOrWhiteSpace(routeName) Then
                routeName = btnDispositionSearch.Name
            End If

            If String.IsNullOrWhiteSpace(paramsValue) Then
                paramsValue = BuildDispositionAuditParams(0)
            End If

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading disposition report: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function BuildDispositionAuditParams(Optional resultCount As Integer = 0) As String
        Dim dateFromText As String = ""
        Dim dateToText As String = ""
        Dim rabText As String = ""
        Dim statusText As String = ""

        If dtpDispositionFROM IsNot Nothing Then
            dateFromText = dtpDispositionFROM.Value.ToString("yyyy-MM-dd")
        End If

        If dtpDispositionTO IsNot Nothing Then
            dateToText = dtpDispositionTO.Value.ToString("yyyy-MM-dd")
        End If

        If cmbDispositionRAB IsNot Nothing Then
            rabText = If(cmbDispositionRAB.Text, "").Trim()
        End If

        If cmbDispositionStatus IsNot Nothing Then
            statusText = If(cmbDispositionStatus.Text, "").Trim()
        End If

        Return "DateFrom=" & dateFromText &
           "; DateTo=" & dateToText &
           "; RAB=" & rabText &
           "; Status=" & statusText &
           "; Result=" & resultCount.ToString()
    End Function

    Private Function GetDispositionResultCountForAudit() As Integer
        If dvgDisposition Is Nothing Then Return 0

        If TypeOf dvgDisposition.DataSource Is DataTable Then
            Return DirectCast(dvgDisposition.DataSource, DataTable).Rows.Count
        End If

        If TypeOf dvgDisposition.DataSource Is DataView Then
            Return DirectCast(dvgDisposition.DataSource, DataView).Count
        End If

        Dim rowCount As Integer = 0

        For Each row As DataGridViewRow In dvgDisposition.Rows
            If Not row.IsNewRow Then rowCount += 1
        Next

        Return rowCount
    End Function
    ' ==========================================
    ' Extracted loader: Mailing RAB Count (monthly)
    ' (used when rbMailingRABCount is checked)
    ' ==========================================
    Private Sub LoadMailingRABCount()
        UpdateGridRowCountLabel(dvgWithMailing, lblMailingResults, "No of Rows: ", lblMailingCases, "Total No of Cases: ")

        ' Clear old data
        If dvgWithMailing.DataSource IsNot Nothing Then dvgWithMailing.DataSource = Nothing
        dvgWithMailing.Rows.Clear()
        dvgWithMailing.Columns.Clear()

        ' VALIDATION
        If dvgWithMailing Is Nothing Then Exit Sub
        If dtpMailingFROM Is Nothing OrElse dtpMailingTO Is Nothing Then
            MessageBox.Show("Date filters are not available.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' --- Date range ---
        Dim dateFrom As Date = dtpMailingFROM.Value.Date
        Dim dateTo As Date = dtpMailingTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' RAB filter ("ALL" => blank direct filter)
        Dim orgCode As String = ""
        If cmbMailingRAB IsNot Nothing Then
            If cmbMailingRAB.SelectedValue IsNot Nothing Then
                orgCode = Convert.ToString(cmbMailingRAB.SelectedValue).Trim()
            Else
                orgCode = If(cmbMailingRAB.Text, "").Trim()
            End If
        End If

        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""
        orgCode = orgCode.Trim().ToUpperInvariant()

        Dim sql As String =
"SELECT
    dc.RAB,
    dc.dispositions_created AS `Dispositions Created`,
    IFNULL(x.total_cases, 0) AS `Total Cases`,
    ROUND(IFNULL(x.total_cases, 0) / NULLIF(dc.dispositions_created, 0) * 100, 2) AS `Percentage`,
    IFNULL(x.Decided, 0) AS `Decided`,
    ROUND(IFNULL(x.Decided, 0) / NULLIF(dc.dispositions_created, 0) * 100, 2) AS `Decided %`,
    IFNULL(x.`Order`, 0) AS `Order`,
    ROUND(IFNULL(x.`Order`, 0) / NULLIF(dc.dispositions_created, 0) * 100, 2) AS `Order %`,
    IFNULL(x.Settled, 0) AS `Settled`,
    ROUND(IFNULL(x.Settled, 0) / NULLIF(dc.dispositions_created, 0) * 100, 2) AS `Settled %`
FROM (
    SELECT
        d2.org_code AS RAB,
        COUNT(*) AS dispositions_created
    FROM ects.docket_disposition dd2
    JOIN ects.dockets d2
        ON d2.docket_id = dd2.docket_id
    WHERE dd2.created_date >= @DateFrom
      AND dd2.created_date < @DateToExclusive
      AND (@OrgCode = '' OR UPPER(TRIM(d2.org_code)) = @OrgCode)
      {RAB_MODULE_FILTER_D2}
    GROUP BY d2.org_code
) dc
LEFT JOIN (
    SELECT
        d.org_code AS RAB,
        COUNT(DISTINCT d.docket_number) AS total_cases,
        COUNT(DISTINCT CASE WHEN dm.mailing_details = 'MAILED' AND pdt.disposition_type = 'Decided' THEN d.docket_number END) AS Decided,
        COUNT(DISTINCT CASE WHEN dm.mailing_details = 'MAILED' AND pdt.disposition_type = 'Order' THEN d.docket_number END) AS `Order`,
        COUNT(DISTINCT CASE WHEN dm.mailing_details = 'MAILED' AND pdt.disposition_type = 'Settled' THEN d.docket_number END) AS Settled
    FROM main_nlrc_db.decision_mailing dm
    JOIN ects.dockets d
        ON d.docket_id = dm.docket_id
    LEFT JOIN (
        SELECT x1.*
        FROM ects.docket_disposition x1
        JOIN (
            SELECT docket_id, MAX(disposition_id) AS max_id
            FROM ects.docket_disposition
            GROUP BY docket_id
        ) x2
          ON x2.docket_id = x1.docket_id
         AND x2.max_id = x1.disposition_id
    ) dd
      ON dd.docket_id = d.docket_id
    LEFT JOIN ects.param_disposition_types pdt
      ON pdt.disposition_type_id = dd.disposition_type_id
    WHERE dm.recorded_date >= @DateFrom
      AND dm.recorded_date < @DateToExclusive
      AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
      {RAB_MODULE_FILTER_D}
    GROUP BY d.org_code
) x
  ON x.RAB = dc.RAB
ORDER BY dc.RAB;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand()

                cmd.Connection = conn

                Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()

                Dim rabClauseD2 As String = ""
                AddRABListParametersForField(cmd, allowedRABs, rabClauseD2, "d2.org_code", "D2")

                Dim rabClauseD As String = ""
                AddRABListParametersForField(cmd, allowedRABs, rabClauseD, "d.org_code", "D")

                sql = sql.Replace("{RAB_MODULE_FILTER_D2}", rabClauseD2)
                sql = sql.Replace("{RAB_MODULE_FILTER_D}", rabClauseD)
                cmd.CommandText = sql

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgWithMailing.DataSource = Nothing
                dvgWithMailing.DataSource = dt
                dvgWithMailing.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgWithMailing.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                UpdateGridRowCountLabel(dvgWithMailing, lblMailingResults, "Viewer Results: ", lblMailingCases, "Total No of Cases: ")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading mailing count: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub LoadMailingArbiterCount()
        UpdateGridRowCountLabel(dvgWithMailing, lblMailingResults, "No of Rows: ")

        ' Clear old data
        If dvgWithMailing.DataSource IsNot Nothing Then dvgWithMailing.DataSource = Nothing
        dvgWithMailing.Rows.Clear()
        dvgWithMailing.Columns.Clear()

        ' VALIDATION
        If dvgWithMailing Is Nothing Then Exit Sub
        If dtpMailingFROM Is Nothing OrElse dtpMailingTO Is Nothing Then
            MessageBox.Show("Date filters are not available.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' --- Date range ---
        Dim dateFrom As Date = dtpMailingFROM.Value.Date
        Dim dateTo As Date = dtpMailingTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' RAB filter ("ALL" => blank direct filter)
        Dim orgCode As String = ""
        If cmbMailingRAB IsNot Nothing Then
            If cmbMailingRAB.SelectedValue IsNot Nothing Then
                orgCode = Convert.ToString(cmbMailingRAB.SelectedValue).Trim()
            Else
                orgCode = If(cmbMailingRAB.Text, "").Trim()
            End If
        End If

        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""
        orgCode = orgCode.Trim().ToUpperInvariant()

        Dim sql As String =
"SELECT
    dc.RAB,
    dc.ArbiterId,
    dc.Arbiter,
    dc.dispositions_created AS `Dispositions Created`,
    IFNULL(x.total_cases, 0) AS `Arbiter Total`,
    ROUND(IFNULL(x.total_cases, 0) / NULLIF(dc.dispositions_created, 0) * 100, 2) AS `Percentage`,
    IFNULL(x.Decided, 0) AS `Decided`,
    ROUND(IFNULL(x.Decided, 0) / NULLIF(dc.dispositions_created, 0) * 100, 2) AS `Decided %`,
    IFNULL(x.`Order`, 0) AS `Order`,
    ROUND(IFNULL(x.`Order`, 0) / NULLIF(dc.dispositions_created, 0) * 100, 2) AS `Order %`,
    IFNULL(x.Settled, 0) AS `Settled`,
    ROUND(IFNULL(x.Settled, 0) / NULLIF(dc.dispositions_created, 0) * 100, 2) AS `Settled %`
FROM (
    SELECT
        d2.org_code AS RAB,
        u2.user_id AS ArbiterId,
        UPPER(CONCAT(u2.lname, ', ', u2.fname, ' ', IF(u2.mname IS NULL OR u2.mname = '', '', u2.mname))) AS Arbiter,
        COUNT(*) AS dispositions_created
    FROM ects.docket_disposition dd2
    JOIN ects.dockets d2
        ON d2.docket_id = dd2.docket_id
    JOIN ects.cases c2
        ON c2.docket_id = d2.docket_id
    JOIN ects_core.users u2
        ON u2.user_id = c2.process_by
    JOIN ects_core.user_roles ur2
        ON ur2.user_id = u2.user_id
    WHERE dd2.created_date >= @DateFrom
      AND dd2.created_date < @DateToExclusive
      AND c2.process_by IS NOT NULL
      AND c2.case_type_code = 'CASE'
      AND ur2.role_code = 'LABOR_ARBITER'
      AND u2.status = 'STATUS_ACTIVE'
      AND (@OrgCode = '' OR UPPER(TRIM(d2.org_code)) = @OrgCode)
      {RAB_MODULE_FILTER_D2}
    GROUP BY
        d2.org_code, u2.user_id, u2.lname, u2.fname, u2.mname
) dc
LEFT JOIN (
    SELECT
        d.org_code AS RAB,
        u.user_id AS ArbiterId,
        COUNT(DISTINCT d.docket_number) AS total_cases,
        COUNT(DISTINCT CASE WHEN dm.mailing_details = 'MAILED' AND pdt.disposition_type = 'Decided' THEN d.docket_number END) AS Decided,
        COUNT(DISTINCT CASE WHEN dm.mailing_details = 'MAILED' AND pdt.disposition_type = 'Order' THEN d.docket_number END) AS `Order`,
        COUNT(DISTINCT CASE WHEN dm.mailing_details = 'MAILED' AND pdt.disposition_type = 'Settled' THEN d.docket_number END) AS Settled
    FROM main_nlrc_db.decision_mailing dm
    JOIN ects.dockets d
        ON d.docket_id = dm.docket_id
    JOIN ects.cases c
        ON c.docket_id = d.docket_id
    JOIN ects_core.users u
        ON u.user_id = c.process_by
    JOIN ects_core.user_roles ur
        ON ur.user_id = u.user_id
    LEFT JOIN (
        SELECT x1.*
        FROM ects.docket_disposition x1
        JOIN (
            SELECT docket_id, MAX(disposition_id) AS max_id
            FROM ects.docket_disposition
            GROUP BY docket_id
        ) x2
          ON x2.docket_id = x1.docket_id
         AND x2.max_id = x1.disposition_id
    ) dd
      ON dd.docket_id = d.docket_id
    LEFT JOIN ects.param_disposition_types pdt
      ON pdt.disposition_type_id = dd.disposition_type_id
    WHERE dm.recorded_date >= @DateFrom
      AND dm.recorded_date < @DateToExclusive
      AND c.process_by IS NOT NULL
      AND c.case_type_code = 'CASE'
      AND ur.role_code = 'LABOR_ARBITER'
      AND u.status = 'STATUS_ACTIVE'
      AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
      {RAB_MODULE_FILTER_D}
    GROUP BY
        d.org_code, u.user_id
) x
  ON x.RAB = dc.RAB
 AND x.ArbiterId = dc.ArbiterId
ORDER BY dc.RAB, dc.Arbiter;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand()

                cmd.Connection = conn

                Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()

                Dim rabClauseD2 As String = ""
                AddRABListParametersForField(cmd, allowedRABs, rabClauseD2, "d2.org_code", "D2")

                Dim rabClauseD As String = ""
                AddRABListParametersForField(cmd, allowedRABs, rabClauseD, "d.org_code", "D")

                sql = sql.Replace("{RAB_MODULE_FILTER_D2}", rabClauseD2)
                sql = sql.Replace("{RAB_MODULE_FILTER_D}", rabClauseD)
                cmd.CommandText = sql

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgWithMailing.DataSource = Nothing
                dvgWithMailing.DataSource = dt
                dvgWithMailing.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgWithMailing.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                If dvgWithMailing.Columns.Contains("ArbiterId") Then
                    dvgWithMailing.Columns("ArbiterId").Visible = False
                End If

                UpdateGridRowCountLabel(dvgWithMailing, lblMailingResults, "No of Rows: ")
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading arbiter mailing count: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub
    Private Sub btnMailingSearch_Click(sender As Object, e As EventArgs) Handles btnMailingSearch.Click
        Dim controllerName As String =
        If(btnMailingSearch.Name.StartsWith("btn"),
           btnMailingSearch.Name.Substring(3),
           btnMailingSearch.Name)

        Dim routeName As String = btnMailingSearch.Name
        Dim paramsValue As String = BuildMailingAuditParams(0)

        Try
            If dtpMailingFROM.Value.Date > dtpMailingTO.Value.Date Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "The FROM date cannot be later than the TO date."
            )

                MessageBox.Show("The FROM date cannot be later than the TO date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            If rbMailingRABCount IsNot Nothing AndAlso rbMailingRABCount.Checked Then
                routeName = rbMailingRABCount.Name & " / " & btnMailingSearch.Name

                LoadMailingRABCount()

                Dim resultCount As Integer = GetMailingResultCountForAudit()
                paramsValue = BuildMailingAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbMailingArbiterCount IsNot Nothing AndAlso rbMailingArbiterCount.Checked Then
                routeName = rbMailingArbiterCount.Name & " / " & btnMailingSearch.Name

                LoadMailingArbiterCount()

                Dim resultCount As Integer = GetMailingResultCountForAudit()
                paramsValue = BuildMailingAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            routeName = btnMailingSearch.Name
            paramsValue = BuildMailingAuditParams(0)

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            "Please select a mailing option first."
        )

            MessageBox.Show("Please select a mailing option first.",
                        "No Selection",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information)

        Catch ex As Exception
            If String.IsNullOrWhiteSpace(routeName) Then
                routeName = btnMailingSearch.Name
            End If

            If String.IsNullOrWhiteSpace(paramsValue) Then
                paramsValue = BuildMailingAuditParams(0)
            End If

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading mailing report: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function BuildMailingAuditParams(Optional resultCount As Integer = 0) As String
        Dim dateFromText As String = ""
        Dim dateToText As String = ""
        Dim rabText As String = ""
        Dim statusText As String = ""

        If dtpMailingFROM IsNot Nothing Then
            dateFromText = dtpMailingFROM.Value.ToString("yyyy-MM-dd")
        End If

        If dtpMailingTO IsNot Nothing Then
            dateToText = dtpMailingTO.Value.ToString("yyyy-MM-dd")
        End If

        If cmbMailingRAB IsNot Nothing Then
            rabText = If(cmbMailingRAB.Text, "").Trim()
        End If

        If cmbMailingStatus IsNot Nothing Then
            statusText = If(cmbMailingStatus.Text, "").Trim()
        End If

        Return "DateFrom=" & dateFromText &
           "; DateTo=" & dateToText &
           "; RAB=" & rabText &
           "; Status=" & statusText &
           "; Result=" & resultCount.ToString()
    End Function

    Private Function GetMailingResultCountForAudit() As Integer
        If dvgWithMailing Is Nothing Then Return 0

        If TypeOf dvgWithMailing.DataSource Is DataTable Then
            Return DirectCast(dvgWithMailing.DataSource, DataTable).Rows.Count
        End If

        If TypeOf dvgWithMailing.DataSource Is DataView Then
            Return DirectCast(dvgWithMailing.DataSource, DataView).Count
        End If

        Dim rowCount As Integer = 0

        For Each row As DataGridViewRow In dvgWithMailing.Rows
            If Not row.IsNewRow Then rowCount += 1
        Next

        Return rowCount
    End Function

    ' ==========================================
    ' Extracted loader: COF RAB summary
    ' (used when rbCOFRAB is checked)
    ' ==========================================
    Private Sub LoadCOFRAB()
        UpdateGridRowCountLabel(dvgCertificateofFinality, lblCOFResults, "No of Rows: ", lblCOFCases, "Total No of Cases: ")

        ' Clear old data
        If dvgCertificateofFinality.DataSource IsNot Nothing Then dvgCertificateofFinality.DataSource = Nothing
        dvgCertificateofFinality.Rows.Clear()
        dvgCertificateofFinality.Columns.Clear()

        'VALIDATION
        If dvgCertificateofFinality Is Nothing Then Exit Sub
        If dtpCOFFROM Is Nothing OrElse dtpCOFTO Is Nothing Then
            MessageBox.Show("Date filters are not available.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' --- Date range ---
        Dim dateFrom As Date = dtpCOFFROM.Value.Date
        Dim dateTo As Date = dtpCOFTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' RAB filter ("ALL" => blank direct filter)
        Dim orgCode As String = ""
        If cmbCOFRAB1 IsNot Nothing Then
            If cmbCOFRAB1.SelectedValue IsNot Nothing Then
                orgCode = Convert.ToString(cmbCOFRAB1.SelectedValue).Trim()
            Else
                orgCode = If(cmbCOFRAB1.Text, "").Trim()
            End If
        End If

        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""
        orgCode = orgCode.Trim().ToUpperInvariant()

        Dim sql As String =
    "SELECT
    r.RAB,
    IFNULL(m.total_mailing, 0)  AS `TOTAL MAILING`,
    IFNULL(f.total_finality, 0) AS `TOTAL FINALITY`,
    IFNULL(f.decided, 0)        AS `Decided`,
    IFNULL(f.settled, 0)        AS `Settled`,
    IFNULL(f.`order`, 0)        AS `Order`
FROM
(
    SELECT d.org_code AS RAB
    FROM main_nlrc_db.decision_mailing dm
    JOIN ects.dockets d ON d.docket_id = dm.docket_id
    WHERE dm.recorded_date >= @DateFrom
      AND dm.recorded_date <  @DateToExclusive
      AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
      {RAB_MODULE_FILTER_D1}
    GROUP BY d.org_code

    UNION

    SELECT d.org_code AS RAB
    FROM main_nlrc_db.docket_entry_finality_history def
    JOIN ects.dockets d ON d.docket_id = def.docket_id
    WHERE def.date_issued >= @DateFrom
      AND def.date_issued <  @DateToExclusive
      AND def.date_finality IS NOT NULL
      AND def.date_finality <> '0000-00-00'
      AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
      {RAB_MODULE_FILTER_D2}
    GROUP BY d.org_code
) r

LEFT JOIN
(
    SELECT
        d.org_code AS RAB,
        COUNT(DISTINCT d.docket_id) AS total_mailing
    FROM main_nlrc_db.decision_mailing dm
    JOIN ects.dockets d ON d.docket_id = dm.docket_id
    WHERE dm.recorded_date >= @DateFrom
      AND dm.recorded_date <  @DateToExclusive
      AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
      {RAB_MODULE_FILTER_D3}
    GROUP BY d.org_code
) m
ON m.RAB = r.RAB

LEFT JOIN
(
    SELECT
        d.org_code AS RAB,
        COUNT(d.docket_id) AS total_finality,
        COUNT(CASE WHEN pdt.disposition_type = 'Decided' THEN d.docket_id END) AS decided,
        COUNT(CASE WHEN pdt.disposition_type = 'Settled' THEN d.docket_id END) AS settled,
        COUNT(CASE WHEN pdt.disposition_type = 'Order'   THEN d.docket_id END) AS `order`
    FROM main_nlrc_db.docket_entry_finality_history def
    JOIN ects.dockets d
        ON d.docket_id = def.docket_id
    LEFT JOIN ects.docket_disposition dd
        ON dd.docket_id = d.docket_id
    JOIN ects.param_disposition_types pdt
        ON pdt.disposition_type_id = dd.disposition_type_id
    WHERE def.date_issued >= @DateFrom
      AND def.date_issued <  @DateToExclusive
      AND def.date_finality <> '0000-00-00'
      AND def.date_finality <> '0000-00-00 00:00:00'
      AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
      {RAB_MODULE_FILTER_D4}
    GROUP BY d.org_code
) f
ON f.RAB = r.RAB

ORDER BY r.RAB;"
        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand()

                cmd.Connection = conn

                Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()

                Dim rabClause1 As String = ""
                AddRABListParametersForField(cmd, allowedRABs, rabClause1, "d.org_code", "D1")

                Dim rabClause2 As String = ""
                AddRABListParametersForField(cmd, allowedRABs, rabClause2, "d.org_code", "D2")

                Dim rabClause3 As String = ""
                AddRABListParametersForField(cmd, allowedRABs, rabClause3, "d.org_code", "D3")

                Dim rabClause4 As String = ""
                AddRABListParametersForField(cmd, allowedRABs, rabClause4, "d.org_code", "D4")

                sql = sql.Replace("{RAB_MODULE_FILTER_D1}", rabClause1)
                sql = sql.Replace("{RAB_MODULE_FILTER_D2}", rabClause2)
                sql = sql.Replace("{RAB_MODULE_FILTER_D3}", rabClause3)
                sql = sql.Replace("{RAB_MODULE_FILTER_D4}", rabClause4)
                cmd.CommandText = sql

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgCertificateofFinality.DataSource = Nothing
                dvgCertificateofFinality.DataSource = dt
                dvgCertificateofFinality.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgCertificateofFinality.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

                If dvgCertificateofFinality.Columns.Contains("TOTAL FINALITY") Then
                    dvgCertificateofFinality.Columns("TOTAL FINALITY").DefaultCellStyle.ForeColor = Color.Blue
                End If
                dvgCertificateofFinality.Cursor = Cursors.Hand
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading COF summary: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub LoadCOFArbiter()
        UpdateGridRowCountLabel(dvgCertificateofFinality, lblCOFResults, "Viewer Results: ", lblCOFCases, "Total No of Cases: ")

        ' Clear old data first
        If dvgCertificateofFinality.DataSource IsNot Nothing Then dvgCertificateofFinality.DataSource = Nothing
        dvgCertificateofFinality.Rows.Clear()
        dvgCertificateofFinality.Columns.Clear()

        'VALIDATION
        If dvgCertificateofFinality Is Nothing Then Exit Sub
        If dtpCOFFROM Is Nothing OrElse dtpCOFTO Is Nothing Then
            MessageBox.Show("Date filters are not available.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' --- Date range from DateTimePickers ---
        Dim dateFrom As Date = dtpCOFFROM.Value.Date
        Dim dateTo As Date = dtpCOFTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' Optional org_code filter ("ALL" => blank direct filter)
        Dim orgCode As String = ""
        If cmbCOFRAB1 IsNot Nothing Then
            If cmbCOFRAB1.SelectedValue IsNot Nothing Then
                orgCode = Convert.ToString(cmbCOFRAB1.SelectedValue).Trim()
            Else
                orgCode = If(cmbCOFRAB1.Text, "").Trim()
            End If
        End If

        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""
        orgCode = orgCode.Trim().ToUpperInvariant()

        Dim sql As String =
    "SELECT 
    d.org_code AS `RAB`,
    UPPER(CONCAT(ur.fname, ' ',
                 IFNULL(CONCAT(ur.mname, '. '), ''),
                 ur.lname)) AS `Arbiter`,
    COUNT(DISTINCT def.docket_id) AS `No of Arbiter Cases`
FROM main_nlrc_db.docket_entry_finality_history def
JOIN ects.dockets d
    ON d.docket_id = def.docket_id
JOIN ects.cases c
    ON c.docket_id = d.docket_id
JOIN ects_core.users ur
    ON ur.user_id = c.process_by
WHERE def.date_finality IS NOT NULL
  AND def.date_finality <> '0000-00-00'
  AND def.date_issued >= @DateFrom
  AND def.date_issued <  @DateToExclusive
  AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
  {RAB_MODULE_FILTER}
GROUP BY
    d.org_code,
    ur.user_id, ur.fname, ur.mname, ur.lname
ORDER BY
    d.org_code ASC,
    `No of Arbiter Cases` DESC,
    `Arbiter` ASC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand()

                cmd.Connection = conn

                Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                Dim rabClause As String = ""
                AddRABListParametersForField(cmd, allowedRABs, rabClause, "d.org_code", "COF")

                sql = sql.Replace("{RAB_MODULE_FILTER}", rabClause)
                cmd.CommandText = sql

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgCertificateofFinality.DataSource = Nothing
                dvgCertificateofFinality.DataSource = dt
                dvgCertificateofFinality.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgCertificateofFinality.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading COF Arbiter data: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    ' ==========================================
    ' btnCOFSearch router
    ' ==========================================
    Private Sub btnCOFSearch_Click(sender As Object, e As EventArgs) Handles btnCOFSearch.Click
        Dim controllerName As String =
        If(btnCOFSearch.Name.StartsWith("btn"),
           btnCOFSearch.Name.Substring(3),
           btnCOFSearch.Name)

        Dim routeName As String = btnCOFSearch.Name
        Dim paramsValue As String = BuildCOFAuditParams(0)

        Try
            If dtpCOFFROM.Value.Date > dtpCOFTO.Value.Date Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "The FROM date cannot be later than the TO date."
            )

                MessageBox.Show("The FROM date cannot be later than the TO date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            If rbCOFRAB IsNot Nothing AndAlso rbCOFRAB.Checked Then
                routeName = rbCOFRAB.Name & " / " & btnCOFSearch.Name

                LoadCOFRAB()

                Dim resultCount As Integer = GetCOFResultCountForAudit()
                paramsValue = BuildCOFAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbCOFArbiter IsNot Nothing AndAlso rbCOFArbiter.Checked Then
                routeName = rbCOFArbiter.Name & " / " & btnCOFSearch.Name

                LoadCOFArbiter()

                Dim resultCount As Integer = GetCOFResultCountForAudit()
                paramsValue = BuildCOFAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            routeName = btnCOFSearch.Name
            paramsValue = BuildCOFAuditParams(0)

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            "Please select a COF option first."
        )

            MessageBox.Show("Please select a COF option first.",
                        "No Selection",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information)

        Catch ex As Exception
            If String.IsNullOrWhiteSpace(routeName) Then
                routeName = btnCOFSearch.Name
            End If

            If String.IsNullOrWhiteSpace(paramsValue) Then
                paramsValue = BuildCOFAuditParams(0)
            End If

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading COF report: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function BuildCOFAuditParams(Optional resultCount As Integer = 0) As String
        Dim dateFromText As String = ""
        Dim dateToText As String = ""
        Dim rabText As String = ""

        If dtpCOFFROM IsNot Nothing Then
            dateFromText = dtpCOFFROM.Value.ToString("yyyy-MM-dd")
        End If

        If dtpCOFTO IsNot Nothing Then
            dateToText = dtpCOFTO.Value.ToString("yyyy-MM-dd")
        End If

        If cmbCOFRAB1 IsNot Nothing Then
            rabText = If(cmbCOFRAB1.Text, "").Trim()
        End If

        Return "DateFrom=" & dateFromText &
           "; DateTo=" & dateToText &
           "; RAB=" & rabText &
           "; Result=" & resultCount.ToString()
    End Function

    Private Function GetCOFResultCountForAudit() As Integer
        If dvgCertificateofFinality Is Nothing Then Return 0

        If TypeOf dvgCertificateofFinality.DataSource Is DataTable Then
            Return DirectCast(dvgCertificateofFinality.DataSource, DataTable).Rows.Count
        End If

        If TypeOf dvgCertificateofFinality.DataSource Is DataView Then
            Return DirectCast(dvgCertificateofFinality.DataSource, DataView).Count
        End If

        Dim rowCount As Integer = 0

        For Each row As DataGridViewRow In dvgCertificateofFinality.Rows
            If Not row.IsNewRow Then rowCount += 1
        Next

        Return rowCount
    End Function

    Private Async Sub btnGADSearch_Click(sender As Object, e As EventArgs) Handles btnGADSearch.Click
        Dim controllerName As String =
        If(btnGADSearch.Name.StartsWith("btn"),
           btnGADSearch.Name.Substring(3),
           btnGADSearch.Name)

        Dim routeName As String = btnGADSearch.Name
        Dim paramsValue As String = BuildGADAuditParams(0)

        Try
            If rbGADLocal IsNot Nothing AndAlso rbGADLocal.Checked Then
                routeName = rbGADLocal.Name & " / " & btnGADSearch.Name
            ElseIf rbGADOFW IsNot Nothing AndAlso rbGADOFW.Checked Then
                routeName = rbGADOFW.Name & " / " & btnGADSearch.Name
            End If

            If dvgGenderAndDevelopment Is Nothing Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "GAD grid is not initialized."
            )
                Exit Sub
            End If

            If dtpGADFROM Is Nothing OrElse dtpGADTO Is Nothing Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "Date filters are not available."
            )

                MessageBox.Show("Date filters are not available.",
                    "Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
                Exit Sub
            End If

            If String.IsNullOrWhiteSpace(ms_connection2) Then
                MessageBox.Show("Database connection string is missing.",
                    "Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
                Exit Sub
            End If

            If _gadRawLoader Is Nothing Then
                Throw New Exception("GAD raw loader is not initialized.")
            End If

            If _gadRawLoader.IsLoading Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "GAD raw loader is still loading."
            )
                Exit Sub
            End If

            _gadRawLoader.Reset()

            Dim dateFrom As DateTime = dtpGADFROM.Value.Date
            Dim dateTo As DateTime = dtpGADTO.Value.Date

            If dateTo < dateFrom Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "The TO date cannot be earlier than the FROM date."
            )

                MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                    "Invalid Date Range",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim dateToExclusive As DateTime = dateTo.AddDays(1)

            Dim empFilter As String = ""

            If rbGADLocal.Checked Then
                empFilter = "LO"
                routeName = rbGADLocal.Name & " / " & btnGADSearch.Name
            ElseIf rbGADOFW.Checked Then
                empFilter = "OFW"
                routeName = rbGADOFW.Name & " / " & btnGADSearch.Name
            Else
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "Please select Local or OFW first."
            )

                MessageBox.Show("Please select Local or OFW first.",
                    "Missing Filter",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim orgCode As String = ""
            If cmbGADRAB IsNot Nothing Then
                If cmbGADRAB.SelectedValue IsNot Nothing Then
                    orgCode = Convert.ToString(cmbGADRAB.SelectedValue).Trim()
                Else
                    orgCode = If(cmbGADRAB.Text, "").Trim()
                End If
            End If

            If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then orgCode = ""
            orgCode = orgCode.Trim().ToUpperInvariant()

            Dim dtFinal As DataTable = Await Task.Run(Function()
                                                          ' ---------- Query 1 ----------
                                                          Dim sql1 As String =
"SELECT
    d.docket_number AS `Docket number`,
    d.org_code AS `RAB`,
    c.employment_type_flag AS `Employment Type`,
    cac.actioni AS `Nature of case`,
    IFNULL(dd.date_disposed, 'Pending') AS `Date disposed`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`,
    IFNULL(rp.req_count, 0) AS `No. of Worker`,
    IFNULL(gender.no_of_males, 0) AS `No of males`,
    IFNULL(gender.no_of_females, 0) AS `No of females`,
    dd.won_by AS `Won By`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IFNULL(u.mname,''))) AS `LA`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id
JOIN ects_core.users u
    ON u.user_id = c.process_by

LEFT JOIN (
    SELECT case_id, COUNT(*) AS req_count
    FROM ects.case_parties
    WHERE case_party_type LIKE 'P%'
    GROUP BY case_id
) rp ON rp.case_id = c.case_id

LEFT JOIN (
    SELECT
        cp.case_id,
        SUM(p.sex_flag = 'M') AS no_of_males,
        SUM(p.sex_flag = 'F') AS no_of_females
    FROM ects.case_parties cp
    JOIN ects.parties p
      ON p.party_id = cp.party_id
    WHERE cp.case_party_type LIKE 'P%'
    GROUP BY cp.case_id
) gender ON gender.case_id = c.case_id

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    JOIN (
        SELECT docket_id, MIN(disposition_id) AS disposition_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x ON bb.docket_id = x.docket_id
       AND bb.disposition_id = x.disposition_id
) dd ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

JOIN (
    SELECT
        ca.case_id,
        GROUP_CONCAT(
            DISTINCT IF(pac.others_flag='Y',
                CONCAT(pac.action_cause_name,' - ',ca.action_cause_others),
                pac.action_cause_name
            ) SEPARATOR '|'
        ) AS actioni
    FROM ects.case_action_causes ca
    JOIN ects.param_action_causes pac
        ON pac.action_cause_id = ca.action_cause_id
    WHERE pac.parent_action_cause_id = 20
    GROUP BY ca.case_id
) cac ON cac.case_id = c.case_id

WHERE
    c.process_by IS NOT NULL
    AND c.case_type_code = 'CASE'
    AND d.org_code IS NOT NULL
    AND d.docket_number IS NOT NULL
    AND c.filed_date >= @DateFrom
    AND c.filed_date < @DateToExclusive
    AND (@EmpFilter = '' OR UPPER(TRIM(c.employment_type_flag)) = @EmpFilter)
    AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
    {RAB_MODULE_FILTER}
ORDER BY c.filed_date ASC;"

                                                          ' ---------- Query 2 ----------
                                                          Dim sql2 As String =
"SELECT
    d.docket_number AS `Docket number`,
    d.org_code AS `RAB`,
    c.employment_type_flag AS `Employment Type`,
    cac.actioni AS `Nature of case`,
    IFNULL(dd.date_disposed, 'Pending') AS `Date disposed`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`,
    IFNULL(rp.req_count, 0) AS `No. of Worker`,
    IFNULL(gender.no_of_males, 0) AS `No of males`,
    IFNULL(gender.no_of_females, 0) AS `No of females`,
    dd.won_by AS `Won By`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IFNULL(u.mname,''))) AS `LA`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id
JOIN ects_core.users u
    ON u.user_id = c.process_by

LEFT JOIN (
    SELECT case_id, COUNT(*) AS req_count
    FROM ects.case_parties
    WHERE case_party_type LIKE 'P%'
    GROUP BY case_id
) rp ON rp.case_id = c.case_id

LEFT JOIN (
    SELECT
        cp.case_id,
        SUM(p.sex_flag = 'M') AS no_of_males,
        SUM(p.sex_flag = 'F') AS no_of_females
    FROM ects.case_parties cp
    JOIN ects.parties p
      ON p.party_id = cp.party_id
    WHERE cp.case_party_type LIKE 'P%'
    GROUP BY cp.case_id
) gender ON gender.case_id = c.case_id

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    JOIN (
        SELECT docket_id, MIN(disposition_id) AS disposition_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x ON bb.docket_id = x.docket_id
       AND bb.disposition_id = x.disposition_id
) dd ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

JOIN (
    SELECT
        ca.case_id,
        GROUP_CONCAT(
            DISTINCT IF(pac.others_flag='Y',
                CONCAT(pac.action_cause_name,' - ',ca.action_cause_others),
                pac.action_cause_name
            ) SEPARATOR '|'
        ) AS actioni
    FROM ects.case_action_causes ca
    JOIN ects.param_action_causes pac
        ON pac.action_cause_id = ca.action_cause_id
    WHERE ca.action_cause_id IN (153)
      AND (
            LOWER(COALESCE(ca.action_cause_others,'')) LIKE '%sexual har%'
         OR LOWER(COALESCE(ca.action_cause_others,'')) LIKE '%discriminat%'
         OR LOWER(COALESCE(ca.action_cause_others,'')) LIKE '%maltreat%'
         OR LOWER(COALESCE(ca.action_cause_others,'')) LIKE '%rape%'
         OR LOWER(COALESCE(ca.action_cause_others,'')) LIKE '%traffick%'
      )
    GROUP BY ca.case_id
) cac ON cac.case_id = c.case_id

WHERE
    c.process_by IS NOT NULL
    AND c.case_type_code = 'CASE'
    AND d.org_code IS NOT NULL
    AND d.docket_number IS NOT NULL
    AND c.filed_date >= @DateFrom
    AND c.filed_date < @DateToExclusive
    AND (@EmpFilter = '' OR UPPER(TRIM(c.employment_type_flag)) = @EmpFilter)
    AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
    {RAB_MODULE_FILTER}
ORDER BY c.filed_date ASC;"

                                                          Dim dtFinalLocal As DataTable

                                                          Using conn As New MySqlConnection(ms_connection2)
                                                              conn.Open()

                                                              Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()

                                                              Dim sql1Final As String = sql1
                                                              Dim cmd1 As New MySqlCommand()
                                                              cmd1.Connection = conn
                                                              Dim rabModuleClause1 As String = ""
                                                              AddRABListParameters(cmd1, allowedRABs, rabModuleClause1)
                                                              sql1Final = sql1Final.Replace("{RAB_MODULE_FILTER}", rabModuleClause1)
                                                              cmd1.CommandText = sql1Final
                                                              cmd1.CommandTimeout = 0
                                                              cmd1.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                                                              cmd1.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                                                              cmd1.Parameters.Add("@EmpFilter", MySqlDbType.VarChar).Value = empFilter.Trim().ToUpperInvariant()
                                                              cmd1.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                                                              Dim dt1 As New DataTable()
                                                              Using da1 As New MySqlDataAdapter(cmd1)
                                                                  da1.Fill(dt1)
                                                              End Using

                                                              Dim sql2Final As String = sql2
                                                              Dim cmd2 As New MySqlCommand()
                                                              cmd2.Connection = conn
                                                              Dim rabModuleClause2 As String = ""
                                                              AddRABListParameters(cmd2, allowedRABs, rabModuleClause2)
                                                              sql2Final = sql2Final.Replace("{RAB_MODULE_FILTER}", rabModuleClause2)
                                                              cmd2.CommandText = sql2Final
                                                              cmd2.CommandTimeout = 0
                                                              cmd2.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                                                              cmd2.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                                                              cmd2.Parameters.Add("@EmpFilter", MySqlDbType.VarChar).Value = empFilter.Trim().ToUpperInvariant()
                                                              cmd2.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                                                              Dim dt2 As New DataTable()
                                                              Using da2 As New MySqlDataAdapter(cmd2)
                                                                  da2.Fill(dt2)
                                                              End Using

                                                              Dim combined As DataTable = dt1.Clone()
                                                              combined.Merge(dt1)
                                                              combined.Merge(dt2)

                                                              Dim colNames = combined.Columns.Cast(Of DataColumn)().
                                                              Select(Function(c) c.ColumnName).ToArray()

                                                              dtFinalLocal = combined.DefaultView.ToTable(True, colNames)
                                                          End Using

                                                          Return dtFinalLocal

                                                          Throw New NotImplementedException("Paste your existing Task.Run SQL body here.")
                                                  End Function)

        _gadRawLoader.Start(dtFinal, "Loading GAD results...")

        paramsValue = BuildGADAuditParams(dtFinal.Rows.Count)

        InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "SUCCESS",
            ""
        )

    Catch ex As Exception
        InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            BuildGADAuditParams(0),
            "FAILED",
            ex.Message
        )

        MessageBox.Show("Error loading GAD results: " & ex.Message,
                "Database Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error)
    End Try
End Sub

    Private Function BuildGADAuditParams(Optional resultCount As Integer = 0) As String
        Dim dateFromText As String = ""
        Dim dateToText As String = ""
        Dim rabText As String = ""

        If dtpGADFROM IsNot Nothing Then
            dateFromText = dtpGADFROM.Value.ToString("yyyy-MM-dd")
        End If

        If dtpGADTO IsNot Nothing Then
            dateToText = dtpGADTO.Value.ToString("yyyy-MM-dd")
        End If

        If cmbGADRAB IsNot Nothing Then
            rabText = If(cmbGADRAB.Text, "").Trim()
        End If

        Return "DateFrom=" & dateFromText &
           "; DateTo=" & dateToText &
           "; RAB=" & rabText &
           "; Result=" & resultCount.ToString()
    End Function

    ' Helper (runs ONE query)
    Private Function ExecGAD(conn As MySqlConnection,
                        sql As String,
                        dateFrom As DateTime,
                        dateToExclusive As DateTime,
                        empFilter As String) As DataTable

        Dim dt As New DataTable()

        If conn Is Nothing OrElse conn.State <> ConnectionState.Open Then
            Throw New Exception("Database connection is not open.")
        End If
        If String.IsNullOrWhiteSpace(sql) Then
            Throw New Exception("SQL query is empty.")
        End If

        Using cmd As New MySqlCommand(sql, conn)
            cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
            cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
            cmd.Parameters.Add("@EmpFilter", MySqlDbType.VarChar).Value = empFilter.Trim().ToUpperInvariant()

            Using da As New MySqlDataAdapter(cmd)
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function

    Private Sub btnGAD_Click(sender As Object, e As EventArgs) Handles btnGAD.Click
        aTabControl1.SelectedTab = atpGAD
    End Sub

    Private Sub btnOnlineFrameworkRefresh_Click(sender As Object, e As EventArgs) Handles btnOnlineFrameworkRefresh.Click
        Dim controllerName As String =
        If(btnOnlineFrameworkRefresh.Name.StartsWith("btn"),
           btnOnlineFrameworkRefresh.Name.Substring(3),
           btnOnlineFrameworkRefresh.Name)

        Dim routeName As String = NameOf(btnOnlineFrameworkRefresh_Click).Replace("_Click", "")
        Dim paramsValue As String = BuildOnlineFrameworkAuditParams(0, 0)

        Try
            RefreshOnlineFrameworkDevices_Debug()

            Dim activeCount As Integer = 0
            Dim inactiveCount As Integer = 0

            GetOnlineFrameworkResultCountsForAudit(activeCount, inactiveCount)

            paramsValue = BuildOnlineFrameworkAuditParams(activeCount, inactiveCount)

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Refresh",
            routeName,
            paramsValue,
            "SUCCESS",
            ""
        )

        Catch ex As Exception
            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Refresh",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error refreshing online framework devices: " & ex.Message,
                        "Refresh Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function BuildOnlineFrameworkAuditParams(Optional activeCount As Integer = 0,
                                                 Optional inactiveCount As Integer = 0) As String
        Dim rabText As String = ""

        If cmbOnlineFrameworkRAB IsNot Nothing Then
            rabText = If(cmbOnlineFrameworkRAB.Text, "").Trim()
        End If

        Return "RAB=" & rabText &
           "; ActiveResult=" & activeCount.ToString() &
           "; InactiveResult=" & inactiveCount.ToString() &
           "; Result=" & (activeCount + inactiveCount).ToString()
    End Function

    Private Function GetOnlineFrameworkResultCountForAudit() As Integer
        Dim activeCount As Integer = 0
        Dim inactiveCount As Integer = 0

        If dvgOnlineFrameworkActive IsNot Nothing Then
            If TypeOf dvgOnlineFrameworkActive.DataSource Is DataTable Then
                activeCount = DirectCast(dvgOnlineFrameworkActive.DataSource, DataTable).Rows.Count
            ElseIf TypeOf dvgOnlineFrameworkActive.DataSource Is DataView Then
                activeCount = DirectCast(dvgOnlineFrameworkActive.DataSource, DataView).Count
            Else
                For Each row As DataGridViewRow In dvgOnlineFrameworkActive.Rows
                    If Not row.IsNewRow Then activeCount += 1
                Next
            End If
        End If

        If dvgOnlineFrameworkInactive IsNot Nothing Then
            If TypeOf dvgOnlineFrameworkInactive.DataSource Is DataTable Then
                inactiveCount = DirectCast(dvgOnlineFrameworkInactive.DataSource, DataTable).Rows.Count
            ElseIf TypeOf dvgOnlineFrameworkInactive.DataSource Is DataView Then
                inactiveCount = DirectCast(dvgOnlineFrameworkInactive.DataSource, DataView).Count
            Else
                For Each row As DataGridViewRow In dvgOnlineFrameworkInactive.Rows
                    If Not row.IsNewRow Then inactiveCount += 1
                Next
            End If
        End If

        Return activeCount + inactiveCount
    End Function

    Private Sub GetOnlineFrameworkResultCountsForAudit(ByRef activeCount As Integer,
                                                   ByRef inactiveCount As Integer)
        activeCount = 0
        inactiveCount = 0

        If dvgOnlineFrameworkActive IsNot Nothing Then
            If TypeOf dvgOnlineFrameworkActive.DataSource Is DataTable Then
                activeCount = DirectCast(dvgOnlineFrameworkActive.DataSource, DataTable).Rows.Count
            ElseIf TypeOf dvgOnlineFrameworkActive.DataSource Is DataView Then
                activeCount = DirectCast(dvgOnlineFrameworkActive.DataSource, DataView).Count
            Else
                For Each row As DataGridViewRow In dvgOnlineFrameworkActive.Rows
                    If Not row.IsNewRow Then activeCount += 1
                Next
            End If
        End If

        If dvgOnlineFrameworkInactive IsNot Nothing Then
            If TypeOf dvgOnlineFrameworkInactive.DataSource Is DataTable Then
                inactiveCount = DirectCast(dvgOnlineFrameworkInactive.DataSource, DataTable).Rows.Count
            ElseIf TypeOf dvgOnlineFrameworkInactive.DataSource Is DataView Then
                inactiveCount = DirectCast(dvgOnlineFrameworkInactive.DataSource, DataView).Count
            Else
                For Each row As DataGridViewRow In dvgOnlineFrameworkInactive.Rows
                    If Not row.IsNewRow Then inactiveCount += 1
                Next
            End If
        End If
    End Sub

    Private Sub RefreshOnlineFrameworkDevices_Debug()
        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Connection string is not set.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If cmbOnlineFrameworkRAB Is Nothing Then
            MessageBox.Show("cmbOnlineFrameworkRAB not found.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If dvgOnlineFrameworkActive Is Nothing Then
            MessageBox.Show("dvgOnlineFrameworkActive not found.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If dvgOnlineFrameworkInactive Is Nothing Then
            MessageBox.Show("dvgOnlineFrameworkInactive not found.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Try
            '--- branch from combobox (works for bound/unbound) ---
            Dim branch As String = ""

            If cmbOnlineFrameworkRAB.DataSource IsNot Nothing AndAlso
           Not String.IsNullOrWhiteSpace(cmbOnlineFrameworkRAB.ValueMember) Then
                branch = Convert.ToString(cmbOnlineFrameworkRAB.SelectedValue).Trim()
            Else
                branch = cmbOnlineFrameworkRAB.Text.Trim()
            End If

            ' "ALL" means no filter
            If branch.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then
                branch = ""
            End If

            Dim sql As String =
"SELECT 
    NDHostName,
    NDIPAddress AS IP,
    NDLastSeen,
    CASE 
        WHEN DATE(NDLastSeen) = CURDATE() THEN 'ACTIVE TODAY'
        ELSE 'INACTIVE TODAY'
    END AS Status
FROM main_nlrc_db.M_NLRCDevice2
WHERE (@Branch = '' OR UPPER(TRIM(NDBranch)) = UPPER(TRIM(@Branch)))
ORDER BY NDHostName ASC;"

            Dim rawDt As New DataTable()

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@Branch", MySqlDbType.VarChar).Value = branch

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(rawDt)
                End Using
            End Using

            '------------------------------------------
            ' Build separate display tables
            '------------------------------------------
            Dim activeDt As New DataTable()
            activeDt.Columns.Add("ACTIVE TODAY", GetType(String))
            activeDt.Columns.Add("IP", GetType(String))
            activeDt.Columns.Add("Last Seen", GetType(String))

            Dim inactiveDt As New DataTable()
            inactiveDt.Columns.Add("INACTIVE TODAY", GetType(String))
            inactiveDt.Columns.Add("IP", GetType(String))
            inactiveDt.Columns.Add("Last Seen", GetType(String))

            For Each row As DataRow In rawDt.Rows
                Dim hostName As String = If(row("NDHostName") Is DBNull.Value, "", row("NDHostName").ToString().Trim())
                Dim ipAddress As String = If(row("IP") Is DBNull.Value, "", row("IP").ToString().Trim())
                Dim lastSeenText As String = ""
                Dim status As String = If(row("Status") Is DBNull.Value, "", row("Status").ToString().Trim().ToUpper())

                If row("NDLastSeen") IsNot DBNull.Value Then
                    Dim dtLastSeen As DateTime
                    If DateTime.TryParse(row("NDLastSeen").ToString(), dtLastSeen) Then
                        lastSeenText = dtLastSeen.ToString("yyyy-MM-dd hh:mm:ss tt")
                    Else
                        lastSeenText = row("NDLastSeen").ToString().Trim()
                    End If
                End If

                If hostName = "" Then Continue For

                If status = "ACTIVE TODAY" Then
                    activeDt.Rows.Add(hostName, ipAddress, lastSeenText)
                ElseIf status = "INACTIVE TODAY" Then
                    inactiveDt.Rows.Add(hostName, ipAddress, lastSeenText)
                End If
            Next

            '------------------------------------------
            ' Bind ACTIVE grid
            '------------------------------------------
            dvgOnlineFrameworkActive.DataSource = Nothing
            dvgOnlineFrameworkActive.AutoGenerateColumns = True
            dvgOnlineFrameworkActive.DataSource = activeDt
            dvgOnlineFrameworkActive.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            dvgOnlineFrameworkActive.ReadOnly = True
            dvgOnlineFrameworkActive.AllowUserToAddRows = False
            dvgOnlineFrameworkActive.AllowUserToDeleteRows = False
            dvgOnlineFrameworkActive.SelectionMode = DataGridViewSelectionMode.CellSelect
            dvgOnlineFrameworkActive.MultiSelect = True
            dvgOnlineFrameworkActive.ClearSelection()

            '------------------------------------------
            ' Bind INACTIVE grid
            '------------------------------------------
            dvgOnlineFrameworkInactive.DataSource = Nothing
            dvgOnlineFrameworkInactive.AutoGenerateColumns = True
            dvgOnlineFrameworkInactive.DataSource = inactiveDt
            dvgOnlineFrameworkInactive.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            dvgOnlineFrameworkInactive.ReadOnly = True
            dvgOnlineFrameworkInactive.AllowUserToAddRows = False
            dvgOnlineFrameworkInactive.AllowUserToDeleteRows = False
            dvgOnlineFrameworkInactive.SelectionMode = DataGridViewSelectionMode.CellSelect
            dvgOnlineFrameworkInactive.MultiSelect = True
            dvgOnlineFrameworkInactive.ClearSelection()

            If activeDt.Rows.Count = 0 AndAlso inactiveDt.Rows.Count = 0 Then
                MessageBox.Show("Query returned 0 rows. Verify Branch / Database.", "No Data",
                            MessageBoxButtons.OK, MessageBoxIcon.Information)
            End If

        Catch ex As Exception
            MessageBox.Show("Error refreshing Online Framework devices: " & ex.Message,
                        "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub btnOnlineFrameoworkRABCount_Click(sender As Object, e As EventArgs) Handles btnOnlineFrameoworkRABCount.Click
        ShowOnlineFrameworkRABCounts()
    End Sub

    Private Sub ShowOnlineFrameworkRABCounts()
        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Connection string is not set.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim sql As String =
"SELECT
    TRIM(NDBranch) AS `RAB`,
    SUM(CASE WHEN DATE(NDLastSeen) = CURDATE() THEN 1 ELSE 0 END) AS `Active Today`,
    SUM(CASE WHEN DATE(NDLastSeen) = CURDATE() THEN 0 ELSE 1 END) AS `Inactive Today`
FROM main_nlrc_db.M_NLRCDevice2
WHERE IFNULL(TRIM(NDBranch), '') <> ''
GROUP BY TRIM(NDBranch)
ORDER BY TRIM(NDBranch) ASC;"

        Try
            Dim dt As New DataTable()

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using
            End Using

            Dim frm As New Form()
            frm.Text = "Online Framework RAB Count"
            frm.StartPosition = FormStartPosition.CenterParent
            frm.Size = New Size(700, 500)
            frm.MinimumSize = New Size(600, 400)

            Dim lblInfo As New Label()
            lblInfo.AutoSize = False
            lblInfo.Dock = DockStyle.Top
            lblInfo.Height = 45
            lblInfo.Padding = New Padding(10)
            lblInfo.Font = New Font("Tahoma", 9.0F, FontStyle.Regular)
            lblInfo.Text = "Counts of Active Today and Inactive Today per RAB"

            Dim dgv As New DataGridView()
            dgv.Name = "dvgOnlineFrameworkRABCount"
            dgv.Dock = DockStyle.Fill
            dgv.ReadOnly = True
            dgv.AllowUserToAddRows = False
            dgv.AllowUserToDeleteRows = False
            dgv.RowHeadersVisible = False
            dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect
            dgv.MultiSelect = False
            dgv.AutoGenerateColumns = True
            dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            dgv.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            dgv.DataSource = dt
            dgv.Font = New Font("Tahoma", 9.0F, FontStyle.Regular)
            dgv.ColumnHeadersDefaultCellStyle.Font = New Font("Tahoma", 9.0F, FontStyle.Bold)

            Dim pnlBottom As New Panel()
            pnlBottom.Dock = DockStyle.Bottom
            pnlBottom.Height = 50

            Dim btnClose As New System.Windows.Forms.Button()
            btnClose.Text = "Close"
            btnClose.Width = 100
            btnClose.Height = 30
            btnClose.Left = frm.ClientSize.Width - 120
            btnClose.Top = 10
            btnClose.Anchor = AnchorStyles.Top Or AnchorStyles.Right
            btnClose.Font = New Font("Tahoma", 9.0F, FontStyle.Regular)
            AddHandler btnClose.Click, Sub(s, e2) frm.Close()

            pnlBottom.Controls.Add(btnClose)

            frm.Controls.Add(dgv)
            frm.Controls.Add(lblInfo)
            frm.Controls.Add(pnlBottom)

            frm.ShowDialog(Me)

        Catch ex As Exception
            MessageBox.Show("Error loading Online Framework RAB counts: " & ex.Message,
                    "Database Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Sub
    Private Sub dvgOnlineFramework_CellMouseEnter(sender As Object, e As DataGridViewCellEventArgs) Handles dvgOnlineFrameworkActive.CellMouseEnter
        If e.RowIndex >= 0 AndAlso e.ColumnIndex >= 0 Then
            dvgOnlineFrameworkActive.Cursor = Cursors.Hand
        Else
            dvgOnlineFrameworkActive.Cursor = Cursors.Default
        End If
    End Sub

    Private Sub dvgOnlineFramework_CellMouseLeave(sender As Object, e As DataGridViewCellEventArgs) Handles dvgOnlineFrameworkActive.CellMouseLeave
        dvgOnlineFrameworkActive.Cursor = Cursors.Default
    End Sub

    Private Sub ShowOnlineFrameworkDeviceDetails(hostName As String)
        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Connection string is not set.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If String.IsNullOrWhiteSpace(hostName) Then
            MessageBox.Show("Host name is empty.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Try
            Dim sql As String =
"SELECT 
    NDHostName,
    NDIPAddress AS IP,
    NDPhysicalAddress AS MAC,
    NDLastSeen,
    CASE 
        WHEN DATE(NDLastSeen) = CURDATE() THEN 'ACTIVE TODAY'
        ELSE 'INACTIVE TODAY'
    END AS Status
FROM main_nlrc_db.M_NLRCDevice2
WHERE TRIM(NDHostName) = TRIM(@HostName)
LIMIT 1;"

            Dim dt As New DataTable()

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@HostName", MySqlDbType.VarChar).Value = hostName

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using
            End Using

            If dt.Rows.Count = 0 Then
                MessageBox.Show("No details found for host: " & hostName,
                            "No Data",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information)
                Exit Sub
            End If

            Dim row As DataRow = dt.Rows(0)

            Dim frm As New Form()
            frm.Text = "Device Details"
            frm.StartPosition = FormStartPosition.CenterParent
            frm.Size = New Size(420, 260)
            frm.FormBorderStyle = FormBorderStyle.FixedDialog
            frm.MaximizeBox = False
            frm.MinimizeBox = False

            Dim lblHost As New Label()
            lblHost.AutoSize = True
            lblHost.Location = New Point(20, 20)
            lblHost.Font = New Font("Segoe UI", 10, FontStyle.Bold)
            lblHost.Text = "NSOC: " & If(row("NDHostName") Is DBNull.Value, "", row("NDHostName").ToString())

            Dim lblIP As New Label()
            lblIP.AutoSize = True
            lblIP.Location = New Point(20, 60)
            lblIP.Font = New Font("Segoe UI", 10, FontStyle.Regular)
            lblIP.Text = "IP: " & If(row("IP") Is DBNull.Value, "", row("IP").ToString())

            Dim lblMAC As New Label()
            lblMAC.AutoSize = True
            lblMAC.Location = New Point(20, 95)
            lblMAC.Font = New Font("Segoe UI", 10, FontStyle.Regular)
            lblMAC.Text = "MAC: " & If(row("MAC") Is DBNull.Value, "", row("MAC").ToString())

            Dim lblStatus As New Label()
            lblStatus.AutoSize = True
            lblStatus.Location = New Point(20, 130)
            lblStatus.Font = New Font("Segoe UI", 10, FontStyle.Regular)
            lblStatus.Text = "Status: " & If(row("Status") Is DBNull.Value, "", row("Status").ToString())

            Dim lblLastSeen As New Label()
            lblLastSeen.AutoSize = True
            lblLastSeen.Location = New Point(20, 165)
            lblLastSeen.Font = New Font("Segoe UI", 10, FontStyle.Regular)
            lblLastSeen.Text = "Last Seen: " &
            If(row("NDLastSeen") Is DBNull.Value,
               "",
               Convert.ToDateTime(row("NDLastSeen")).ToString("yyyy-MM-dd HH:mm:ss"))

            Dim btnClose As New WFButton()
            btnClose.Text = "Close"
            btnClose.Size = New Size(90, 30)
            btnClose.Location = New Point(290, 180)
            btnClose.Tag = frm
            AddHandler btnClose.Click, AddressOf CloseDeviceDetailsForm

            frm.Controls.Add(lblHost)
            frm.Controls.Add(lblIP)
            frm.Controls.Add(lblMAC)
            frm.Controls.Add(lblStatus)
            frm.Controls.Add(lblLastSeen)
            frm.Controls.Add(btnClose)

            frm.ShowDialog(Me)

        Catch ex As Exception
            MessageBox.Show("Error loading device details: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub
    Private Sub CloseDeviceDetailsForm(sender As Object, e As EventArgs)
        'VALIDATION
        Dim btn As System.Windows.Forms.Button = TryCast(sender, System.Windows.Forms.Button)
        If btn Is Nothing Then Exit Sub

        Dim popup As Form = TryCast(btn.Tag, Form)
        If popup Is Nothing Then Exit Sub

        popup.Close()
    End Sub
    Private Sub dvgOnlineFramework_CellClick(sender As Object, e As DataGridViewCellEventArgs) _
    Handles dvgOnlineFrameworkActive.CellClick, dvgOnlineFrameworkInactive.CellClick

        Try
            'VALIDATION
            If e Is Nothing Then Exit Sub
            If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

            Dim dgv As DataGridView = TryCast(sender, DataGridView)
            If dgv Is Nothing Then Exit Sub
            If dgv.Rows.Count = 0 Then Exit Sub
            If e.RowIndex >= dgv.Rows.Count Then Exit Sub
            If e.ColumnIndex >= dgv.Columns.Count Then Exit Sub

            Dim clickedValue As Object = dgv.Rows(e.RowIndex).Cells(e.ColumnIndex).Value
            If clickedValue Is Nothing OrElse clickedValue Is DBNull.Value Then Exit Sub

            Dim hostName As String = clickedValue.ToString().Trim()
            If String.IsNullOrWhiteSpace(hostName) Then Exit Sub

            ShowOnlineFrameworkDeviceDetails(hostName)

        Catch ex As Exception
            MessageBox.Show("Error opening device details: " & ex.Message,
                    "Online Framework",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Sub
    Private Async Sub btnCaseRFASearch_Click(sender As Object, e As EventArgs) Handles btnCaseRFASearch.Click
        Dim controllerName As String =
        If(btnCaseRFASearch.Name.StartsWith("btn"),
           btnCaseRFASearch.Name.Substring(3),
           btnCaseRFASearch.Name)

        Dim routeName As String = btnCaseRFASearch.Name
        Dim paramsValue As String = BuildCaseRFAAuditParams(0)

        Try
            ' VALIDATION: controls
            If dtpCaseRFAFROM Is Nothing OrElse dtpCaseRFATO Is Nothing Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "Date pickers are missing (dtpCaseRFAFROM/dtpCaseRFATO)."
            )

                MessageBox.Show("Date pickers are missing (dtpCaseRFAFROM/dtpCaseRFATO).",
                    "Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
                Exit Sub
            End If

            If cmbCaseRFARAB Is Nothing Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "cmbCaseRFARAB was not found."
            )

                MessageBox.Show("cmbCaseRFARAB was not found.",
                    "Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
                Exit Sub
            End If

            If rbCaseRFACase Is Nothing OrElse rbCaseRFARFA Is Nothing Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "Radio buttons are missing (rbCaseRFACase/rbCaseRFARFA)."
            )

                MessageBox.Show("Radio buttons are missing (rbCaseRFACase/rbCaseRFARFA).",
                    "Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
                Exit Sub
            End If

            If rbCaseRFARFA.Checked Then
                routeName = rbCaseRFARFA.Name & " / " & btnCaseRFASearch.Name
            ElseIf rbCaseRFACase.Checked Then
                routeName = rbCaseRFACase.Name & " / " & btnCaseRFASearch.Name
            Else
                routeName = btnCaseRFASearch.Name
            End If

            If dgvCaseRFA Is Nothing Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "dgvCaseRFA was not found."
            )

                MessageBox.Show("dgvCaseRFA was not found.",
                    "Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
                Exit Sub
            End If

            If _caseRfaLoader Is Nothing Then
                Throw New Exception("Case/RFA loader is not initialized.")
            End If

            If _caseRfaLoader.IsLoading Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "Case/RFA loader is still loading."
            )

                Exit Sub
            End If

            _caseRfaLoader.Reset()

            Dim dateFrom As DateTime = dtpCaseRFAFROM.Value.Date
            Dim dateTo As DateTime = dtpCaseRFATO.Value.Date

            If dateTo < dateFrom Then
                paramsValue = BuildCaseRFAAuditParams(0)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "The TO date cannot be earlier than the FROM date."
            )

                MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                    "Invalid Date Range",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
                Exit Sub
            End If

            Dim dateExclusive As DateTime = dateTo.AddDays(1)

            Dim orgCode As String = ""
            If cmbCaseRFARAB.SelectedValue IsNot Nothing Then
                orgCode = Convert.ToString(cmbCaseRFARAB.SelectedValue).Trim()
            ElseIf cmbCaseRFARAB.Text IsNot Nothing Then
                orgCode = cmbCaseRFARAB.Text.Trim()
            End If

            If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then
                orgCode = ""
            End If

            Dim caseType As String

            If rbCaseRFARFA.Checked Then
                caseType = "RFA"
                routeName = rbCaseRFARFA.Name & " / " & btnCaseRFASearch.Name
            ElseIf rbCaseRFACase.Checked Then
                caseType = "CASE"
                routeName = rbCaseRFACase.Name & " / " & btnCaseRFASearch.Name
            Else
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                BuildCaseRFAAuditParams(0),
                "FAILED",
                "Please select either CASE or RFA."
            )

                MessageBox.Show("Please select either CASE or RFA.",
                    "No Selection",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information)
                Exit Sub
            End If

            Dim dtFinal As DataTable = Await Task.Run(Function()
                                                          Return GetCaseRfaRaw(caseType, dateFrom, dateExclusive, orgCode)
                                                      End Function)

            _caseRfaLoader.Start(dtFinal, $"Loading {caseType} raw data...")

            paramsValue = BuildCaseRFAAuditParams(dtFinal.Rows.Count)

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "SUCCESS",
            ""
        )

        Catch ex As Exception
            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            BuildCaseRFAAuditParams(0),
            "FAILED",
            ex.Message
        )

            MessageBox.Show(ex.Message, "Search Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function BuildCaseRFAAuditParams(Optional resultCount As Integer = 0) As String
        Dim dateFromText As String = ""
        Dim dateToText As String = ""
        Dim rabText As String = ""

        If dtpCaseRFAFROM IsNot Nothing Then
            dateFromText = dtpCaseRFAFROM.Value.ToString("yyyy-MM-dd")
        End If

        If dtpCaseRFATO IsNot Nothing Then
            dateToText = dtpCaseRFATO.Value.ToString("yyyy-MM-dd")
        End If

        If cmbCaseRFARAB IsNot Nothing Then
            rabText = If(cmbCaseRFARAB.Text, "").Trim()
        End If

        Return "DateFrom=" & dateFromText &
           "; DateTo=" & dateToText &
           "; RAB=" & rabText &
           "; Result=" & resultCount.ToString()
    End Function

    Private Function GetCaseRfaRaw(caseTypeCode As String,
                               dateFrom As DateTime,
                               dateExclusive As DateTime,
                               orgCode As String) As DataTable
        ' VALIDATION
        If String.IsNullOrWhiteSpace(caseTypeCode) Then
            Throw New ArgumentException("caseTypeCode is required.")
        End If
        If dateExclusive <= dateFrom Then
            Throw New ArgumentException("dateExclusive must be greater than dateFrom.")
        End If

        Dim dt As New DataTable()

        Dim sql As String =
"SELECT
    d.docket_number AS `Docket number`,
    c.case_type_code AS `Case type`,
    c.employment_type_flag AS `Type of Employment`,
    pem.deploy_nature_code AS `Deploy Nature Code`,
    c.case_title AS `Case title`,
    d.org_code AS `Rab`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Date Filed`,
    DATE_FORMAT(c.filed_date, '%Y') AS `Year Filed`,
    DATE_FORMAT(c.filed_date, '%m') AS `Month Filed`,
    DATE_FORMAT(c.filed_date, '%d') AS `Day Filed`,
    IFNULL(dd.no_of_males, 0) AS `No of males benefitted`,
    IFNULL(dd.no_of_females, 0) AS `No of females benefitted`,
    (SELECT COUNT(party_id)
       FROM ects.case_parties
      WHERE case_id = c.case_id
        AND case_party_type LIKE 'P%') AS `Requesting Party count`,
    IFNULL(dd.date_disposed, 'Pending') AS `Date disposed`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`,
    dd.amount_awarded AS `Amount awarded`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IF(u.mname = '' OR u.mname IS NULL, '', u.mname))) AS `LA`,
    cac.actioni AS `Nature of case`
FROM ects.cases c
JOIN ects.dockets d ON d.docket_id = c.docket_id
JOIN ects_core.users u ON u.user_id = c.process_by
LEFT JOIN ects.case_parties cp ON cp.case_id = c.case_id
LEFT JOIN ects.party_employments pem ON pem.party_id = cp.party_id
LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition AS bb
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MaxDate
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) xm ON bb.docket_id = xm.docket_id
       AND bb.disposition_id = xm.MaxDate
) AS dd ON dd.docket_id = d.docket_id
LEFT JOIN ects.param_disposition_types pdt ON pdt.disposition_type_id = dd.disposition_type_id
LEFT JOIN (
    SELECT
        aaa.case_id,
        GROUP_CONCAT(DISTINCT IF(bbb.others_flag = 'Y',
            CONCAT(bbb.action_cause_name, ' - ', aaa.action_cause_others),
            bbb.action_cause_name
        ) SEPARATOR '|') AS actioni,
        aaa.action_cause_id
    FROM ects.case_action_causes AS aaa
    LEFT JOIN ects.param_action_causes AS bbb ON aaa.action_cause_id = bbb.action_cause_id
    GROUP BY aaa.case_id
) AS cac ON c.case_id = cac.case_id
WHERE
    c.process_by IS NOT NULL
    AND d.org_code IS NOT NULL
    AND d.docket_number IS NOT NULL
    AND c.case_type_code = @CaseTypeCode
    AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
    AND c.filed_date >= @DateFrom
    AND c.filed_date < @DateExclusive
    {RAB_MODULE_FILTER}
GROUP BY d.docket_id
ORDER BY c.filed_date ASC;"

        Dim orgFilter As String = If(orgCode, "").Trim()
        If orgFilter.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then
            orgFilter = ""
        End If
        orgFilter = orgFilter.ToUpperInvariant()

        Using con As New MySqlConnection(ms_connection2)
            con.Open()

            Using cmd As New MySqlCommand()
                cmd.Connection = con
                cmd.CommandTimeout = 0

                Dim allowedRABs As List(Of String) = GetAllowedRABsByModule()
                Dim rabModuleClause As String = ""
                AddRABListParameters(cmd, allowedRABs, rabModuleClause)

                sql = sql.Replace("{RAB_MODULE_FILTER}", rabModuleClause)
                cmd.CommandText = sql

                cmd.Parameters.Add("@CaseTypeCode", MySqlDbType.VarChar).Value = caseTypeCode.Trim().ToUpperInvariant()
                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateExclusive", MySqlDbType.DateTime).Value = dateExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgFilter

                Using da As New MySqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using
        End Using

        Return dt
    End Function
    Private Sub btnTicketingSystemGenerate_Click(sender As Object, e As EventArgs) Handles btnTicketingSystemGenerate.Click
        Dim controllerName As String =
        If(btnTicketingSystemGenerate.Name.StartsWith("btn"),
           btnTicketingSystemGenerate.Name.Substring(3),
           btnTicketingSystemGenerate.Name)

        Dim routeName As String = NameOf(btnTicketingSystemGenerate_Click).Replace("_Click", "")
        Dim paramsValue As String = BuildTicketingSystemAuditParams(0)

        Try
            If dtpTicketingSystemFROM Is Nothing OrElse dtpTicketingSystemTO Is Nothing Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Generate",
                routeName,
                paramsValue,
                "FAILED",
                "Date filter controls are not available."
            )

                MessageBox.Show("Date filter controls are not available.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            If dvgTicketingSystem Is Nothing Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Generate",
                routeName,
                paramsValue,
                "FAILED",
                "dvgTicketingSystem not found."
            )

                MessageBox.Show("dvgTicketingSystem not found.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim dateFrom As DateTime = dtpTicketingSystemFROM.Value.Date
            Dim dateTo As DateTime = dtpTicketingSystemTO.Value.Date

            If dateTo < dateFrom Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Generate",
                routeName,
                paramsValue,
                "FAILED",
                "The TO date cannot be earlier than the FROM date."
            )

                MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            LoadTicketingSystemByDate_MYSQL(dateFrom, dateTo)

            Dim resultCount As Integer = GetTicketingSystemResultCountForAudit()
            paramsValue = BuildTicketingSystemAuditParams(resultCount)

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Generate",
            routeName,
            paramsValue,
            "SUCCESS",
            ""
        )

        Catch ex As Exception
            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Generate",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading ticketing system data: " & ex.Message,
                    "Ticketing System",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function BuildTicketingSystemAuditParams(Optional resultCount As Integer = 0) As String
        Dim dateFromText As String = ""
        Dim dateToText As String = ""
        Dim statusText As String = ""

        If dtpTicketingSystemFROM IsNot Nothing Then
            dateFromText = dtpTicketingSystemFROM.Value.ToString("yyyy-MM-dd")
        End If

        If dtpTicketingSystemTO IsNot Nothing Then
            dateToText = dtpTicketingSystemTO.Value.ToString("yyyy-MM-dd")
        End If

        If cmbTicketingSystemStatus IsNot Nothing Then
            statusText = If(cmbTicketingSystemStatus.Text, "").Trim()
        End If

        Return "DateFrom=" & dateFromText &
           "; DateTo=" & dateToText &
           "; Status=" & statusText &
           "; Result=" & resultCount.ToString()
    End Function

    Private Function GetTicketingSystemResultCountForAudit() As Integer
        If dvgTicketingSystem Is Nothing Then Return 0

        If TypeOf dvgTicketingSystem.DataSource Is DataTable Then
            Return DirectCast(dvgTicketingSystem.DataSource, DataTable).Rows.Count
        End If

        If TypeOf dvgTicketingSystem.DataSource Is DataView Then
            Return DirectCast(dvgTicketingSystem.DataSource, DataView).Count
        End If

        Dim rowCount As Integer = 0

        For Each row As DataGridViewRow In dvgTicketingSystem.Rows
            If Not row.IsNewRow Then rowCount += 1
        Next

        Return rowCount
    End Function

    '========================================================
    ' MAIN LOADER
    '========================================================
    Private Sub LoadTicketingSystemByDate_MYSQL(dateFrom As DateTime, dateTo As DateTime)
        'VALIDATION
        If dvgTicketingSystem Is Nothing Then
            Throw New Exception("dvgTicketingSystem was not found.")
        End If

        If dtpTicketingSystemFROM Is Nothing OrElse dtpTicketingSystemTO Is Nothing Then
            Throw New Exception("Date picker controls were not found.")
        End If

        If cmbTicketingSystemStatus Is Nothing Then
            Throw New Exception("cmbTicketingSystemStatus was not found.")
        End If

        Dim fromDateOnly As DateTime = dateFrom.Date
        Dim toDateExclusive As DateTime = dateTo.Date.AddDays(1)

        If dateTo.Date < dateFrom.Date Then
            Throw New ArgumentException("'TO' date cannot be earlier than 'FROM' date.")
        End If

        Dim statusFilter As String = cmbTicketingSystemStatus.Text.Trim()

        'VALIDATION
        If String.IsNullOrWhiteSpace(statusFilter) Then
            statusFilter = "All"
        End If

        If statusFilter <> "All" AndAlso
       statusFilter <> "Called" AndAlso
       statusFilter <> "Not Called Yet" Then
            statusFilter = "All"
        End If

        Dim dt As DataTable = GetTicketingSystemData_MYSQL(fromDateOnly,
                                                       toDateExclusive,
                                                       "NCR",
                                                       statusFilter)

        dvgTicketingSystem.DataSource = Nothing
        dvgTicketingSystem.AutoGenerateColumns = True
        dvgTicketingSystem.DataSource = dt

        FormatTicketingSystemGrid()
    End Sub
    Private Function GetTicketingSystemData_MYSQL(dateFrom As DateTime,
                                              dateToExclusive As DateTime,
                                              branch As String,
                                              statusFilter As String) As DataTable
        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            Throw New Exception("MySQL connection string is empty.")
        End If

        If String.IsNullOrWhiteSpace(branch) Then
            Throw New ArgumentException("Branch is required.")
        End If

        statusFilter = If(statusFilter, "All").Trim()

        Dim sql As String =
"SELECT
    TicketNo AS 'Ticket Number',
    Type AS 'Ticket Type',
    Date,
    CASE
        WHEN Status = 1 THEN 'Called'
        WHEN Status = 0 THEN 'Not Called Yet'
        ELSE 'Unknown'
    END AS 'Status',
    Branch
FROM ticket_kiosk.TicketQ
WHERE Branch = @Branch
  AND Date >= @DateFrom
  AND Date < @DateTo
  AND (
        UPPER(@StatusFilter) = 'ALL'
        OR (UPPER(@StatusFilter) = 'CALLED' AND Status = 1)
        OR (UPPER(@StatusFilter) IN ('NOT CALLED YET', 'NOT CALLED YET ') AND Status = 0)
      )
ORDER BY Date DESC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2)
            Using cmd As New MySqlCommand(sql, conn)
                cmd.CommandTimeout = 6000
                cmd.Parameters.Add("@Branch", MySqlDbType.VarChar).Value = branch.Trim()
                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateTo", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@StatusFilter", MySqlDbType.VarChar).Value = statusFilter

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using
            End Using
        End Using

        Return dt
    End Function

    '========================================================
    ' GRID FORMAT
    '========================================================
    Private Sub FormatTicketingSystemGrid()
        'VALIDATION
        If dvgTicketingSystem Is Nothing Then Exit Sub
        If dvgTicketingSystem.Columns.Count = 0 Then Exit Sub

        With dvgTicketingSystem
            .AllowUserToAddRows = False
            .ReadOnly = True
            .SelectionMode = DataGridViewSelectionMode.FullRowSelect
            .MultiSelect = False
            .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill

            If .Columns.Contains("Date") Then
                .Columns("Date").DefaultCellStyle.Format = "yyyy-MM-dd HH:mm:ss"
            End If

            If .Columns.Contains("Ticket Number") Then
                .Columns("Ticket Number").HeaderText = "Ticket Number"
            End If

            If .Columns.Contains("Ticket Type") Then
                .Columns("Ticket Type").HeaderText = "Ticket Type"
            End If
        End With
    End Sub

    Private Sub btnLoginHistory_Click(sender As Object, e As EventArgs) Handles btnLoginHistory.Click
        NavigateTabWithAudit(
        btnLoginHistory,
        atpLoginHistory,
        NameOf(btnCaseFiling_Click).Replace("_Click", ""),
        "Login History"
    )
    End Sub
    Private Sub btnLoginHistoryGenerate_Click(sender As Object, e As EventArgs) Handles btnLoginHistoryGenerate.Click
        Dim controllerName As String =
        If(btnLoginHistoryGenerate.Name.StartsWith("btn"),
           btnLoginHistoryGenerate.Name.Substring(3),
           btnLoginHistoryGenerate.Name)

        Dim routeName As String = NameOf(btnLoginHistoryGenerate_Click).Replace("_Click", "")
        Dim paramsValue As String = BuildLoginHistoryAuditParams(0)

        Try
            If dtpLoginHistoryFROM Is Nothing OrElse dtpLoginHistoryTO Is Nothing Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Generate",
                routeName,
                paramsValue,
                "FAILED",
                "Date filter controls are not available."
            )

                MessageBox.Show("Date filter controls are not available.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim dateFrom As DateTime = dtpLoginHistoryFROM.Value.Date
            Dim dateTo As DateTime = dtpLoginHistoryTO.Value.Date

            If dateTo < dateFrom Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Generate",
                routeName,
                paramsValue,
                "FAILED",
                "The TO date cannot be earlier than the FROM date."
            )

                MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            LoadLoginHistory()

            Dim resultCount As Integer = GetLoginHistoryResultCountForAudit()
            paramsValue = BuildLoginHistoryAuditParams(resultCount)

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Generate",
            routeName,
            paramsValue,
            "SUCCESS",
            ""
        )

        Catch ex As Exception
            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Generate",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading login history: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function BuildLoginHistoryAuditParams(Optional resultCount As Integer = 0) As String
        Dim dateFromText As String = ""
        Dim dateToText As String = ""

        If dtpLoginHistoryFROM IsNot Nothing Then
            dateFromText = dtpLoginHistoryFROM.Value.ToString("yyyy-MM-dd")
        End If

        If dtpLoginHistoryTO IsNot Nothing Then
            dateToText = dtpLoginHistoryTO.Value.ToString("yyyy-MM-dd")
        End If

        Return "DateFrom=" & dateFromText &
           "; DateTo=" & dateToText &
           "; Result=" & resultCount.ToString()
    End Function

    Private Function GetLoginHistoryResultCountForAudit() As Integer
        If dgvLoginHistory Is Nothing Then Return 0

        If TypeOf dgvLoginHistory.DataSource Is DataTable Then
            Return DirectCast(dgvLoginHistory.DataSource, DataTable).Rows.Count
        End If

        If TypeOf dgvLoginHistory.DataSource Is DataView Then
            Return DirectCast(dgvLoginHistory.DataSource, DataView).Count
        End If

        Dim rowCount As Integer = 0

        For Each row As DataGridViewRow In dgvLoginHistory.Rows
            If Not row.IsNewRow Then rowCount += 1
        Next

        Return rowCount
    End Function

    Private Sub LoadLoginHistory()
        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Connection string is not set.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If dgvLoginHistory Is Nothing Then
            MessageBox.Show("dgvLoginHistory not found.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If dtpLoginHistoryFROM Is Nothing OrElse dtpLoginHistoryTO Is Nothing Then
            MessageBox.Show("Date filters are not available.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim dateFrom As Date = dtpLoginHistoryFROM.Value.Date
        Dim dateTo As Date = dtpLoginHistoryTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The TO date must be greater than or equal to the FROM date.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim dateToNext As Date = dateTo.AddDays(1)

        Dim sql As String =
"SELECT host_name AS 'PC Name', " &
"       username AS 'Username', " &
"       login_type AS 'Login Type', " &
"       login_date AS 'Date' " &
"FROM main_nlrc_db.mis_audit_login " &
"WHERE login_date >= @dateFrom " &
"  AND login_date < @dateToNext " &
"ORDER BY login_date DESC;"

        Try
            Dim dt As New DataTable()

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn),
              da As New MySqlDataAdapter(cmd)

                cmd.Parameters.Add("@dateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@dateToNext", MySqlDbType.DateTime).Value = dateToNext

                conn.Open()
                da.Fill(dt)
            End Using

            dgvLoginHistory.DataSource = Nothing
            dgvLoginHistory.AutoGenerateColumns = True
            dgvLoginHistory.DataSource = dt
            dgvLoginHistory.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            dgvLoginHistory.ClearSelection()

        Catch ex As Exception
            MessageBox.Show("Error loading login history: " & ex.Message, "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function GetAllowedRABsByModule() As List(Of String)
        Dim result As New List(Of String)

        If IsMINUser() Then
            result.AddRange(New String() {"NCR", "CO"})
        ElseIf IsMILUser() Then
            result.AddRange(New String() {
            "CAR", "RABI", "SRABI", "RABII", "RABIII", "RABIII-SO",
            "RABIV", "RABIV-BA", "RABIV-RI", "SRABIV", "RABV", "SRABV"
        })
        ElseIf IsMIVUser() Then
            result.AddRange(New String() {
            "RABVI", "SRABVI", "SRABVIA", "RABVII", "RABVII-EXT",
            "NIRAB", "SNIRAB", "SRABVII", "RABVIII"
        })
        ElseIf IsMIMUser() Then
            result.AddRange(New String() {
            "RABIX", "SRABIX", "RABX", "RABX-BUK", "SRABX",
            "RABXI", "RABXI-DC", "RABXI-TC",
            "RABXII", "RABXII-KD", "SRABXII", "SRABXIIC", "RABXIII"
        })
        End If

        Return result
    End Function

    Private Sub AddRABListParameters(cmd As MySqlCommand, allowedRABs As List(Of String), ByRef rabClause As String)
        rabClause = ""

        If allowedRABs Is Nothing OrElse allowedRABs.Count = 0 Then Exit Sub

        Dim paramNames As New List(Of String)

        For i As Integer = 0 To allowedRABs.Count - 1
            Dim pName As String = "@AllowedRAB" & i.ToString()
            paramNames.Add(pName)
            cmd.Parameters.Add(pName, MySqlDbType.VarChar).Value = allowedRABs(i).Trim().ToUpperInvariant()
        Next

        rabClause = " AND UPPER(TRIM(d.org_code)) IN (" & String.Join(",", paramNames) & ") "
    End Sub

    Private Sub AddRABListParametersForField(cmd As MySqlCommand,
                                         allowedRABs As List(Of String),
                                         ByRef rabClause As String,
                                         fieldName As String,
                                         suffix As String)
        rabClause = ""

        If allowedRABs Is Nothing OrElse allowedRABs.Count = 0 Then Exit Sub
        If String.IsNullOrWhiteSpace(fieldName) Then Exit Sub

        Dim paramNames As New List(Of String)

        For i As Integer = 0 To allowedRABs.Count - 1
            Dim pName As String = "@AllowedRAB" & suffix & i.ToString()
            paramNames.Add(pName)
            cmd.Parameters.Add(pName, MySqlDbType.VarChar).Value = allowedRABs(i).Trim().ToUpperInvariant()
        Next

        rabClause = " AND UPPER(TRIM(" & fieldName & ")) IN (" & String.Join(",", paramNames) & ") "
    End Sub

    Private Sub AddRABListParametersForAlias(cmd As MySqlCommand,
                                         allowedRABs As List(Of String),
                                         ByRef rabClause As String,
                                         fieldName As String)
        rabClause = ""

        If allowedRABs Is Nothing OrElse allowedRABs.Count = 0 Then Exit Sub
        If String.IsNullOrWhiteSpace(fieldName) Then Exit Sub

        Dim paramNames As New List(Of String)

        For i As Integer = 0 To allowedRABs.Count - 1
            Dim pName As String = "@AllowedRAB" & i.ToString()
            paramNames.Add(pName)
            cmd.Parameters.Add(pName, MySqlDbType.VarChar).Value = allowedRABs(i).Trim().ToUpperInvariant()
        Next

        rabClause = " AND UPPER(TRIM(" & fieldName & ")) IN (" & String.Join(",", paramNames) & ") "
    End Sub

    Private Sub btnDocketSearch_Click(sender As Object, e As EventArgs) Handles btnDocketSearch.Click
        Dim controllerName As String =
        If(btnDocketSearch.Name.StartsWith("btn"),
           btnDocketSearch.Name.Substring(3),
           btnDocketSearch.Name)

        Try
            Dim errorMessage As String = ""
            Dim isSuccess As Boolean = LoadDocketSearchResult(errorMessage)

            If isSuccess Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                NameOf(btnDocketSearch_Click).Replace("_Click", ""),
                "Keyword=" & If(tbDocketSearchDocketNumber.Text, "").Trim(),
                "SUCCESS",
                ""
            )
            Else
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                NameOf(btnDocketSearch_Click).Replace("_Click", ""),
                "Keyword=" & If(tbDocketSearchDocketNumber.Text, "").Trim(),
                "FAILED",
                errorMessage
            )
            End If

        Catch ex As Exception
            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            NameOf(btnDocketSearch_Click).Replace("_Click", ""),
            "Keyword=" & If(tbDocketSearchDocketNumber.Text, "").Trim(),
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading docket search result: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub InsertNetAuditTrail(moduleName As String,
                                controllerName As String,
                                actionName As String,
                                routeValue As String,
                                paramsValue As String,
                                statusValue As String,
                                Optional errorMessageValue As String = "")

        Dim sql As String =
"INSERT INTO test_main_nlrc_db.net_audit_trail
(
    system_code,
    environment,
    user_id,
    `datetime`,
    module,
    controller,
    action,
    route,
    params,
    method,
    user_agent,
    status,
    error_message
)
VALUES
(
    @system_code,
    @environment,
    @user_id,
    NOW(),
    @module,
    @controller,
    @action,
    @route,
    @params,
    @method,
    @user_agent,
    @status,
    @error_message
);"

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            Dim envValue As String = If(My.Settings.Environment, "").Trim().ToUpper()

            cmd.Parameters.Add("@system_code", MySqlDbType.VarChar).Value = "MIS"
            cmd.Parameters.Add("@environment", MySqlDbType.VarChar).Value = envValue
            cmd.Parameters.Add("@user_id", MySqlDbType.Int32).Value = AppSession.Pointer
            cmd.Parameters.Add("@module", MySqlDbType.VarChar).Value = moduleName
            cmd.Parameters.Add("@controller", MySqlDbType.VarChar).Value = controllerName
            cmd.Parameters.Add("@action", MySqlDbType.VarChar).Value = actionName
            cmd.Parameters.Add("@route", MySqlDbType.VarChar).Value = routeValue
            cmd.Parameters.Add("@params", MySqlDbType.Text).Value = paramsValue
            cmd.Parameters.Add("@method", MySqlDbType.VarChar).Value = "WINFORMS"
            cmd.Parameters.Add("@user_agent", MySqlDbType.VarChar).Value = Environment.MachineName
            cmd.Parameters.Add("@status", MySqlDbType.VarChar).Value = statusValue
            cmd.Parameters.Add("@error_message", MySqlDbType.VarChar).Value = If(errorMessageValue, "")

            conn.Open()
            cmd.ExecuteNonQuery()
        End Using
    End Sub

    Private Function LoadDocketSearchResult(ByRef errorMessage As String) As Boolean
        errorMessage = ""

        ' --- validation ---
        If dvgDocketSearch Is Nothing Then
            errorMessage = "Docket search grid is not initialized."
            MessageBox.Show(errorMessage,
                        "Initialization Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Return False
        End If

        If tbDocketSearchDocketNumber Is Nothing Then
            errorMessage = "Docket number textbox is not initialized."
            MessageBox.Show(errorMessage,
                        "Initialization Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Return False
        End If

        If String.IsNullOrWhiteSpace(ms_connection2) Then
            errorMessage = "Database connection string is missing."
            MessageBox.Show(errorMessage,
                        "Connection Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Return False
        End If

        Dim docketNumber As String = tbDocketSearchDocketNumber.Text.Trim()

        If String.IsNullOrWhiteSpace(docketNumber) Then
            errorMessage = "Please enter a docket number."
            MessageBox.Show(errorMessage,
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
            tbDocketSearchDocketNumber.Focus()
            Return False
        End If

        ' Clear old data
        If dvgDocketSearch.DataSource IsNot Nothing Then dvgDocketSearch.DataSource = Nothing
        dvgDocketSearch.Rows.Clear()
        dvgDocketSearch.Columns.Clear()

        Dim sql As String =
"SELECT
    d.docket_number AS `Docket Number`,
    c.case_type_code AS `Case Type`,
    c.case_title AS `Case Title`,
    d.org_code AS `RAB`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Date Filed`,
    DATE_FORMAT(c.filed_date, '%Y') AS `Year Filed`,
    DATE_FORMAT(c.filed_date, '%m') AS `Month Filed`,
    DATE_FORMAT(c.filed_date, '%d') AS `Day Filed`,
    IFNULL(dd.no_of_males, 0) AS `No of Males Benefitted`,
    IFNULL(dd.no_of_females, 0) AS `No of Females Benefitted`,
    IFNULL(DATE_FORMAT(dd.date_disposed, '%Y-%m-%d %H:%i:%s'), 'Pending') AS `Date Disposed`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition Type`,
    IFNULL(dd.amount_awarded, 0) AS `Amount Awarded`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IF(u.mname = '' OR u.mname IS NULL, '', u.mname))) AS `LA`
FROM ects.cases c
INNER JOIN ects.dockets d
    ON d.docket_id = c.docket_id
LEFT JOIN (
    SELECT x1.*
    FROM ects.docket_disposition x1
    INNER JOIN (
        SELECT docket_id, MAX(disposition_id) AS max_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x2
        ON x2.docket_id = x1.docket_id
       AND x2.max_id = x1.disposition_id
) dd
    ON dd.docket_id = d.docket_id
LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id
LEFT JOIN ects_core.users u
    ON u.user_id = c.process_by
WHERE d.docket_number = @DocketNumber
LIMIT 1;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()
                cmd.Parameters.Add("@DocketNumber", MySqlDbType.VarChar).Value = docketNumber

                Dim dt As New DataTable()

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                If dt.Rows.Count = 0 Then
                    errorMessage = "No record found for the entered docket number."

                    MessageBox.Show(errorMessage,
                                "No Results",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Information)

                    Return False
                End If

                Dim transposed As DataTable = TransposeSingleRowToVertical(dt)

                dvgDocketSearch.DataSource = Nothing
                dvgDocketSearch.AutoGenerateColumns = True
                dvgDocketSearch.DataSource = transposed

                dvgDocketSearch.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgDocketSearch.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
                dvgDocketSearch.ReadOnly = True
                dvgDocketSearch.AllowUserToAddRows = False
                dvgDocketSearch.AllowUserToDeleteRows = False
                dvgDocketSearch.AllowUserToResizeRows = False
                dvgDocketSearch.RowHeadersVisible = False
                dvgDocketSearch.SelectionMode = DataGridViewSelectionMode.CellSelect
                dvgDocketSearch.MultiSelect = True

                If dvgDocketSearch.Columns.Contains("Field") Then
                    dvgDocketSearch.Columns("Field").HeaderText = "Field"
                    dvgDocketSearch.Columns("Field").ReadOnly = True
                End If

                If dvgDocketSearch.Columns.Contains("Value") Then
                    dvgDocketSearch.Columns("Value").HeaderText = "Value"
                    dvgDocketSearch.Columns("Value").ReadOnly = True
                    dvgDocketSearch.Columns("Value").AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
                End If
            End Using

            Return True

        Catch ex As MySqlException
            errorMessage = ex.Message

            MessageBox.Show("MySQL error while searching docket: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)

            Return False

        Catch ex As Exception
            errorMessage = ex.Message

            MessageBox.Show("Error while searching docket: " & ex.Message,
                        "Application Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)

            Return False
        End Try
    End Function

    Private Function TransposeSingleRowToVertical(source As DataTable) As DataTable
        Dim result As New DataTable()
        result.Columns.Add("Field", GetType(String))
        result.Columns.Add("Value", GetType(String))

        If source Is Nothing Then Return result
        If source.Rows.Count = 0 Then Return result

        Dim row As DataRow = source.Rows(0)

        For Each col As DataColumn In source.Columns
            Dim valueText As String = ""

            If row(col) IsNot DBNull.Value AndAlso row(col) IsNot Nothing Then
                If col.ColumnName.Equals("Amount Awarded", StringComparison.OrdinalIgnoreCase) Then
                    Dim amount As Decimal
                    If Decimal.TryParse(row(col).ToString(), amount) Then
                        valueText = amount.ToString("N2")
                    Else
                        valueText = row(col).ToString()
                    End If
                Else
                    valueText = row(col).ToString()
                End If
            End If

            result.Rows.Add(col.ColumnName, valueText)
        Next

        Return result
    End Function

    Private Sub btnSummaryReportSearch_Click(sender As Object, e As EventArgs) Handles btnSummaryReportSearch.Click
        Dim controllerName As String =
        If(btnSummaryReportSearch.Name.StartsWith("btn"),
           btnSummaryReportSearch.Name.Substring(3),
           btnSummaryReportSearch.Name)

        Dim routeName As String = btnSummaryReportSearch.Name
        Dim paramsValue As String = BuildSummaryReportAuditParams(0)

        Try
            If dtpSummaryReportFROM.Value.Date > dtpSummaryReportTO.Value.Date Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "FAILED",
                "The FROM date cannot be later than the TO date."
            )

                MessageBox.Show("The FROM date cannot be later than the TO date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            If rbSummaryReportUpdated IsNot Nothing AndAlso rbSummaryReportUpdated.Checked Then
                routeName = rbSummaryReportUpdated.Name & " / " & btnSummaryReportSearch.Name

                LoadSummaryReportUpdated()

                Dim resultCount As Integer = GetSummaryReportResultCountForAudit()
                paramsValue = BuildSummaryReportAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbSummaryReportScheduled IsNot Nothing AndAlso rbSummaryReportScheduled.Checked Then
                routeName = rbSummaryReportScheduled.Name & " / " & btnSummaryReportSearch.Name

                LoadSummaryReportScheduled()

                Dim resultCount As Integer = GetSummaryReportResultCountForAudit()
                paramsValue = BuildSummaryReportAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbSummaryReportMailed IsNot Nothing AndAlso rbSummaryReportMailed.Checked Then
                routeName = rbSummaryReportMailed.Name & " / " & btnSummaryReportSearch.Name

                LoadSummaryReportMailed()

                Dim resultCount As Integer = GetSummaryReportResultCountForAudit()
                paramsValue = BuildSummaryReportAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbSummaryReportFinality IsNot Nothing AndAlso rbSummaryReportFinality.Checked Then
                routeName = rbSummaryReportFinality.Name & " / " & btnSummaryReportSearch.Name

                LoadSummaryReportFinality()

                Dim resultCount As Integer = GetSummaryReportResultCountForAudit()
                paramsValue = BuildSummaryReportAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbSummaryReportDelayed IsNot Nothing AndAlso rbSummaryReportDelayed.Checked Then
                routeName = rbSummaryReportDelayed.Name & " / " & btnSummaryReportSearch.Name

                LoadSummaryReportDelayed()

                Dim resultCount As Integer = GetSummaryReportResultCountForAudit()
                paramsValue = BuildSummaryReportAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbSummaryReportRealtime IsNot Nothing AndAlso rbSummaryReportRealtime.Checked Then
                routeName = rbSummaryReportRealtime.Name & " / " & btnSummaryReportSearch.Name

                LoadSummaryReportRealtime()

                Dim resultCount As Integer = GetSummaryReportResultCountForAudit()
                paramsValue = BuildSummaryReportAuditParams(resultCount)

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                paramsValue,
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            routeName = btnSummaryReportSearch.Name
            paramsValue = BuildSummaryReportAuditParams(0)

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            "Please select a summary report option first."
        )

            MessageBox.Show("Please select a summary report option first.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)

        Catch ex As Exception
            If String.IsNullOrWhiteSpace(routeName) Then
                routeName = btnSummaryReportSearch.Name
            End If

            If String.IsNullOrWhiteSpace(paramsValue) Then
                paramsValue = BuildSummaryReportAuditParams(0)
            End If

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            paramsValue,
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error running summary report search: " & ex.Message,
                        "Application Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function BuildSummaryReportAuditParams(Optional resultCount As Integer = 0) As String
        Dim dateFromText As String = ""
        Dim dateToText As String = ""
        Dim rabText As String = ""

        If dtpSummaryReportFROM IsNot Nothing Then
            dateFromText = dtpSummaryReportFROM.Value.ToString("yyyy-MM-dd")
        End If

        If dtpSummaryReportTO IsNot Nothing Then
            dateToText = dtpSummaryReportTO.Value.ToString("yyyy-MM-dd")
        End If

        If cmbSummaryReportRAB IsNot Nothing Then
            rabText = If(cmbSummaryReportRAB.Text, "").Trim()
        End If

        Return "DateFrom=" & dateFromText &
           "; DateTo=" & dateToText &
           "; RAB=" & rabText &
           "; Result=" & resultCount.ToString()
    End Function

    Private Function GetSummaryReportResultCountForAudit() As Integer
        If dvgSummaryReport Is Nothing Then Return 0

        If TypeOf dvgSummaryReport.DataSource Is DataTable Then
            Return DirectCast(dvgSummaryReport.DataSource, DataTable).Rows.Count
        End If

        If TypeOf dvgSummaryReport.DataSource Is DataView Then
            Return DirectCast(dvgSummaryReport.DataSource, DataView).Count
        End If

        Dim rowCount As Integer = 0

        For Each row As DataGridViewRow In dvgSummaryReport.Rows
            If Not row.IsNewRow Then rowCount += 1
        Next

        Return rowCount
    End Function

    Private Sub LoadSummaryReportUpdated()
        ' --- validation ---
        If dvgSummaryReport Is Nothing Then
            MessageBox.Show("Summary report grid is not initialized.",
                            "Initialization Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        If dtpSummaryReportFROM Is Nothing OrElse dtpSummaryReportTO Is Nothing Then
            MessageBox.Show("Summary report date filters are not initialized.",
                            "Initialization Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        If cmbSummaryReportRAB Is Nothing Then
            MessageBox.Show("Summary report RAB filter is not initialized.",
                            "Initialization Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Database connection string is missing.",
                            "Connection Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- clear old data ---
        If dvgSummaryReport.DataSource IsNot Nothing Then dvgSummaryReport.DataSource = Nothing
        dvgSummaryReport.Rows.Clear()
        dvgSummaryReport.Columns.Clear()

        ' --- date range ---
        Dim dateFrom As Date = dtpSummaryReportFROM.Value.Date
        Dim dateTo As Date = dtpSummaryReportTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' --- RAB filter ---
        Dim orgCode As String = ""

        If cmbSummaryReportRAB.SelectedValue IsNot Nothing Then
            orgCode = Convert.ToString(cmbSummaryReportRAB.SelectedValue).Trim()
        Else
            orgCode = If(cmbSummaryReportRAB.Text, "").Trim()
        End If

        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then
            orgCode = ""
        End If

        orgCode = orgCode.Trim().ToUpperInvariant()

        Dim sql As String =
    "SELECT
    d.org_code AS `RAB`,
    TRIM(CONCAT_WS(' ', u.fname, NULLIF(u.mname, ''), u.lname)) AS `Arbiter Name`,

    COUNT(c.case_id)
      - SUM(CASE WHEN ld.docket_id IS NULL THEN 1 ELSE 0 END) AS `Updated Cases`,

    COUNT(c.case_id) AS `Total Cases`,

    COALESCE(
        ROUND(
            (
                (
                    COUNT(c.case_id)
                    - SUM(CASE WHEN ld.docket_id IS NULL THEN 1 ELSE 0 END)
                ) / NULLIF(COUNT(c.case_id), 0)
            ) * 100,
            2
        ),
        0.00
    ) AS `Update Percentage`

FROM ects.cases c
INNER JOIN ects_core.users u
    ON u.user_id = c.process_by

INNER JOIN ects_core.user_roles ur
    ON ur.user_id = u.user_id
   AND ur.role_code = 'LABOR_ARBITER'

INNER JOIN ects.dockets d
    ON d.docket_id = c.docket_id

LEFT JOIN (
    SELECT dd.docket_id, dd.disposition_type_id
    FROM ects.docket_disposition dd
    INNER JOIN (
        SELECT docket_id, MAX(disposition_id) AS max_disposition_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
        ON x.docket_id = dd.docket_id
       AND x.max_disposition_id = dd.disposition_id
) ld
    ON ld.docket_id = c.docket_id

WHERE c.process_by IS NOT NULL
  AND c.case_type_code = 'CASE'
  AND c.filed_date >= @DateFrom
  AND c.filed_date < @DateToExclusive
  AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)

GROUP BY
    d.org_code,
    u.user_id,
    u.fname,
    u.mname,
    u.lname

ORDER BY
    d.org_code,
    u.lname,
    u.fname;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
                  cmd As New MySqlCommand(sql, conn)

                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()
                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgSummaryReport.DataSource = Nothing
                dvgSummaryReport.AutoGenerateColumns = True
                dvgSummaryReport.DataSource = dt

                dvgSummaryReport.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                dvgSummaryReport.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
                dvgSummaryReport.ReadOnly = True
                dvgSummaryReport.AllowUserToAddRows = False
                dvgSummaryReport.AllowUserToDeleteRows = False
                dvgSummaryReport.RowHeadersVisible = False
                dvgSummaryReport.SelectionMode = DataGridViewSelectionMode.CellSelect
                dvgSummaryReport.MultiSelect = True

                If dvgSummaryReport.Columns.Contains("Updated Cases") Then
                    dvgSummaryReport.Columns("Updated Cases").DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                    dvgSummaryReport.Columns("Updated Cases").DefaultCellStyle.Format = "N0"
                End If

                If dvgSummaryReport.Columns.Contains("Total Cases") Then
                    dvgSummaryReport.Columns("Total Cases").DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                    dvgSummaryReport.Columns("Total Cases").DefaultCellStyle.Format = "N0"
                End If

                If dvgSummaryReport.Columns.Contains("Update Percentage") Then
                    dvgSummaryReport.Columns("Update Percentage").DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                    dvgSummaryReport.Columns("Update Percentage").DefaultCellStyle.Format = "N2"
                    dvgSummaryReport.Columns("Update Percentage").HeaderText = "Update Percentage (%)"
                End If

            End Using

        Catch ex As MySqlException
            MessageBox.Show("MySQL error loading updated summary report: " & ex.Message,
                            "Database Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)

        Catch ex As Exception
            MessageBox.Show("Error loading updated summary report: " & ex.Message,
                            "Application Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
        End Try
        UpdateSummaryReportColumnTotals()
    End Sub

    Private Sub LoadSummaryReportScheduled()
        ' --- validation ---
        If dvgSummaryReport Is Nothing Then
            MessageBox.Show("Summary report grid is not initialized.",
                            "Initialization Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        If dtpSummaryReportFROM Is Nothing OrElse dtpSummaryReportTO Is Nothing Then
            MessageBox.Show("Summary report date filters are not initialized.",
                            "Initialization Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        If cmbSummaryReportRAB Is Nothing Then
            MessageBox.Show("Summary report RAB filter is not initialized.",
                            "Initialization Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Database connection string is missing.",
                            "Connection Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- clear old data ---
        If dvgSummaryReport.DataSource IsNot Nothing Then dvgSummaryReport.DataSource = Nothing
        dvgSummaryReport.Rows.Clear()
        dvgSummaryReport.Columns.Clear()

        ' --- date range ---
        Dim dateFrom As Date = dtpSummaryReportFROM.Value.Date
        Dim dateTo As Date = dtpSummaryReportTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' --- RAB filter ---
        Dim orgCode As String = ""

        If cmbSummaryReportRAB.SelectedValue IsNot Nothing Then
            orgCode = Convert.ToString(cmbSummaryReportRAB.SelectedValue).Trim()
        Else
            orgCode = If(cmbSummaryReportRAB.Text, "").Trim()
        End If

        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then
            orgCode = ""
        End If

        orgCode = orgCode.Trim().ToUpperInvariant()

        Dim sql As String =
    "SELECT
    d.org_code AS `RAB`,
    TRIM(CONCAT_WS(' ', u.fname, NULLIF(u.mname, ''), u.lname)) AS `Arbiter Name`,

    SUM(CASE WHEN ts.case_id IS NOT NULL THEN 1 ELSE 0 END) AS `Schedule Used Cases`,
    COUNT(c.case_id) AS `Total Cases`,

    COALESCE(
        ROUND(
            (
                SUM(CASE WHEN ts.case_id IS NOT NULL THEN 1 ELSE 0 END)
                / NULLIF(COUNT(c.case_id), 0)
            ) * 100,
            2
        ),
        0.00
    ) AS `Schedule Use Percentage`

FROM ects.cases c
INNER JOIN ects_core.users u
    ON u.user_id = c.process_by

INNER JOIN (
    SELECT DISTINCT user_id
    FROM ects_core.user_roles
    WHERE role_code = 'LABOR_ARBITER'
) ur
    ON ur.user_id = u.user_id

INNER JOIN ects.dockets d
    ON d.docket_id = c.docket_id

LEFT JOIN (
    SELECT DISTINCT
        dt.case_id,
        dt.docket_id
    FROM ects.docket_tasks dt
    WHERE dt.availability_schedule_id IS NOT NULL
) ts
    ON ts.case_id = c.case_id
   AND ts.docket_id = c.docket_id

WHERE c.process_by IS NOT NULL
  AND c.case_type_code = 'CASE'
  AND c.filed_date >= @DateFrom
  AND c.filed_date < @DateToExclusive
  AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)

GROUP BY
    d.org_code,
    u.user_id,
    u.fname,
    u.mname,
    u.lname

ORDER BY
    d.org_code,
    u.lname,
    u.fname;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
                  cmd As New MySqlCommand(sql, conn)

                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()
                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgSummaryReport.DataSource = Nothing
                dvgSummaryReport.AutoGenerateColumns = True
                dvgSummaryReport.DataSource = dt

                dvgSummaryReport.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                dvgSummaryReport.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
                dvgSummaryReport.ReadOnly = True
                dvgSummaryReport.AllowUserToAddRows = False
                dvgSummaryReport.AllowUserToDeleteRows = False
                dvgSummaryReport.RowHeadersVisible = False
                dvgSummaryReport.SelectionMode = DataGridViewSelectionMode.CellSelect
                dvgSummaryReport.MultiSelect = True

                If dvgSummaryReport.Columns.Contains("Schedule Used Cases") Then
                    dvgSummaryReport.Columns("Schedule Used Cases").DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                    dvgSummaryReport.Columns("Schedule Used Cases").DefaultCellStyle.Format = "N0"
                End If

                If dvgSummaryReport.Columns.Contains("Total Cases") Then
                    dvgSummaryReport.Columns("Total Cases").DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                    dvgSummaryReport.Columns("Total Cases").DefaultCellStyle.Format = "N0"
                End If

                If dvgSummaryReport.Columns.Contains("Schedule Use Percentage") Then
                    dvgSummaryReport.Columns("Schedule Use Percentage").DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                    dvgSummaryReport.Columns("Schedule Use Percentage").DefaultCellStyle.Format = "N2"
                    dvgSummaryReport.Columns("Schedule Use Percentage").HeaderText = "Schedule Use Percentage (%)"
                End If

            End Using

        Catch ex As MySqlException
            MessageBox.Show("MySQL error loading scheduled summary report: " & ex.Message,
                            "Database Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)

        Catch ex As Exception
            MessageBox.Show("Error loading scheduled summary report: " & ex.Message,
                            "Application Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
        End Try
        UpdateSummaryReportColumnTotals()
    End Sub

    Private Sub LoadSummaryReportMailed()
        ' --- validation ---
        If dvgSummaryReport Is Nothing Then
            MessageBox.Show("Summary report grid is not initialized.",
                            "Initialization Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        If dtpSummaryReportFROM Is Nothing OrElse dtpSummaryReportTO Is Nothing Then
            MessageBox.Show("Summary report date filters are not initialized.",
                            "Initialization Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        If cmbSummaryReportRAB Is Nothing Then
            MessageBox.Show("Summary report RAB filter is not initialized.",
                            "Initialization Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Database connection string is missing.",
                            "Connection Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- clear old data ---
        If dvgSummaryReport.DataSource IsNot Nothing Then dvgSummaryReport.DataSource = Nothing
        dvgSummaryReport.Rows.Clear()
        dvgSummaryReport.Columns.Clear()

        ' --- date range ---
        Dim dateFrom As Date = dtpSummaryReportFROM.Value.Date
        Dim dateTo As Date = dtpSummaryReportTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' --- RAB filter ---
        Dim orgCode As String = ""

        If cmbSummaryReportRAB.SelectedValue IsNot Nothing Then
            orgCode = Convert.ToString(cmbSummaryReportRAB.SelectedValue).Trim()
        Else
            orgCode = If(cmbSummaryReportRAB.Text, "").Trim()
        End If

        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then
            orgCode = ""
        End If

        orgCode = orgCode.Trim().ToUpperInvariant()

        Dim sql As String =
    "SELECT
    base.org_code AS `RAB`,
    base.arbiter_name AS `Arbiter Name`,

    SUM(
        CASE
            WHEN ld.date_disposed >= @DateFrom
             AND ld.date_disposed < @DateToExclusive
             AND mh.docket_id IS NOT NULL
            THEN 1 ELSE 0
        END
    ) AS `Mailed Cases`,

    SUM(
        CASE
            WHEN ld.date_disposed >= @DateFrom
             AND ld.date_disposed < @DateToExclusive
            THEN 1 ELSE 0
        END
    ) AS `Total Cases`,

    COALESCE(
        ROUND(
            (
                SUM(
                    CASE
                        WHEN ld.date_disposed >= @DateFrom
                         AND ld.date_disposed < @DateToExclusive
                         AND mh.docket_id IS NOT NULL
                        THEN 1 ELSE 0
                    END
                ) / NULLIF(
                    SUM(
                        CASE
                            WHEN ld.date_disposed >= @DateFrom
                             AND ld.date_disposed < @DateToExclusive
                            THEN 1 ELSE 0
                        END
                    ),
                    0
                )
            ) * 100,
            2
        ),
        0.00
    ) AS `Mailing Update Percentage`

FROM (
    SELECT DISTINCT
        u.user_id,
        d.org_code,
        TRIM(CONCAT_WS(' ', u.fname, NULLIF(u.mname, ''), u.lname)) AS arbiter_name
    FROM ects_core.users u
    INNER JOIN (
        SELECT DISTINCT user_id
        FROM ects_core.user_roles
        WHERE role_code = 'LABOR_ARBITER'
    ) ur
        ON ur.user_id = u.user_id
    INNER JOIN ects.cases c
        ON c.process_by = u.user_id
       AND c.process_by IS NOT NULL
       AND c.case_type_code = 'CASE'
       AND c.filed_date >= @DateFrom
       AND c.filed_date < @DateToExclusive
    INNER JOIN ects.dockets d
        ON d.docket_id = c.docket_id
       AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
) base

LEFT JOIN ects.cases c
    ON c.process_by = base.user_id
   AND c.process_by IS NOT NULL
   AND c.case_type_code = 'CASE'
   AND c.filed_date >= @DateFrom
   AND c.filed_date < @DateToExclusive

LEFT JOIN ects.dockets d
    ON d.docket_id = c.docket_id
   AND d.org_code = base.org_code

LEFT JOIN (
    SELECT
        dd.docket_id,
        dd.date_disposed
    FROM ects.docket_disposition dd
    INNER JOIN (
        SELECT docket_id, MAX(disposition_id) AS max_disposition_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
        ON x.docket_id = dd.docket_id
       AND x.max_disposition_id = dd.disposition_id
) ld
    ON ld.docket_id = c.docket_id

LEFT JOIN (
    SELECT DISTINCT dmh.docket_id
    FROM main_nlrc_db.decision_mailing_history dmh
    WHERE TRIM(UPPER(dmh.mailing_details)) = 'MAILED'
) mh
    ON mh.docket_id = c.docket_id

WHERE d.docket_id IS NOT NULL OR c.case_id IS NULL

GROUP BY
    base.user_id,
    base.org_code,
    base.arbiter_name

ORDER BY
    base.org_code,
    base.arbiter_name;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
                  cmd As New MySqlCommand(sql, conn)

                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()
                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgSummaryReport.DataSource = Nothing
                dvgSummaryReport.AutoGenerateColumns = True
                dvgSummaryReport.DataSource = dt

                dvgSummaryReport.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                dvgSummaryReport.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
                dvgSummaryReport.ReadOnly = True
                dvgSummaryReport.AllowUserToAddRows = False
                dvgSummaryReport.AllowUserToDeleteRows = False
                dvgSummaryReport.RowHeadersVisible = False
                dvgSummaryReport.SelectionMode = DataGridViewSelectionMode.CellSelect
                dvgSummaryReport.MultiSelect = True

                If dvgSummaryReport.Columns.Contains("Mailed Cases") Then
                    dvgSummaryReport.Columns("Mailed Cases").DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                    dvgSummaryReport.Columns("Mailed Cases").DefaultCellStyle.Format = "N0"
                End If

                If dvgSummaryReport.Columns.Contains("Total Cases") Then
                    dvgSummaryReport.Columns("Total Cases").DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                    dvgSummaryReport.Columns("Total Cases").DefaultCellStyle.Format = "N0"
                End If

                If dvgSummaryReport.Columns.Contains("Mailing Update Percentage") Then
                    dvgSummaryReport.Columns("Mailing Update Percentage").DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                    dvgSummaryReport.Columns("Mailing Update Percentage").DefaultCellStyle.Format = "N2"
                    dvgSummaryReport.Columns("Mailing Update Percentage").HeaderText = "Mailing Update Percentage (%)"
                End If

            End Using

        Catch ex As MySqlException
            MessageBox.Show("MySQL error loading mailed summary report: " & ex.Message,
                            "Database Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)

        Catch ex As Exception
            MessageBox.Show("Error loading mailed summary report: " & ex.Message,
                            "Application Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
        End Try
        UpdateSummaryReportColumnTotals()
    End Sub

    Private Sub LoadSummaryReportFinality()
        ' --- validation ---
        If dvgSummaryReport Is Nothing Then
            MessageBox.Show("Summary report grid is not initialized.",
                            "Initialization Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        If dtpSummaryReportFROM Is Nothing OrElse dtpSummaryReportTO Is Nothing Then
            MessageBox.Show("Summary report date filters are not initialized.",
                            "Initialization Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        If cmbSummaryReportRAB Is Nothing Then
            MessageBox.Show("Summary report RAB filter is not initialized.",
                            "Initialization Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Database connection string is missing.",
                            "Connection Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- clear old data ---
        If dvgSummaryReport.DataSource IsNot Nothing Then dvgSummaryReport.DataSource = Nothing
        dvgSummaryReport.Rows.Clear()
        dvgSummaryReport.Columns.Clear()

        ' --- date range ---
        Dim dateFrom As Date = dtpSummaryReportFROM.Value.Date
        Dim dateTo As Date = dtpSummaryReportTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' --- RAB filter ---
        Dim orgCode As String = ""

        If cmbSummaryReportRAB.SelectedValue IsNot Nothing Then
            orgCode = Convert.ToString(cmbSummaryReportRAB.SelectedValue).Trim()
        Else
            orgCode = If(cmbSummaryReportRAB.Text, "").Trim()
        End If

        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then
            orgCode = ""
        End If

        orgCode = orgCode.Trim().ToUpperInvariant()

        Dim sql As String =
    "SELECT
    base.org_code AS `RAB`,
    base.arbiter_name AS `Arbiter Name`,

    SUM(
        CASE
            WHEN ld.date_disposed >= @DateFrom
             AND ld.date_disposed < @DateToExclusive
             AND fr.docket_id IS NOT NULL
            THEN 1 ELSE 0
        END
    ) AS `Finality Updated Cases`,

    SUM(
        CASE
            WHEN ld.date_disposed >= @DateFrom
             AND ld.date_disposed < @DateToExclusive
            THEN 1 ELSE 0
        END
    ) AS `Total Cases`,

    COALESCE(
        ROUND(
            (
                SUM(
                    CASE
                        WHEN ld.date_disposed >= @DateFrom
                         AND ld.date_disposed < @DateToExclusive
                         AND fr.docket_id IS NOT NULL
                        THEN 1 ELSE 0
                    END
                ) / NULLIF(
                    SUM(
                        CASE
                            WHEN ld.date_disposed >= @DateFrom
                             AND ld.date_disposed < @DateToExclusive
                            THEN 1 ELSE 0
                        END
                    ),
                    0
                )
            ) * 100,
            2
        ),
        0.00
    ) AS `Finality Update Percentage`

FROM (
    SELECT DISTINCT
        u.user_id,
        d.org_code,
        TRIM(CONCAT_WS(' ', u.fname, NULLIF(u.mname, ''), u.lname)) AS arbiter_name
    FROM ects_core.users u
    INNER JOIN (
        SELECT DISTINCT user_id
        FROM ects_core.user_roles
        WHERE role_code = 'LABOR_ARBITER'
    ) ur
        ON ur.user_id = u.user_id
    INNER JOIN ects.cases c
        ON c.process_by = u.user_id
       AND c.process_by IS NOT NULL
       AND c.case_type_code = 'CASE'
       AND c.filed_date >= @DateFrom
       AND c.filed_date < @DateToExclusive
    INNER JOIN ects.dockets d
        ON d.docket_id = c.docket_id
       AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
) base

LEFT JOIN ects.cases c
    ON c.process_by = base.user_id
   AND c.process_by IS NOT NULL
   AND c.case_type_code = 'CASE'
   AND c.filed_date >= @DateFrom
   AND c.filed_date < @DateToExclusive

LEFT JOIN ects.dockets d
    ON d.docket_id = c.docket_id
   AND d.org_code = base.org_code

LEFT JOIN (
    SELECT
        dd.docket_id,
        dd.date_disposed
    FROM ects.docket_disposition dd
    INNER JOIN (
        SELECT docket_id, MAX(disposition_id) AS max_disposition_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
        ON x.docket_id = dd.docket_id
       AND x.max_disposition_id = dd.disposition_id
) ld
    ON ld.docket_id = c.docket_id

LEFT JOIN (
    SELECT DISTINCT def.docket_id
    FROM ects.docket_entry_finality def
    INNER JOIN main_nlrc_db.execCOFEX_history ech
        ON ech.entry_id = def.entry_id
    WHERE ech.reference_id IS NOT NULL
      AND TRIM(ech.reference_id) <> ''
) fr
    ON fr.docket_id = c.docket_id

WHERE d.docket_id IS NOT NULL OR c.case_id IS NULL

GROUP BY
    base.user_id,
    base.org_code,
    base.arbiter_name

ORDER BY
    base.org_code,
    base.arbiter_name;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
                  cmd As New MySqlCommand(sql, conn)

                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()
                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgSummaryReport.DataSource = Nothing
                dvgSummaryReport.AutoGenerateColumns = True
                dvgSummaryReport.DataSource = dt

                dvgSummaryReport.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                dvgSummaryReport.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
                dvgSummaryReport.ReadOnly = True
                dvgSummaryReport.AllowUserToAddRows = False
                dvgSummaryReport.AllowUserToDeleteRows = False
                dvgSummaryReport.RowHeadersVisible = False
                dvgSummaryReport.SelectionMode = DataGridViewSelectionMode.CellSelect
                dvgSummaryReport.MultiSelect = True

                If dvgSummaryReport.Columns.Contains("Finality Updated Cases") Then
                    dvgSummaryReport.Columns("Finality Updated Cases").DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                    dvgSummaryReport.Columns("Finality Updated Cases").DefaultCellStyle.Format = "N0"
                End If

                If dvgSummaryReport.Columns.Contains("Total Cases") Then
                    dvgSummaryReport.Columns("Total Cases").DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                    dvgSummaryReport.Columns("Total Cases").DefaultCellStyle.Format = "N0"
                End If

                If dvgSummaryReport.Columns.Contains("Finality Update Percentage") Then
                    dvgSummaryReport.Columns("Finality Update Percentage").DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                    dvgSummaryReport.Columns("Finality Update Percentage").DefaultCellStyle.Format = "N2"
                    dvgSummaryReport.Columns("Finality Update Percentage").HeaderText = "Finality Update Percentage (%)"
                End If

            End Using

        Catch ex As MySqlException
            MessageBox.Show("MySQL error loading finality summary report: " & ex.Message,
                            "Database Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)

        Catch ex As Exception
            MessageBox.Show("Error loading finality summary report: " & ex.Message,
                            "Application Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
        End Try
        UpdateSummaryReportColumnTotals()
    End Sub

    Private Sub LoadSummaryReportDelayed()
        ' --- validation ---
        If dvgSummaryReport Is Nothing Then
            MessageBox.Show("Summary report grid is not initialized.",
                            "Initialization Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        If dtpSummaryReportFROM Is Nothing OrElse dtpSummaryReportTO Is Nothing Then
            MessageBox.Show("Summary report date filters are not initialized.",
                            "Initialization Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        If cmbSummaryReportRAB Is Nothing Then
            MessageBox.Show("Summary report RAB filter is not initialized.",
                            "Initialization Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Database connection string is missing.",
                            "Connection Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- clear old data ---
        If dvgSummaryReport.DataSource IsNot Nothing Then dvgSummaryReport.DataSource = Nothing
        dvgSummaryReport.Rows.Clear()
        dvgSummaryReport.Columns.Clear()

        ' --- date range ---
        Dim dateFrom As Date = dtpSummaryReportFROM.Value.Date
        Dim dateTo As Date = dtpSummaryReportTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' --- RAB filter ---
        Dim orgCode As String = ""

        If cmbSummaryReportRAB.SelectedValue IsNot Nothing Then
            orgCode = Convert.ToString(cmbSummaryReportRAB.SelectedValue).Trim()
        Else
            orgCode = If(cmbSummaryReportRAB.Text, "").Trim()
        End If

        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then
            orgCode = ""
        End If

        orgCode = orgCode.Trim().ToUpperInvariant()

        Dim sql As String =
    "SELECT
    base.org_code AS `RAB`,
    base.arbiter_name AS `Arbiter Name`,

    SUM(
        CASE
            WHEN ld.docket_id IS NOT NULL
             AND DATE(ld.created_date) >= @DateFrom
             AND DATE(ld.created_date) < @DateToExclusive
            THEN 1
            ELSE 0
        END
    ) AS `Disposed Cases Counted`,

    COALESCE(
        ROUND(
            AVG(
                CASE
                    WHEN ld.docket_id IS NOT NULL
                     AND ld.date_disposed IS NOT NULL
                     AND ld.created_date IS NOT NULL
                     AND DATE(ld.created_date) >= @DateFrom
                     AND DATE(ld.created_date) < @DateToExclusive
                    THEN DATEDIFF(DATE(ld.created_date), ld.date_disposed)
                END
            ),
            2
        ),
        0.00
    ) AS `Avg Delay Days`

FROM (
    SELECT DISTINCT
        u.user_id,
        d.org_code,
        TRIM(CONCAT_WS(' ', u.fname, NULLIF(u.mname, ''), u.lname)) AS arbiter_name
    FROM ects_core.users u
    INNER JOIN (
        SELECT DISTINCT user_id
        FROM ects_core.user_roles
        WHERE role_code = 'LABOR_ARBITER'
    ) ur
        ON ur.user_id = u.user_id
    INNER JOIN ects.cases c
        ON c.process_by = u.user_id
       AND c.process_by IS NOT NULL
       AND c.case_type_code = 'CASE'
       AND c.filed_date >= @DateFrom
       AND c.filed_date < @DateToExclusive
    INNER JOIN ects.dockets d
        ON d.docket_id = c.docket_id
       AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
) base

LEFT JOIN ects.cases c
    ON c.process_by = base.user_id
   AND c.process_by IS NOT NULL
   AND c.case_type_code = 'CASE'
   AND c.filed_date >= @DateFrom
   AND c.filed_date < @DateToExclusive

LEFT JOIN ects.dockets d
    ON d.docket_id = c.docket_id
   AND d.org_code = base.org_code

LEFT JOIN (
    SELECT
        dd.docket_id,
        dd.date_disposed,
        dd.created_date
    FROM ects.docket_disposition dd
    INNER JOIN (
        SELECT docket_id, MAX(disposition_id) AS max_disposition_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
        ON x.docket_id = dd.docket_id
       AND x.max_disposition_id = dd.disposition_id
) ld
    ON ld.docket_id = c.docket_id

WHERE d.docket_id IS NOT NULL OR c.case_id IS NULL

GROUP BY
    base.user_id,
    base.org_code,
    base.arbiter_name

ORDER BY
    base.org_code,
    base.arbiter_name;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
                  cmd As New MySqlCommand(sql, conn)

                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()
                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgSummaryReport.DataSource = Nothing
                dvgSummaryReport.AutoGenerateColumns = True
                dvgSummaryReport.DataSource = dt

                dvgSummaryReport.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                dvgSummaryReport.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
                dvgSummaryReport.ReadOnly = True
                dvgSummaryReport.AllowUserToAddRows = False
                dvgSummaryReport.AllowUserToDeleteRows = False
                dvgSummaryReport.RowHeadersVisible = False
                dvgSummaryReport.SelectionMode = DataGridViewSelectionMode.CellSelect
                dvgSummaryReport.MultiSelect = True

                If dvgSummaryReport.Columns.Contains("Disposed Cases Counted") Then
                    dvgSummaryReport.Columns("Disposed Cases Counted").DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                    dvgSummaryReport.Columns("Disposed Cases Counted").DefaultCellStyle.Format = "N0"
                End If

                If dvgSummaryReport.Columns.Contains("Avg Delay Days") Then
                    dvgSummaryReport.Columns("Avg Delay Days").DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                    dvgSummaryReport.Columns("Avg Delay Days").DefaultCellStyle.Format = "N2"
                End If

            End Using

        Catch ex As MySqlException
            MessageBox.Show("MySQL error loading delayed summary report: " & ex.Message,
                            "Database Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)

        Catch ex As Exception
            MessageBox.Show("Error loading delayed summary report: " & ex.Message,
                            "Application Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
        End Try

    End Sub

    Private Sub LoadSummaryReportRealtime()
        ' --- validation ---
        If dvgSummaryReport Is Nothing Then
            MessageBox.Show("Summary report grid is not initialized.",
                            "Initialization Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        If dtpSummaryReportFROM Is Nothing OrElse dtpSummaryReportTO Is Nothing Then
            MessageBox.Show("Summary report date filters are not initialized.",
                            "Initialization Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        If cmbSummaryReportRAB Is Nothing Then
            MessageBox.Show("Summary report RAB filter is not initialized.",
                            "Initialization Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Database connection string is missing.",
                            "Connection Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- clear old data ---
        If dvgSummaryReport.DataSource IsNot Nothing Then dvgSummaryReport.DataSource = Nothing
        dvgSummaryReport.Rows.Clear()
        dvgSummaryReport.Columns.Clear()

        ' --- date range ---
        Dim dateFrom As Date = dtpSummaryReportFROM.Value.Date
        Dim dateTo As Date = dtpSummaryReportTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dateToExclusive As Date = dateTo.AddDays(1)

        ' --- RAB filter ---
        Dim orgCode As String = ""

        If cmbSummaryReportRAB.SelectedValue IsNot Nothing Then
            orgCode = Convert.ToString(cmbSummaryReportRAB.SelectedValue).Trim()
        Else
            orgCode = If(cmbSummaryReportRAB.Text, "").Trim()
        End If

        If orgCode.Equals("ALL", StringComparison.OrdinalIgnoreCase) Then
            orgCode = ""
        End If

        orgCode = orgCode.Trim().ToUpperInvariant()

        Dim sql As String =
    "WITH latest_disposition AS (
    SELECT
        dd.docket_id,
        dd.created_date
    FROM ects.docket_disposition dd
    INNER JOIN (
        SELECT docket_id, MAX(disposition_id) AS max_disposition_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
        ON x.docket_id = dd.docket_id
       AND x.max_disposition_id = dd.disposition_id
),
base AS (
    SELECT DISTINCT
        u.user_id,
        d.org_code,
        TRIM(CONCAT_WS(' ', u.fname, NULLIF(u.mname, ''), u.lname)) AS arbiter_name
    FROM ects_core.users u
    INNER JOIN (
        SELECT DISTINCT user_id
        FROM ects_core.user_roles
        WHERE role_code = 'LABOR_ARBITER'
    ) ur
        ON ur.user_id = u.user_id
    INNER JOIN ects.cases c
        ON c.process_by = u.user_id
       AND c.process_by IS NOT NULL
       AND c.case_type_code = 'CASE'
       AND c.filed_date >= @DateFrom
       AND c.filed_date < @DateToExclusive
    INNER JOIN ects.dockets d
        ON d.docket_id = c.docket_id
       AND (@OrgCode = '' OR UPPER(TRIM(d.org_code)) = @OrgCode)
),
base_dispositions AS (
    SELECT
        base.org_code,
        base.user_id,
        base.arbiter_name,
        DATE_FORMAT(ld.created_date, '%Y-%m') AS created_ym,
        DATE(ld.created_date) AS created_dt
    FROM base
    LEFT JOIN ects.cases c
        ON c.process_by = base.user_id
       AND c.process_by IS NOT NULL
       AND c.case_type_code = 'CASE'
       AND c.filed_date >= @DateFrom
       AND c.filed_date < @DateToExclusive
    LEFT JOIN ects.dockets d
        ON d.docket_id = c.docket_id
       AND d.org_code = base.org_code
    LEFT JOIN latest_disposition ld
        ON ld.docket_id = c.docket_id
    WHERE (d.docket_id IS NOT NULL OR c.case_id IS NULL)
      AND ld.created_date IS NOT NULL
),
per_day_in_month AS (
    SELECT
        org_code,
        user_id,
        arbiter_name,
        created_ym,
        created_dt,
        COUNT(*) AS day_disposition_count
    FROM base_dispositions
    GROUP BY
        org_code,
        user_id,
        arbiter_name,
        created_ym,
        created_dt
),
per_month AS (
    SELECT
        org_code,
        user_id,
        arbiter_name,
        created_ym,
        SUM(day_disposition_count) AS month_total_dispositions,
        MAX(day_disposition_count) AS max_same_day_dispositions
    FROM per_day_in_month
    GROUP BY
        org_code,
        user_id,
        arbiter_name,
        created_ym
),
per_arbiter AS (
    SELECT
        org_code,
        user_id,
        arbiter_name,
        COUNT(*) AS active_months,
        SUM(
            CASE
                WHEN max_same_day_dispositions / NULLIF(month_total_dispositions, 0) >= 0.50
                THEN 1 ELSE 0
            END
        ) AS suspicious_months
    FROM per_month
    GROUP BY
        org_code,
        user_id,
        arbiter_name
)
SELECT
    b.org_code AS `RAB`,
    b.arbiter_name AS `Arbiter Name`,
    CASE
        WHEN COALESCE(pa.active_months, 0) = 0 THEN 'Potential real time update'
        WHEN pa.suspicious_months / NULLIF(pa.active_months, 0) >= 0.50 THEN 'Potential non-real time update'
        ELSE 'Potential real time update'
    END AS `Update Pattern Flag`
FROM base b
LEFT JOIN per_arbiter pa
    ON pa.user_id = b.user_id
   AND pa.org_code = b.org_code
ORDER BY
    b.org_code,
    b.arbiter_name;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
                  cmd As New MySqlCommand(sql, conn)

                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()
                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode

                Dim dt As New DataTable()

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgSummaryReport.DataSource = Nothing
                dvgSummaryReport.AutoGenerateColumns = True
                dvgSummaryReport.DataSource = dt

                dvgSummaryReport.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                dvgSummaryReport.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
                dvgSummaryReport.ReadOnly = True
                dvgSummaryReport.AllowUserToAddRows = False
                dvgSummaryReport.AllowUserToDeleteRows = False
                dvgSummaryReport.RowHeadersVisible = False
                dvgSummaryReport.SelectionMode = DataGridViewSelectionMode.CellSelect
                dvgSummaryReport.MultiSelect = True

            End Using

        Catch ex As MySqlException
            MessageBox.Show("MySQL error loading realtime summary report: " & ex.Message,
                            "Database Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)

        Catch ex As Exception
            MessageBox.Show("Error loading realtime summary report: " & ex.Message,
                            "Application Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub UpdateSummaryReportColumnTotals()
        ' Default state
        If lblSummaryReportCount IsNot Nothing Then
            lblSummaryReportCount.Visible = False
            lblSummaryReportCount.Text = "No. of Cases: 0"
        End If

        If lblSummaryReportTotalCount IsNot Nothing Then
            lblSummaryReportTotalCount.Visible = False
            lblSummaryReportTotalCount.Text = "Total No. of Cases: 0"
        End If

        ' Validations
        If dvgSummaryReport Is Nothing Then Exit Sub
        If lblSummaryReportCount Is Nothing OrElse lblSummaryReportTotalCount Is Nothing Then Exit Sub
        If dvgSummaryReport.Columns Is Nothing OrElse dvgSummaryReport.Columns.Count < 4 Then Exit Sub
        If dvgSummaryReport.Rows Is Nothing OrElse dvgSummaryReport.Rows.Count = 0 Then Exit Sub

        Dim totalCol3 As Decimal = 0D
        Dim totalCol4 As Decimal = 0D
        Dim hasNumericCol3 As Boolean = False
        Dim hasNumericCol4 As Boolean = False

        For Each row As DataGridViewRow In dvgSummaryReport.Rows
            If row Is Nothing OrElse row.IsNewRow Then Continue For

            ' --- 3rd column (index 2) ---
            Dim val3 As Object = row.Cells(2).Value
            If val3 IsNot Nothing AndAlso val3 IsNot DBNull.Value Then
                Dim n3 As Decimal
                If Decimal.TryParse(val3.ToString().Trim(), n3) Then
                    totalCol3 += n3
                    hasNumericCol3 = True
                End If
            End If

            ' --- 4th column (index 3) ---
            Dim val4 As Object = row.Cells(3).Value
            If val4 IsNot Nothing AndAlso val4 IsNot DBNull.Value Then
                Dim n4 As Decimal
                If Decimal.TryParse(val4.ToString().Trim(), n4) Then
                    totalCol4 += n4
                    hasNumericCol4 = True
                End If
            End If
        Next

        If hasNumericCol3 Then
            lblSummaryReportCount.Text = "No. of Cases: " & totalCol3.ToString("N0")
            lblSummaryReportCount.Visible = True
        Else
            lblSummaryReportCount.Visible = False
        End If

        If hasNumericCol4 Then
            lblSummaryReportTotalCount.Text = "Total No. of Cases: " & totalCol4.ToString("N0")
            lblSummaryReportTotalCount.Visible = True
        Else
            lblSummaryReportTotalCount.Visible = False
        End If
    End Sub

    Private Sub tbSummaryReportArbiterSearch_TextChanged(sender As Object, e As EventArgs) Handles tbSummaryReportArbiterSearch.TextChanged
        FilterSummaryReportByArbiter()
    End Sub

    Private Sub tbSummaryReportArbiterSearch_KeyDown(sender As Object, e As KeyEventArgs) Handles tbSummaryReportArbiterSearch.KeyDown
        If e.KeyCode = Keys.Enter Then
            e.SuppressKeyPress = True
            FilterSummaryReportByArbiter()
        End If
    End Sub

    Private Sub FilterSummaryReportByArbiter()
        Try
            ' --- validations ---
            If tbSummaryReportArbiterSearch Is Nothing Then Exit Sub
            If dvgSummaryReport Is Nothing Then Exit Sub

            Dim keyword As String = tbSummaryReportArbiterSearch.Text.Trim()

            ' Nothing loaded yet
            If dvgSummaryReport.DataSource Is Nothing Then
                If lblSummaryReportCount IsNot Nothing Then lblSummaryReportCount.Visible = False
                If lblSummaryReportTotalCount IsNot Nothing Then lblSummaryReportTotalCount.Visible = False
                Exit Sub
            End If

            Dim dt As DataTable = Nothing
            Dim dv As DataView = Nothing
            Dim arbiterColumnName As String = ""

            ' Case 1: DataSource is DataTable
            If TypeOf dvgSummaryReport.DataSource Is DataTable Then
                dt = DirectCast(dvgSummaryReport.DataSource, DataTable)
                dv = dt.DefaultView

                ' Case 2: DataSource is DataView
            ElseIf TypeOf dvgSummaryReport.DataSource Is DataView Then
                dv = DirectCast(dvgSummaryReport.DataSource, DataView)
                dt = dv.Table

                ' Case 3: DataSource is BindingSource wrapping DataTable/DataView
            ElseIf TypeOf dvgSummaryReport.DataSource Is BindingSource Then
                Dim bs As BindingSource = DirectCast(dvgSummaryReport.DataSource, BindingSource)

                If bs.DataSource Is Nothing Then Exit Sub

                If TypeOf bs.DataSource Is DataTable Then
                    dt = DirectCast(bs.DataSource, DataTable)
                    dv = dt.DefaultView
                    bs.DataSource = dv
                ElseIf TypeOf bs.DataSource Is DataView Then
                    dv = DirectCast(bs.DataSource, DataView)
                    dt = dv.Table
                Else
                    Exit Sub
                End If
            Else
                Exit Sub
            End If

            If dt Is Nothing OrElse dv Is Nothing Then Exit Sub
            If dt.Columns.Count = 0 Then Exit Sub

            ' Support either "Arbiter Name" or "Arbiter"
            If dt.Columns.Contains("Arbiter Name") Then
                arbiterColumnName = "Arbiter Name"
            ElseIf dt.Columns.Contains("Arbiter") Then
                arbiterColumnName = "Arbiter"
            Else
                Exit Sub
            End If

            ' Escape special characters for RowFilter
            Dim safeKeyword As String = keyword.Replace("'", "''").Replace("[", "[[]").Replace("%", "[%]").Replace("*", "[*]")

            If String.IsNullOrWhiteSpace(safeKeyword) Then
                dv.RowFilter = String.Empty
            Else
                dv.RowFilter = "[" & arbiterColumnName & "] LIKE '%" & safeKeyword & "%'"
            End If

            dvgSummaryReport.DataSource = dv

            ' Recompute totals based on filtered rows
            UpdateSummaryReportColumnTotals()

        Catch ex As Exception
            MessageBox.Show("Error filtering arbiter name: " & ex.Message,
                            "Filter Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub dvgSummaryReport_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dvgSummaryReport.CellClick
        Try
            If dvgSummaryReport Is Nothing Then Exit Sub
            If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub
            If dvgSummaryReport.Rows Is Nothing OrElse dvgSummaryReport.Rows.Count = 0 Then Exit Sub

            ' Realtime report has text, not count drilldown
            If rbSummaryReportRealtime IsNot Nothing AndAlso rbSummaryReportRealtime.Checked Then Exit Sub

            Dim clickedCol As DataGridViewColumn = dvgSummaryReport.Columns(e.ColumnIndex)
            If clickedCol Is Nothing Then Exit Sub

            Dim clickedHeader As String = Convert.ToString(clickedCol.HeaderText).Trim()

            Dim isMailedCases As Boolean =
            String.Equals(clickedHeader, "Mailed Cases", StringComparison.OrdinalIgnoreCase)

            Dim isCOFCases As Boolean =
            String.Equals(clickedHeader, "Finality Updated Cases", StringComparison.OrdinalIgnoreCase)

            Dim isUpdatedCases As Boolean =
    String.Equals(clickedHeader, "Updated Cases", StringComparison.OrdinalIgnoreCase)

            Dim isScheduledCases As Boolean =
    String.Equals(clickedHeader, "Schedule Used Cases", StringComparison.OrdinalIgnoreCase)

            Dim isThirdCol As Boolean =
            String.Equals(clickedHeader, "Updated Cases", StringComparison.OrdinalIgnoreCase) OrElse
            String.Equals(clickedHeader, "Mailed Cases", StringComparison.OrdinalIgnoreCase) OrElse
            String.Equals(clickedHeader, "Finality Updated Cases", StringComparison.OrdinalIgnoreCase) OrElse
            String.Equals(clickedHeader, "Schedule Used Cases", StringComparison.OrdinalIgnoreCase) OrElse
            String.Equals(clickedHeader, "Disposed Cases Counted", StringComparison.OrdinalIgnoreCase)

            Dim isFourthCol As Boolean =
            String.Equals(clickedHeader, "Total Cases (Updated)", StringComparison.OrdinalIgnoreCase) OrElse
            String.Equals(clickedHeader, "Total Cases (Mailed)", StringComparison.OrdinalIgnoreCase) OrElse
            String.Equals(clickedHeader, "Total Cases (Finality)", StringComparison.OrdinalIgnoreCase) OrElse
            String.Equals(clickedHeader, "Total Cases (Schedule)", StringComparison.OrdinalIgnoreCase) OrElse
            String.Equals(clickedHeader, "Total Cases", StringComparison.OrdinalIgnoreCase)

            If Not isThirdCol AndAlso Not isFourthCol Then Exit Sub

            Dim row As DataGridViewRow = dvgSummaryReport.Rows(e.RowIndex)
            If row Is Nothing OrElse row.IsNewRow Then Exit Sub

            Dim rab As String = Convert.ToString(row.Cells(0).Value).Trim()
            Dim arbiterName As String = Convert.ToString(row.Cells(1).Value).Trim()

            If String.IsNullOrWhiteSpace(rab) OrElse String.IsNullOrWhiteSpace(arbiterName) Then Exit Sub

            ' Handle formatted numeric values like 1,234
            Dim rawVal As String = Convert.ToString(row.Cells(e.ColumnIndex).Value).Trim()
            rawVal = rawVal.Replace(",", "")

            Dim clickedValue As Decimal
            If Not Decimal.TryParse(rawVal, clickedValue) Then Exit Sub
            If clickedValue <= 0D Then Exit Sub

            ' Special drilldown for Mailed Cases column
            If isMailedCases Then
                LoadSummaryReportMailedCasesDecisionMailingDrilldown(rab, arbiterName)
                Exit Sub
            End If

            ' Special drilldown for Finality Updated Cases column
            If isCOFCases Then
                LoadSummaryReportFinalityUpdatedCasesDrilldown(rab, arbiterName)
                Exit Sub
            End If

            ' Special drilldown for Updated Cases column
            If isUpdatedCases Then
                LoadSummaryReportUpdatedCasesDrilldown(rab, arbiterName)
                Exit Sub
            End If

            ' Special drilldown for Schedule Used Cases column
            If isScheduledCases Then
                LoadSummaryReportScheduleUsedCasesDrilldown(rab, arbiterName)
                Exit Sub
            End If

            ' Default drilldown for other Summary Report columns
            LoadSummaryReportDetailDrilldown(rab, arbiterName, e.ColumnIndex)

        Catch ex As Exception
            MessageBox.Show("Error loading detail drilldown: " & ex.Message,
                        "Drilldown Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub LoadSummaryReportScheduleUsedCasesDrilldown(rab As String, arbiterName As String)
        Try
            ' VALIDATION
            If String.IsNullOrWhiteSpace(ms_connection2) Then
                MessageBox.Show("Database connection string is missing.",
                            "Connection Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            If dtpSummaryReportFROM Is Nothing OrElse dtpSummaryReportTO Is Nothing Then
                MessageBox.Show("Summary report date filters are not initialized.",
                            "Initialization Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            If String.IsNullOrWhiteSpace(rab) Then
                MessageBox.Show("Invalid RAB value.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            If String.IsNullOrWhiteSpace(arbiterName) Then
                MessageBox.Show("Invalid arbiter name.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim dateFrom As Date = dtpSummaryReportFROM.Value.Date
            Dim dateTo As Date = dtpSummaryReportTO.Value.Date

            If dateTo < dateFrom Then
                MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            Dim dateToExclusive As Date = dateTo.AddDays(1)

            Dim orgCode As String = rab.Trim().ToUpperInvariant()
            Dim arbiterNameUpper As String = arbiterName.Trim().ToUpperInvariant()

            Dim sql As String =
"SELECT
    d.docket_number AS `Docket Number`,
    d.org_code AS `RAB / Office`,

    c.case_type_code AS `Case Type`,
    c.case_title AS `Case Title`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Filed Date`,

    DATE_FORMAT(ld.date_disposed, '%Y-%m-%d %H:%i:%s') AS `Date Disposed`,
    ld.won_by AS `Won By`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition Type`,

    TRIM(CONCAT_WS(' ', u.fname, NULLIF(u.mname, ''), u.lname)) AS `Arbiter Name`,

    GROUP_CONCAT(
        DISTINCT DATE_FORMAT(pas.available_date, '%Y-%m-%d %H:%i:%s')
        ORDER BY pas.available_date
        SEPARATOR '\n'
    ) AS `Scheduled Date`

FROM ects.cases c

INNER JOIN ects_core.users u
    ON u.user_id = c.process_by

INNER JOIN ects_core.user_roles ur
    ON ur.user_id = u.user_id
   AND ur.role_code = 'LABOR_ARBITER'

INNER JOIN ects.dockets d
    ON d.docket_id = c.docket_id

INNER JOIN ects.docket_tasks dt
    ON dt.case_id = c.case_id
   AND dt.docket_id = c.docket_id
   AND dt.availability_schedule_id IS NOT NULL

INNER JOIN ects.param_availability_schedule pas
    ON pas.availability_schedule_id = dt.availability_schedule_id

LEFT JOIN (
    SELECT 
        dd.docket_id,
        dd.disposition_id,
        dd.disposition_type_id,
        dd.date_disposed,
        dd.won_by
    FROM ects.docket_disposition dd
    INNER JOIN (
        SELECT 
            docket_id, 
            MAX(disposition_id) AS max_disposition_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
        ON x.docket_id = dd.docket_id
       AND x.max_disposition_id = dd.disposition_id
) ld
    ON ld.docket_id = c.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = ld.disposition_type_id

WHERE
    c.process_by IS NOT NULL
    AND c.case_type_code = 'CASE'

    -- Based on FILED DATE so the drilldown count matches the Summary Report cell.
    AND c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToExclusive

    -- Match clicked RAB row.
    AND UPPER(TRIM(d.org_code)) = @OrgCode

    -- Match clicked arbiter from Summary Report row.
    AND UPPER(TRIM(CONCAT_WS(' ', u.fname, NULLIF(u.mname, ''), u.lname))) = @ArbiterName

GROUP BY
    d.docket_number,
    d.org_code,
    c.case_type_code,
    c.case_title,
    c.filed_date,
    ld.date_disposed,
    ld.won_by,
    pdt.disposition_type,
    u.user_id,
    u.fname,
    u.mname,
    u.lname

ORDER BY
    c.filed_date ASC,
    d.docket_number ASC,
    c.case_title ASC;"

            Dim dtResult As New DataTable()

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode
                cmd.Parameters.Add("@ArbiterName", MySqlDbType.VarChar).Value = arbiterNameUpper

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dtResult)
                End Using
            End Using

            If dtResult.Rows.Count = 0 Then
                MessageBox.Show("No schedule used cases found for the selected RAB, arbiter, and filed date range.",
                            "No Records",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information)
            End If

            ShowSummaryReportDetailPopup(
            dtResult,
            "Schedule Used Cases Details - " & rab & " - " & arbiterName
        )

        Catch ex As MySqlException
            MessageBox.Show("MySQL error loading schedule used cases details: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)

        Catch ex As Exception
            MessageBox.Show("Error loading schedule used cases details: " & ex.Message,
                        "Application Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub LoadSummaryReportUpdatedCasesDrilldown(rab As String, arbiterName As String)
        Try
            ' VALIDATION
            If String.IsNullOrWhiteSpace(ms_connection2) Then
                MessageBox.Show("Database connection string is missing.",
                            "Connection Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            If dtpSummaryReportFROM Is Nothing OrElse dtpSummaryReportTO Is Nothing Then
                MessageBox.Show("Summary report date filters are not initialized.",
                            "Initialization Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            If String.IsNullOrWhiteSpace(rab) Then
                MessageBox.Show("Invalid RAB value.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            If String.IsNullOrWhiteSpace(arbiterName) Then
                MessageBox.Show("Invalid arbiter name.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim dateFrom As Date = dtpSummaryReportFROM.Value.Date
            Dim dateTo As Date = dtpSummaryReportTO.Value.Date

            If dateTo < dateFrom Then
                MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            Dim dateToExclusive As Date = dateTo.AddDays(1)

            Dim orgCode As String = rab.Trim().ToUpperInvariant()
            Dim arbiterNameUpper As String = arbiterName.Trim().ToUpperInvariant()

            Dim sql As String =
"SELECT DISTINCT
    d.docket_number AS `Docket Number`,
    d.org_code AS `RAB`,

    c.case_type_code AS `Case Type`,
    c.case_title AS `Case Title`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Filed Date`,

    DATE_FORMAT(ld.date_disposed, '%Y-%m-%d %H:%i:%s') AS `Date Disposed`,
    ld.won_by AS `Won By`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition Type`,

    TRIM(CONCAT_WS(' ', u.fname, NULLIF(u.mname, ''), u.lname)) AS `Arbiter Name`

FROM ects.cases c

INNER JOIN ects_core.users u
    ON u.user_id = c.process_by

INNER JOIN (
    SELECT DISTINCT user_id
    FROM ects_core.user_roles
    WHERE role_code = 'LABOR_ARBITER'
) ur
    ON ur.user_id = u.user_id

INNER JOIN ects.dockets d
    ON d.docket_id = c.docket_id

INNER JOIN (
    SELECT 
        dd.docket_id,
        dd.disposition_id,
        dd.disposition_type_id,
        dd.date_disposed,
        dd.won_by
    FROM ects.docket_disposition dd
    INNER JOIN (
        SELECT 
            docket_id, 
            MAX(disposition_id) AS max_disposition_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
        ON x.docket_id = dd.docket_id
       AND x.max_disposition_id = dd.disposition_id
) ld
    ON ld.docket_id = c.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = ld.disposition_type_id

WHERE
    c.process_by IS NOT NULL
    AND c.case_type_code = 'CASE'

    -- Based on FILED DATE so the drilldown count matches the Summary Report cell.
    AND c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToExclusive

    -- Match clicked RAB row.
    AND UPPER(TRIM(d.org_code)) = @OrgCode

    -- Match clicked arbiter from Summary Report row.
    AND UPPER(TRIM(CONCAT_WS(' ', u.fname, NULLIF(u.mname, ''), u.lname))) = @ArbiterName

ORDER BY
    c.filed_date ASC,
    d.docket_number ASC,
    c.case_title ASC;"

            Dim dt As New DataTable()

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode
                cmd.Parameters.Add("@ArbiterName", MySqlDbType.VarChar).Value = arbiterNameUpper

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using
            End Using

            If dt.Rows.Count = 0 Then
                MessageBox.Show("No updated cases found for the selected RAB, arbiter, and filed date range.",
                            "No Records",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information)
            End If

            ShowSummaryReportDetailPopup(
            dt,
            "Updated Cases Details - " & rab & " - " & arbiterName
        )

        Catch ex As MySqlException
            MessageBox.Show("MySQL error loading updated cases details: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)

        Catch ex As Exception
            MessageBox.Show("Error loading updated cases details: " & ex.Message,
                        "Application Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub LoadSummaryReportFinalityUpdatedCasesDrilldown(rab As String, arbiterName As String)
        Try
            ' VALIDATION
            If String.IsNullOrWhiteSpace(ms_connection2) Then
                MessageBox.Show("Database connection string is missing.",
                            "Connection Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            If dtpSummaryReportFROM Is Nothing OrElse dtpSummaryReportTO Is Nothing Then
                MessageBox.Show("Summary report date filters are not initialized.",
                            "Initialization Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            If String.IsNullOrWhiteSpace(rab) Then
                MessageBox.Show("Invalid RAB value.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            If String.IsNullOrWhiteSpace(arbiterName) Then
                MessageBox.Show("Invalid arbiter name.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim dateFrom As Date = dtpSummaryReportFROM.Value.Date
            Dim dateTo As Date = dtpSummaryReportTO.Value.Date

            If dateTo < dateFrom Then
                MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            Dim dateToExclusive As Date = dateTo.AddDays(1)

            Dim orgCode As String = rab.Trim().ToUpperInvariant()
            Dim arbiterNameUpper As String = arbiterName.Trim().ToUpperInvariant()

            ' Keep this if your Summary Report Finality count also uses this cutoff.
            ' This matches your sample query: AND ld.date_disposed >= '2025-09-01'
            Dim dispositionDateFrom As Date = New Date(2025, 9, 1)

            Dim sql As String =
"SELECT DISTINCT
    d.docket_number AS `Docket Number`,
    d.org_code AS `RAB`,

    c.case_type_code AS `Case Type`,
    c.case_title AS `Case Title`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Date Filed`,

    DATE_FORMAT(ld.date_disposed, '%Y-%m-%d %H:%i:%s') AS `Date Disposed`,
    ld.won_by AS `Won By`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition Type`,

    'UPDATED' AS `Finality Status`,

    fr.entry_ids AS `Entry ID`,
    fr.reference_ids AS `Reference ID`,

    fr.date_issued AS `Date Issued`,
    fr.date_finality AS `Date Finality`,
    fr.dispositive_portion AS `Dispositive Portion`,

    TRIM(CONCAT_WS(' ', u.fname, NULLIF(u.mname, ''), u.lname)) AS `Arbiter`

FROM ects.cases c

INNER JOIN ects_core.users u
    ON u.user_id = c.process_by

INNER JOIN (
    SELECT DISTINCT user_id
    FROM ects_core.user_roles
    WHERE role_code = 'LABOR_ARBITER'
) ur
    ON ur.user_id = u.user_id

INNER JOIN ects.dockets d
    ON d.docket_id = c.docket_id

INNER JOIN (
    SELECT 
        dd.docket_id,
        dd.disposition_id,
        dd.disposition_type_id,
        dd.date_disposed,
        dd.won_by
    FROM ects.docket_disposition dd
    INNER JOIN (
        SELECT 
            docket_id, 
            MAX(disposition_id) AS max_disposition_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
        ON x.docket_id = dd.docket_id
       AND x.max_disposition_id = dd.disposition_id
) ld
    ON ld.docket_id = c.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = ld.disposition_type_id

INNER JOIN (
    SELECT 
        def.docket_id,

        GROUP_CONCAT(
            DISTINCT def.entry_id
            ORDER BY def.entry_id
            SEPARATOR ', '
        ) AS entry_ids,

        GROUP_CONCAT(
            DISTINCT ech.reference_id
            ORDER BY ech.reference_id
            SEPARATOR ', '
        ) AS reference_ids,

        GROUP_CONCAT(
            DISTINCT def.date_issued
            ORDER BY def.date_issued
            SEPARATOR ', '
        ) AS date_issued,

        GROUP_CONCAT(
            DISTINCT def.date_finality
            ORDER BY def.date_finality
            SEPARATOR ', '
        ) AS date_finality,

        GROUP_CONCAT(
            DISTINCT def.dispositive_portion
            ORDER BY def.entry_id
            SEPARATOR '\n---\n'
        ) AS dispositive_portion

    FROM ects.docket_entry_finality def

    INNER JOIN main_nlrc_db.execCOFEX_history ech
        ON ech.entry_id = def.entry_id

    WHERE ech.reference_id IS NOT NULL
      AND TRIM(ech.reference_id) <> ''

    GROUP BY def.docket_id
) fr
    ON fr.docket_id = c.docket_id

WHERE
    c.process_by IS NOT NULL
    AND c.case_type_code = 'CASE'

    -- IMPORTANT:
    -- Based on FILED DATE so the drilldown count matches the Summary Report cell.
    AND c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToExclusive

    -- Same as your summary denominator / sample query.
    AND ld.date_disposed >= @DispositionDateFrom

    -- Match clicked RAB row.
    AND UPPER(TRIM(d.org_code)) = @OrgCode

    -- Match clicked arbiter from Summary Report row.
    AND UPPER(TRIM(CONCAT_WS(' ', u.fname, NULLIF(u.mname, ''), u.lname))) = @ArbiterName

ORDER BY
    ld.date_disposed ASC,
    d.docket_number ASC,
    c.case_title ASC;"

            Dim dt As New DataTable()

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@DispositionDateFrom", MySqlDbType.DateTime).Value = dispositionDateFrom
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode
                cmd.Parameters.Add("@ArbiterName", MySqlDbType.VarChar).Value = arbiterNameUpper

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using
            End Using

            If dt.Rows.Count = 0 Then
                MessageBox.Show("No finality updated cases found for the selected RAB, arbiter, and filed date range.",
                            "No Records",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information)
            End If

            ShowSummaryReportDetailPopup(
            dt,
            "Finality Updated Cases Details - " & rab & " - " & arbiterName
        )

        Catch ex As MySqlException
            MessageBox.Show("MySQL error loading finality updated cases details: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)

        Catch ex As Exception
            MessageBox.Show("Error loading finality updated cases details: " & ex.Message,
                        "Application Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub LoadSummaryReportMailedCasesDecisionMailingDrilldown(rab As String, arbiterName As String)
        Try
            ' VALIDATION
            If String.IsNullOrWhiteSpace(ms_connection2) Then
                MessageBox.Show("Database connection string is missing.",
                            "Connection Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            If dtpSummaryReportFROM Is Nothing OrElse dtpSummaryReportTO Is Nothing Then
                MessageBox.Show("Summary report date filters are not initialized.",
                            "Initialization Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            If String.IsNullOrWhiteSpace(rab) Then
                MessageBox.Show("Invalid RAB value.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            If String.IsNullOrWhiteSpace(arbiterName) Then
                MessageBox.Show("Invalid arbiter name.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim dateFrom As Date = dtpSummaryReportFROM.Value.Date
            Dim dateTo As Date = dtpSummaryReportTO.Value.Date

            If dateTo < dateFrom Then
                MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
                Exit Sub
            End If

            Dim dateToExclusive As Date = dateTo.AddDays(1)

            Dim orgCode As String = rab.Trim().ToUpperInvariant()
            Dim arbiterNameUpper As String = arbiterName.Trim().ToUpperInvariant()

            ' Keep this if your displayed Mailed Cases count also uses this disposition cutoff.
            ' If your summary count uses the date picker FROM instead, change this to:
            ' Dim dispositionDateFrom As Date = dateFrom
            Dim dispositionDateFrom As Date = New Date(2025, 9, 1)

            Dim sql As String =
"SELECT DISTINCT
    d.docket_number AS `Docket Number`,
    d.org_code AS `RAB`,

    c.case_type_code AS `Case Type`,
    c.case_title AS `Case Title`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Filed Date`,

    DATE_FORMAT(ld.date_disposed, '%Y-%m-%d %H:%i:%s') AS `Date Disposed`,
    ld.won_by AS `Won By`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition Type`,

    TRIM(CONCAT_WS(' ', u.fname, NULLIF(u.mname, ''), u.lname)) AS `Labor Arbiter`,

    'MAILED' AS `Mailing Status`

FROM ects.cases c

INNER JOIN ects_core.users u
    ON u.user_id = c.process_by

INNER JOIN (
    SELECT DISTINCT user_id
    FROM ects_core.user_roles
    WHERE role_code = 'LABOR_ARBITER'
) ur
    ON ur.user_id = u.user_id

INNER JOIN ects.dockets d
    ON d.docket_id = c.docket_id

INNER JOIN (
    SELECT
        dd.docket_id,
        dd.disposition_id,
        dd.disposition_type_id,
        dd.date_disposed,
        dd.won_by
    FROM ects.docket_disposition dd
    INNER JOIN (
        SELECT
            docket_id,
            MAX(disposition_id) AS max_disposition_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
        ON x.docket_id = dd.docket_id
       AND x.max_disposition_id = dd.disposition_id
) ld
    ON ld.docket_id = c.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = ld.disposition_type_id

INNER JOIN (
    SELECT DISTINCT
        dmh.docket_id
    FROM main_nlrc_db.decision_mailing_history dmh
    WHERE TRIM(UPPER(dmh.mailing_details)) = 'MAILED'
) mh
    ON mh.docket_id = c.docket_id

WHERE
    c.process_by IS NOT NULL
    AND c.case_type_code = 'CASE'

    -- IMPORTANT:
    -- This is based on FILED DATE so it matches the Summary Report cell count.
    AND c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToExclusive

    -- This follows your supplied query.
    AND ld.date_disposed >= @DispositionDateFrom

    -- Match clicked RAB.
    AND UPPER(TRIM(d.org_code)) = @OrgCode

    -- Match clicked arbiter from Summary Report row.
    AND UPPER(TRIM(CONCAT_WS(' ', u.fname, NULLIF(u.mname, ''), u.lname))) = @ArbiterName

ORDER BY
    c.filed_date ASC,
    d.docket_number ASC,
    c.case_title ASC;"

            Dim dt As New DataTable()

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()

                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = orgCode
                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@DispositionDateFrom", MySqlDbType.DateTime).Value = dispositionDateFrom
                cmd.Parameters.Add("@ArbiterName", MySqlDbType.VarChar).Value = arbiterNameUpper

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using
            End Using

            If dt.Rows.Count = 0 Then
                MessageBox.Show("No mailed cases found for the selected RAB, arbiter, and filed date range.",
                            "No Records",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information)
            End If

            ShowSummaryReportDetailPopup(
            dt,
            "Mailed Cases Details - " & rab & " - " & arbiterName
        )

        Catch ex As MySqlException
            MessageBox.Show("MySQL error loading mailed cases details: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)

        Catch ex As Exception
            MessageBox.Show("Error loading mailed cases details: " & ex.Message,
                        "Application Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub LoadSummaryReportDetailDrilldown(rab As String, arbiterName As String, clickedColumnIndex As Integer)
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Database connection string is missing.",
                        "Connection Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        If dtpSummaryReportFROM Is Nothing OrElse dtpSummaryReportTO Is Nothing Then
            MessageBox.Show("Summary report date filters are not initialized.",
                        "Initialization Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dateFrom As Date = dtpSummaryReportFROM.Value.Date
        Dim dateTo As Date = dtpSummaryReportTO.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dateToExclusive As Date = dateTo.AddDays(1)
        Dim arbiterNameUpper As String = arbiterName.Trim().ToUpperInvariant()
        Dim rabUpper As String = rab.Trim().ToUpperInvariant()

        Dim modeFilter As String = ""
        Dim detailTitle As String = ""

        If rbSummaryReportUpdated IsNot Nothing AndAlso rbSummaryReportUpdated.Checked Then
            If clickedColumnIndex = 2 Then
                modeFilter = "
AND ld.docket_id IS NOT NULL"
                detailTitle = "Updated Cases Details"
            ElseIf clickedColumnIndex = 3 Then
                modeFilter = ""
                detailTitle = "Total Cases Details"
            Else
                Exit Sub
            End If

        ElseIf rbSummaryReportScheduled IsNot Nothing AndAlso rbSummaryReportScheduled.Checked Then
            If clickedColumnIndex = 2 Then
                modeFilter = "
AND ts.case_id IS NOT NULL"
                detailTitle = "Scheduled Cases Details"
            ElseIf clickedColumnIndex = 3 Then
                modeFilter = ""
                detailTitle = "Total Cases Details"
            Else
                Exit Sub
            End If

        ElseIf rbSummaryReportMailed IsNot Nothing AndAlso rbSummaryReportMailed.Checked Then
            If clickedColumnIndex = 2 Then
                modeFilter = "
AND ld.date_disposed >= @DateFrom
AND ld.date_disposed < @DateToExclusive
AND mh.docket_id IS NOT NULL"
                detailTitle = "Mailed Cases Details"
            ElseIf clickedColumnIndex = 3 Then
                ' IMPORTANT: must match summary query Total Cases definition
                modeFilter = "
AND ld.date_disposed >= @DateFrom
AND ld.date_disposed < @DateToExclusive"
                detailTitle = "Total Cases Details"
            Else
                Exit Sub
            End If

        ElseIf rbSummaryReportFinality IsNot Nothing AndAlso rbSummaryReportFinality.Checked Then
            If clickedColumnIndex = 2 Then
                modeFilter = "
AND ld.date_disposed >= @DateFrom
AND ld.date_disposed < @DateToExclusive
AND fr.docket_id IS NOT NULL"
                detailTitle = "Finality Updated Cases Details"
            ElseIf clickedColumnIndex = 3 Then
                ' IMPORTANT: must match summary query Total Cases definition
                modeFilter = "
AND ld.date_disposed >= @DateFrom
AND ld.date_disposed < @DateToExclusive"
                detailTitle = "Total Cases Details"
            Else
                Exit Sub
            End If

        ElseIf rbSummaryReportDelayed IsNot Nothing AndAlso rbSummaryReportDelayed.Checked Then
            If clickedColumnIndex = 2 Then
                modeFilter = "
AND ld.docket_id IS NOT NULL
AND ld.date_disposed IS NOT NULL
AND ld.created_date IS NOT NULL
AND DATE(ld.created_date) >= @DateFrom
AND DATE(ld.created_date) < @DateToExclusive"
                detailTitle = "Delayed Cases Details"
            ElseIf clickedColumnIndex = 3 Then
                modeFilter = ""
                detailTitle = "Total Cases Details"
            Else
                Exit Sub
            End If

        Else
            Exit Sub
        End If

        Dim sql As String =
"SELECT
    d.docket_number AS `Docket Number`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Filed Date`,
    TRIM(CONCAT_WS(' ', u.fname, NULLIF(u.mname, ''), u.lname)) AS `Labor Arbiter`,
    IFNULL(ld.amount_awarded, 0) AS `Award`,
    COALESCE(NULLIF(TRIM(pdt.disposition_type), ''), 'Pending') AS `Status`
FROM ects.cases c
INNER JOIN ects.dockets d
    ON d.docket_id = c.docket_id
INNER JOIN ects_core.users u
    ON u.user_id = c.process_by
INNER JOIN (
    SELECT DISTINCT user_id
    FROM ects_core.user_roles
    WHERE role_code = 'LABOR_ARBITER'
) ur
    ON ur.user_id = u.user_id
LEFT JOIN (
    SELECT
        dd.disposition_id,
        dd.docket_id,
        dd.disposition_type_id,
        dd.date_disposed,
        dd.created_date,
        dd.amount_awarded
    FROM ects.docket_disposition dd
    INNER JOIN (
        SELECT docket_id, MAX(disposition_id) AS max_disposition_id
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) x
        ON x.docket_id = dd.docket_id
       AND x.max_disposition_id = dd.disposition_id
) ld
    ON ld.docket_id = c.docket_id
LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = ld.disposition_type_id
LEFT JOIN (
    SELECT DISTINCT
        dt.case_id,
        dt.docket_id
    FROM ects.docket_tasks dt
    WHERE dt.availability_schedule_id IS NOT NULL
) ts
    ON ts.case_id = c.case_id
   AND ts.docket_id = c.docket_id
LEFT JOIN (
    SELECT DISTINCT dmh.docket_id
    FROM main_nlrc_db.decision_mailing_history dmh
    WHERE TRIM(UPPER(dmh.mailing_details)) = 'MAILED'
) mh
    ON mh.docket_id = c.docket_id
LEFT JOIN (
    SELECT DISTINCT def.docket_id
    FROM ects.docket_entry_finality def
    INNER JOIN main_nlrc_db.execCOFEX_history ech
        ON ech.entry_id = def.entry_id
    WHERE ech.reference_id IS NOT NULL
      AND TRIM(ech.reference_id) <> ''
) fr
    ON fr.docket_id = c.docket_id
WHERE
    c.process_by IS NOT NULL
    AND c.case_type_code = 'CASE'
    AND c.filed_date >= @DateFrom
    AND c.filed_date < @DateToExclusive
    AND UPPER(TRIM(d.org_code)) = @OrgCode
    AND UPPER(TRIM(CONCAT_WS(' ', u.fname, NULLIF(u.mname, ''), u.lname))) = @ArbiterName
    " & modeFilter & "
ORDER BY
    c.filed_date DESC,
    d.docket_number ASC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.CommandType = CommandType.Text
                cmd.Parameters.Clear()
                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = rabUpper
                cmd.Parameters.Add("@ArbiterName", MySqlDbType.VarChar).Value = arbiterNameUpper

                Dim dt As New DataTable()

                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                ShowSummaryReportDetailPopup(dt, detailTitle & " - " & rab & " - " & arbiterName)

            End Using

        Catch ex As MySqlException
            MessageBox.Show("MySQL error loading summary report details: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)

        Catch ex As Exception
            MessageBox.Show("Error loading summary report details: " & ex.Message,
                        "Application Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub ShowSummaryReportDetailPopup(dt As DataTable, title As String)
        Dim frm As New Form()
        Dim dgv As New DataGridView()

        frm.Text = title
        frm.StartPosition = FormStartPosition.CenterParent
        frm.Size = New Size(1000, 600)
        frm.MinimizeBox = False
        frm.MaximizeBox = False

        dgv.Dock = DockStyle.Fill
        dgv.DataSource = dt
        dgv.ReadOnly = True
        dgv.AllowUserToAddRows = False
        dgv.AllowUserToDeleteRows = False
        dgv.RowHeadersVisible = False
        dgv.SelectionMode = DataGridViewSelectionMode.CellSelect
        dgv.MultiSelect = True
        dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
        dgv.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells

        If dgv.Columns.Contains("Award") Then
            dgv.Columns("Award").DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
            dgv.Columns("Award").DefaultCellStyle.Format = "N2"
        End If

        frm.Controls.Add(dgv)
        frm.ShowDialog(Me)
    End Sub

    Private Sub DynamicGridSearch_TextChanged(sender As Object, e As EventArgs) _
    Handles tbnIndustryClassSearch.TextChanged,
            tbOthersSearch.TextChanged,
            tbSBLBSearch.TextChanged,
            tbLocalOFWSearch.TextChanged,
            tbSPMSearch.TextChanged,
            tbGADSearch.TextChanged,
            tbCOFSearch.TextChanged,
            tbMailingSearch.TextChanged,
            tbDispositionSearch.TextChanged,
            tbCAASearch.TextChanged,
            tbEditsSearch.TextChanged,
            tbCaseFilingSearch.TextChanged,
            tbITStaffPerformanceSearch.TextChanged

        Try
            Dim tb As Control = TryCast(sender, Control)
            If tb Is Nothing Then Exit Sub

            Dim targetGrid As DataGridView = ResolveSearchTargetGrid(tb)
            If targetGrid Is Nothing Then Exit Sub

            ApplyGridSearchFilter(targetGrid, tb.Text)

        Catch ex As Exception
            MessageBox.Show("Error while searching grid: " & ex.Message,
                        "Search Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function ResolveSearchTargetGrid(tb As Control) As DataGridView
        If tb Is Nothing Then Return Nothing

        Select Case tb.Name
            Case "tbnIndustryClassSearch"
                Return dvgIndustryClass
            Case "tbOthersSearch"
                Return dvgOtherCategories
            Case "tbSBLBSearch"
                Return dvgSeabasedLandbased
            Case "tbLocalOFWSearch"
                Return dvgLocalOFW
            Case "tbSPMSearch"
                Return dvgSalaryPaymentMethod
            Case "tbGADSearch"
                Return dvgGenderAndDevelopment
            Case "tbCOFSearch"
                Return dvgCertificateofFinality
            Case "tbMailingSearch"
                Return dvgWithMailing
            Case "tbDispositionSearch"
                Return dvgDisposition
            Case "tbCAASearch"
                Return dvgCauseandAction
            Case "tbEditsSearch"
                Return dvgEditsandDisposition
            Case "tbCaseFilingSearch"
                Return dvgCaseFiling
            Case "tbITStaffPerformanceSearch"
                Return dvgITStaffPerformance
            Case Else
                Return Nothing
        End Select
    End Function

    Private Sub ApplyGridSearchFilter(targetGrid As DataGridView, keyword As String)
        If targetGrid Is Nothing Then Exit Sub

        Dim searchText As String = If(keyword, "").Trim()

        ' If grid is NOT databound, use manual row visibility filtering
        If targetGrid.DataSource Is Nothing Then
            ApplyGridSearchFilterManual(targetGrid, searchText)
            Exit Sub
        End If

        Dim dv As DataView = Nothing
        Dim dt As DataTable = Nothing

        If TypeOf targetGrid.DataSource Is DataTable Then
            dt = DirectCast(targetGrid.DataSource, DataTable)
            dv = dt.DefaultView

        ElseIf TypeOf targetGrid.DataSource Is DataView Then
            dv = DirectCast(targetGrid.DataSource, DataView)
            dt = dv.Table

        ElseIf TypeOf targetGrid.DataSource Is BindingSource Then
            Dim bs As BindingSource = DirectCast(targetGrid.DataSource, BindingSource)

            If bs.DataSource Is Nothing Then
                ApplyGridSearchFilterManual(targetGrid, searchText)
                Exit Sub
            End If

            If TypeOf bs.DataSource Is DataTable Then
                dt = DirectCast(bs.DataSource, DataTable)
                dv = dt.DefaultView
                bs.DataSource = dv
            ElseIf TypeOf bs.DataSource Is DataView Then
                dv = DirectCast(bs.DataSource, DataView)
                dt = dv.Table
            Else
                ApplyGridSearchFilterManual(targetGrid, searchText)
                Exit Sub
            End If
        Else
            ApplyGridSearchFilterManual(targetGrid, searchText)
            Exit Sub
        End If

        If dt Is Nothing OrElse dv Is Nothing Then Exit Sub
        If dt.Columns.Count = 0 Then Exit Sub

        Dim searchableColumns As New List(Of String)

        Dim rabColumn As String = FindFirstExistingColumn(dt, "RAB", "Rab", "org_code", "Org Code")
        Dim arbiterColumn As String = FindFirstExistingColumn(dt, "Labor Arbiter", "LABOR ARBITER", "Arbiter", "Arbiter Name", "Full Name", "LA")
        Dim docketColumn As String = FindFirstExistingColumn(dt, "Docket Number", "docket_number", "Docket No", "Docket #")
        Dim processedByColumn As String = FindFirstExistingColumn(dt, "Processed by", "Processed By", "process_by")
        Dim creatorColumn As String = FindFirstExistingColumn(dt, "Creator", "Created By", "created_by")
        Dim respondingPersonnelColumn As String = FindFirstExistingColumn(dt, "Responding Personnel", "Responding personnel")
        Dim editedByColumn As String = FindFirstExistingColumn(dt, "Edited by", "Edited By", "edited_by")

        If Not String.IsNullOrWhiteSpace(rabColumn) Then searchableColumns.Add(rabColumn)
        If Not String.IsNullOrWhiteSpace(arbiterColumn) Then searchableColumns.Add(arbiterColumn)
        If Not String.IsNullOrWhiteSpace(docketColumn) Then searchableColumns.Add(docketColumn)
        If Not String.IsNullOrWhiteSpace(processedByColumn) Then searchableColumns.Add(processedByColumn)
        If Not String.IsNullOrWhiteSpace(creatorColumn) Then searchableColumns.Add(creatorColumn)
        If Not String.IsNullOrWhiteSpace(respondingPersonnelColumn) Then searchableColumns.Add(respondingPersonnelColumn)
        If Not String.IsNullOrWhiteSpace(editedByColumn) Then searchableColumns.Add(editedByColumn)

        Dim safeKeyword As String = EscapeRowFilterValue(searchText)

        If String.IsNullOrWhiteSpace(safeKeyword) Then
            dv.RowFilter = String.Empty
        Else
            Dim filters As New List(Of String)

            For Each colName As String In searchableColumns.Distinct(StringComparer.OrdinalIgnoreCase)
                filters.Add("CONVERT([" & colName & "], 'System.String') LIKE '%" & safeKeyword & "%'")
            Next

            If filters.Count = 0 Then
                dv.RowFilter = String.Empty
                Exit Sub
            End If

            dv.RowFilter = String.Join(" OR ", filters)
        End If

        targetGrid.DataSource = dv
    End Sub

    Private Sub ApplyGridSearchFilterManual(targetGrid As DataGridView, keyword As String)
        If targetGrid Is Nothing Then Exit Sub
        If targetGrid.Columns Is Nothing OrElse targetGrid.Columns.Count = 0 Then Exit Sub
        If targetGrid.Rows Is Nothing OrElse targetGrid.Rows.Count = 0 Then Exit Sub

        Dim searchText As String = If(keyword, "").Trim().ToUpperInvariant()

        Dim candidateColumnNames As String() = {
        "RAB", "Rab", "org_code", "Org Code",
        "Labor Arbiter", "LABOR ARBITER", "Arbiter", "Arbiter Name", "Full Name", "LA",
        "Docket Number", "docket_number", "Docket No", "Docket #",
        "Processed by", "Processed By", "process_by",
        "Creator", "Created By", "created_by",
        "Responding Personnel", "Responding personnel",
        "Edited by", "Edited By", "edited_by"
    }

        Dim searchableIndexes As New List(Of Integer)

        For Each name As String In candidateColumnNames
            For Each col As DataGridViewColumn In targetGrid.Columns
                If col IsNot Nothing AndAlso
               String.Equals(col.HeaderText.Trim(), name.Trim(), StringComparison.OrdinalIgnoreCase) Then
                    If Not searchableIndexes.Contains(col.Index) Then
                        searchableIndexes.Add(col.Index)
                    End If
                End If
            Next
        Next

        For Each row As DataGridViewRow In targetGrid.Rows
            If row Is Nothing OrElse row.IsNewRow Then Continue For

            If String.IsNullOrWhiteSpace(searchText) Then
                row.Visible = True
                Continue For
            End If

            Dim matched As Boolean = False

            For Each colIndex As Integer In searchableIndexes
                Dim cellValue As String = ""
                If row.Cells(colIndex).Value IsNot Nothing AndAlso row.Cells(colIndex).Value IsNot DBNull.Value Then
                    cellValue = row.Cells(colIndex).Value.ToString()
                End If

                If cellValue.ToUpperInvariant().Contains(searchText) Then
                    matched = True
                    Exit For
                End If
            Next

            row.Visible = matched
        Next
    End Sub

    Private Function FindFirstExistingColumn(dt As DataTable, ParamArray candidateNames() As String) As String
        If dt Is Nothing Then Return ""
        If dt.Columns Is Nothing OrElse dt.Columns.Count = 0 Then Return ""

        For Each candidate As String In candidateNames
            For Each col As DataColumn In dt.Columns
                If String.Equals(col.ColumnName.Trim(), candidate.Trim(), StringComparison.OrdinalIgnoreCase) Then
                    Return col.ColumnName
                End If
            Next
        Next

        Return ""
    End Function

    Private Function EscapeRowFilterValue(value As String) As String
        If value Is Nothing Then Return ""

        Return value.Replace("'", "''") _
                .Replace("[", "[[]") _
                .Replace("]", "[]]") _
                .Replace("%", "[%]") _
                .Replace("*", "[*]")
    End Function

    ' ==========================================
    ' Export helper classes
    ' ==========================================
    Private Class ExportGridEntry
        Public Property Name As String
        Public Property Grid As DataGridView
    End Class

    Private Class ExportOption
        Public Property DisplayName As String
        Public Property Items As List(Of ExportGridEntry)

        Public Overrides Function ToString() As String
            Return DisplayName
        End Function
    End Class

    ' ==========================================
    ' Export button
    ' ==========================================
    Private Sub btnExport_Click(sender As Object, e As EventArgs) Handles btnExport.Click
        Try
            Dim options As List(Of ExportOption) = GetAvailableExportOptions()

            ' VALIDATION
            If options Is Nothing OrElse options.Count = 0 Then
                MessageBox.Show("There is no grid with data available for export.",
                                "No Data",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Information)
                Exit Sub
            End If

            Dim selectedOption As ExportOption = PromptExportOption(options)
            If selectedOption Is Nothing Then Exit Sub

            ExportSelectedOptionToXlsx(selectedOption)

        Catch ex As Exception
            MessageBox.Show("Error while exporting data: " & ex.Message,
                            "Export Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
        End Try
    End Sub

    ' ==========================================
    ' Build available export options
    ' ==========================================
    Private Function GetAvailableExportOptions() As List(Of ExportOption)
        Dim options As New List(Of ExportOption)

        AddSingleExportOption(options, "Viewer Usage", dvgViewerUsage)
        AddSingleExportOption(options, "Raffle Change", dvgRaffleChange)
        AddSingleExportOption(options, "Raffle and Transfer", dvgRaffleandTransfer)
        AddSingleExportOption(options, "Case Filing", dvgCaseFiling)
        AddSingleExportOption(options, "Edit and Disposition", dvgEditsandDisposition)
        AddSingleExportOption(options, "Summary Report", dvgSummaryReport)
        AddSingleExportOption(options, "Cause and Action", dvgCauseandAction)
        AddSingleExportOption(options, "Industry Class", dvgIndustryClass)
        AddSingleExportOption(options, "Other Categories", dvgOtherCategories)
        AddSingleExportOption(options, "Seabased / Landbased", dvgSeabasedLandbased)
        AddSingleExportOption(options, "Local / OFW", dvgLocalOFW)
        AddSingleExportOption(options, "Salary Payment Method", dvgSalaryPaymentMethod)
        AddSingleExportOption(options, "Gender and Development", dvgGenderAndDevelopment)
        AddSingleExportOption(options, "Case / RFA", dgvCaseRFA)
        AddSingleExportOption(options, "Dispositive Records", dvgDisposition)
        AddSingleExportOption(options, "Case Breakdown", dvgCaseBreakdown)
        AddSingleExportOption(options, "Mailing", dvgWithMailing)
        AddSingleExportOption(options, "Certificate of Finality", dvgCertificateofFinality)
        AddSingleExportOption(options, "Complainant Search", dvgComplainantSearch)
        AddSingleExportOption(options, "Respondent Search", dvgRespondentSearch)
        AddSingleExportOption(options, "Internet Usage", dvgInternetUsage)
        AddSingleExportOption(options, "Ticketing System", dvgTicketingSystem)
        AddSingleExportOption(options, "Login History", dgvLoginHistory)
        AddSingleExportOption(options, "Complainant Position", dvgComplainantPosition)

        ' Online Framework shown as ONE option in the combobox
        Dim onlineFrameworkItems As New List(Of ExportGridEntry)

        If GridHasExportableData(dvgOnlineFrameworkActive) Then
            onlineFrameworkItems.Add(New ExportGridEntry With {
                .Name = "Online Framework - Active",
                .Grid = dvgOnlineFrameworkActive
            })
        End If

        If GridHasExportableData(dvgOnlineFrameworkInactive) Then
            onlineFrameworkItems.Add(New ExportGridEntry With {
                .Name = "Online Framework - Inactive",
                .Grid = dvgOnlineFrameworkInactive
            })
        End If

        If onlineFrameworkItems.Count > 0 Then
            options.Add(New ExportOption With {
                .DisplayName = "Online Framework",
                .Items = onlineFrameworkItems
            })
        End If

        Return options
    End Function

    Private Sub AddSingleExportOption(options As List(Of ExportOption), displayName As String, grid As DataGridView)
        ' VALIDATION
        If options Is Nothing Then Exit Sub
        If String.IsNullOrWhiteSpace(displayName) Then Exit Sub
        If grid Is Nothing Then Exit Sub
        If Not GridHasExportableData(grid) Then Exit Sub

        Dim items As New List(Of ExportGridEntry)
        items.Add(New ExportGridEntry With {
            .Name = displayName,
            .Grid = grid
        })

        options.Add(New ExportOption With {
            .DisplayName = displayName,
            .Items = items
        })
    End Sub

    Private Function GridHasExportableData(grid As DataGridView) As Boolean
        ' VALIDATION
        If grid Is Nothing Then Return False
        If grid.Rows Is Nothing Then Return False

        For Each row As DataGridViewRow In grid.Rows
            If row IsNot Nothing AndAlso Not row.IsNewRow Then
                Return True
            End If
        Next

        Return False
    End Function

    ' ==========================================
    ' Prompt window with combobox
    ' ==========================================
    Private Function PromptExportOption(options As List(Of ExportOption)) As ExportOption
        ' VALIDATION
        If options Is Nothing OrElse options.Count = 0 Then Return Nothing

        Using frm As New System.Windows.Forms.Form()
            Using lbl As New System.Windows.Forms.Label()
                Using cmb As New System.Windows.Forms.ComboBox()
                    Using btnOk As New System.Windows.Forms.Button()
                        Using btnCancel As New System.Windows.Forms.Button()

                            frm.Text = "Choose Data to Export"
                            frm.StartPosition = FormStartPosition.CenterParent
                            frm.FormBorderStyle = FormBorderStyle.FixedDialog
                            frm.MinimizeBox = False
                            frm.MaximizeBox = False
                            frm.ShowInTaskbar = False
                            frm.ClientSize = New Size(420, 140)

                            lbl.AutoSize = True
                            lbl.Text = "Select a DataGridView to export:"
                            lbl.Location = New Point(20, 20)

                            cmb.DropDownStyle = ComboBoxStyle.DropDownList
                            cmb.Location = New Point(20, 45)
                            cmb.Width = 370

                            cmb.DataSource = Nothing
                            cmb.DisplayMember = ""
                            cmb.DataSource = options
                            cmb.DisplayMember = "DisplayName"

                            If cmb.Items.Count > 0 Then
                                cmb.SelectedIndex = 0
                            End If

                            btnOk.Text = "Export"
                            btnOk.Width = 90
                            btnOk.Location = New Point(205, 85)
                            btnOk.DialogResult = DialogResult.OK

                            btnCancel.Text = "Cancel"
                            btnCancel.Width = 90
                            btnCancel.Location = New Point(300, 85)
                            btnCancel.DialogResult = DialogResult.Cancel

                            frm.Controls.Add(lbl)
                            frm.Controls.Add(cmb)
                            frm.Controls.Add(btnOk)
                            frm.Controls.Add(btnCancel)

                            frm.AcceptButton = btnOk
                            frm.CancelButton = btnCancel

                            If frm.ShowDialog(Me) = DialogResult.OK Then
                                Return TryCast(cmb.SelectedItem, ExportOption)
                            End If

                        End Using
                    End Using
                End Using
            End Using
        End Using

        Return Nothing
    End Function
    ' ==========================================
    ' XLSX export handler
    ' ==========================================
    Private Sub ExportSelectedOptionToXlsx(selectedOption As ExportOption)
        ' VALIDATION
        If selectedOption Is Nothing Then Exit Sub
        If selectedOption.Items Is Nothing OrElse selectedOption.Items.Count = 0 Then Exit Sub

        Using sfd As New SaveFileDialog()
            sfd.Title = "Save Excel File"
            sfd.Filter = "Excel Workbook (*.xlsx)|*.xlsx"
            sfd.FileName = SanitizeFileName(selectedOption.DisplayName) & ".xlsx"
            sfd.RestoreDirectory = True

            If sfd.ShowDialog(Me) <> DialogResult.OK Then Exit Sub

            Using wb As New XLWorkbook()
                For Each item As ExportGridEntry In selectedOption.Items
                    If item Is Nothing OrElse item.Grid Is Nothing Then Continue For
                    If Not GridHasExportableData(item.Grid) Then Continue For

                    AddGridToWorkbook(wb, item.Grid, item.Name)
                Next

                If wb.Worksheets.Count = 0 Then
                    MessageBox.Show("No data was exported.",
                                    "Export Result",
                                    MessageBoxButtons.OK,
                                    MessageBoxIcon.Information)
                    Exit Sub
                End If

                wb.SaveAs(sfd.FileName)
            End Using

            MessageBox.Show("Export completed successfully.",
                            "Export Complete",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information)
        End Using
    End Sub

    Private Sub AddGridToWorkbook(wb As XLWorkbook, grid As DataGridView, desiredSheetName As String)
        ' VALIDATION
        If wb Is Nothing Then Exit Sub
        If grid Is Nothing Then Exit Sub
        If String.IsNullOrWhiteSpace(desiredSheetName) Then desiredSheetName = "Export"

        Dim visibleColumns As New List(Of DataGridViewColumn)

        For Each col As DataGridViewColumn In grid.Columns
            If col IsNot Nothing AndAlso col.Visible Then
                visibleColumns.Add(col)
            End If
        Next

        visibleColumns.Sort(Function(a, b) a.DisplayIndex.CompareTo(b.DisplayIndex))

        If visibleColumns.Count = 0 Then Exit Sub

        Dim sheetName As String = GetUniqueWorksheetName(wb, desiredSheetName)
        Dim ws = wb.Worksheets.Add(sheetName)

        Dim currentRow As Integer = 1
        Dim currentCol As Integer = 1

        ' Header row
        For Each col As DataGridViewColumn In visibleColumns
            ws.Cell(currentRow, currentCol).Value = If(col.HeaderText, "")
            ws.Cell(currentRow, currentCol).Style.Font.Bold = True
            currentCol += 1
        Next

        ' Data rows
        currentRow = 2

        For Each row As DataGridViewRow In grid.Rows
            If row Is Nothing OrElse row.IsNewRow Then Continue For

            currentCol = 1

            For Each col As DataGridViewColumn In visibleColumns
                Dim value As Object = row.Cells(col.Index).Value

                If value Is Nothing OrElse value Is DBNull.Value Then
                    ws.Cell(currentRow, currentCol).Value = ""
                ElseIf TypeOf value Is Date OrElse TypeOf value Is DateTime Then
                    ws.Cell(currentRow, currentCol).Value = CDate(value)
                ElseIf TypeOf value Is Boolean Then
                    ws.Cell(currentRow, currentCol).Value = CBool(value)
                ElseIf IsNumeric(value) Then
                    Dim num As Double
                    If Double.TryParse(value.ToString(), num) Then
                        ws.Cell(currentRow, currentCol).Value = num
                    Else
                        ws.Cell(currentRow, currentCol).Value = value.ToString()
                    End If
                Else
                    ws.Cell(currentRow, currentCol).Value = value.ToString()
                End If

                currentCol += 1
            Next

            currentRow += 1
        Next

        ' Style / usability
        Dim usedRange = ws.RangeUsed()
        If usedRange IsNot Nothing Then
            usedRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center
            ws.SheetView.FreezeRows(1)
            ws.Columns().AdjustToContents()
        End If
    End Sub

    Private Function GetUniqueWorksheetName(wb As XLWorkbook, desiredName As String) As String
        ' VALIDATION
        If wb Is Nothing Then Return "Sheet1"

        Dim baseName As String = SanitizeWorksheetName(desiredName)
        If String.IsNullOrWhiteSpace(baseName) Then baseName = "Sheet"

        Dim finalName As String = baseName
        Dim i As Integer = 2

        While wb.Worksheets.Any(Function(s) String.Equals(s.Name, finalName, StringComparison.OrdinalIgnoreCase))
            Dim suffix As String = " (" & i.ToString() & ")"
            Dim trimmedBase As String = baseName

            If trimmedBase.Length + suffix.Length > 31 Then
                trimmedBase = trimmedBase.Substring(0, Math.Max(1, 31 - suffix.Length))
            End If

            finalName = trimmedBase & suffix
            i += 1
        End While

        Return finalName
    End Function

    Private Function SanitizeWorksheetName(name As String) As String
        If String.IsNullOrWhiteSpace(name) Then Return "Sheet"

        Dim result As String = name.Trim()

        Dim invalidChars() As Char = {":"c, "\"c, "/"c, "?"c, "*"c, "["c, "]"c}
        For Each ch As Char In invalidChars
            result = result.Replace(ch, "_"c)
        Next

        result = result.Replace(vbCr, " ").Replace(vbLf, " ").Trim()

        If result.Length > 31 Then
            result = result.Substring(0, 31)
        End If

        If String.IsNullOrWhiteSpace(result) Then
            result = "Sheet"
        End If

        Return result
    End Function

    Private Function SanitizeFileName(fileName As String) As String
        If String.IsNullOrWhiteSpace(fileName) Then Return "Export"

        Dim badChars() As Char = Path.GetInvalidFileNameChars()
        Dim cleanName As String = fileName

        For Each ch As Char In badChars
            cleanName = cleanName.Replace(ch, "_"c)
        Next

        Return cleanName.Trim()
    End Function

    '==========================================================
    ' GENERIC ROW-INCREMENTAL GRID LOADER
    '==========================================================
    Private Class RowIncrementalLoader
        Private ReadOnly _owner As Home
        Private ReadOnly _grid As DataGridView
        Private ReadOnly _rowLabel As Label
        Private ReadOnly _rowPrefix As String
        Private ReadOnly _totalLabel As Label
        Private ReadOnly _totalPrefix As String
        Private ReadOnly _rowsPerTick As Integer
        Private ReadOnly _tickMs As Integer

        Private _full As DataTable = Nothing
        Private _view As DataTable = Nothing
        Private _nextRowIndex As Integer = 0
        Private _timer As System.Windows.Forms.Timer = Nothing
        Private _isLoading As Boolean = False
        Private _cancelRequested As Boolean = False
        Private _loadingMessage As String = "Loading data..."

        Public Sub New(owner As Home,
                       grid As DataGridView,
                       rowLabel As Label,
                       rowPrefix As String,
                       Optional totalLabel As Label = Nothing,
                       Optional totalPrefix As String = "",
                       Optional rowsPerTick As Integer = 50,
                       Optional tickMs As Integer = 300)

            _owner = owner
            _grid = grid
            _rowLabel = rowLabel
            _rowPrefix = rowPrefix
            _totalLabel = totalLabel
            _totalPrefix = totalPrefix
            _rowsPerTick = rowsPerTick
            _tickMs = tickMs
        End Sub

        Public ReadOnly Property IsLoading As Boolean
            Get
                Return _isLoading
            End Get
        End Property

        Public Sub Reset()
            _cancelRequested = False
            _isLoading = False
            _nextRowIndex = 0

            [Stop]()

            _full = Nothing
            _view = Nothing

            If _grid IsNot Nothing Then
                _grid.DataSource = Nothing
                _grid.Rows.Clear()
                _grid.Columns.Clear()
                _grid.Refresh()
            End If

            If _rowLabel IsNot Nothing Then
                _rowLabel.Text = _rowPrefix & "0"
            End If

            If _totalLabel IsNot Nothing Then
                _totalLabel.Text = _totalPrefix & "0"
            End If
        End Sub

        Public Sub Cancel()
            _cancelRequested = True
            [Stop]()
            _isLoading = False
            SetProgress(False)
        End Sub

        Public Sub Start(fullTable As DataTable, Optional loadingMessage As String = "Loading data...")
            If _grid Is Nothing Then Throw New Exception("Grid is not initialized.")
            If fullTable Is Nothing Then Throw New Exception("Full table is Nothing.")

            Reset()

            _full = fullTable
            _view = _full.Clone()
            _nextRowIndex = 0
            _loadingMessage = loadingMessage

            _isLoading = True
            _cancelRequested = False

            _grid.Enabled = False
            _grid.Cursor = Cursors.WaitCursor

            BindBaseView()
            SetProgress(True)

            _timer = New System.Windows.Forms.Timer()
            _timer.Interval = _tickMs
            AddHandler _timer.Tick, AddressOf OnTick
            _timer.Start()
        End Sub

        Private Sub BindBaseView()
            If _grid Is Nothing OrElse _view Is Nothing Then Exit Sub

            _grid.SuspendLayout()
            Try
                _grid.DataSource = Nothing
                _grid.AutoGenerateColumns = True
                _grid.DataSource = _view
                _grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                _grid.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            Finally
                _grid.ResumeLayout()
            End Try
        End Sub

        Private Sub [Stop]()
            If _timer Is Nothing Then Exit Sub

            Try
                RemoveHandler _timer.Tick, AddressOf OnTick
                _timer.Stop()
                _timer.Dispose()
            Catch
            End Try

            _timer = Nothing
        End Sub

        Private Sub OnTick(sender As Object, e As EventArgs)
            If _cancelRequested Then
                FinishLoading(False)
                Exit Sub
            End If

            If _full Is Nothing OrElse _view Is Nothing Then
                FinishLoading(False)
                Exit Sub
            End If

            Dim added As Integer = 0

            _grid.SuspendLayout()
            Try
                While _nextRowIndex < _full.Rows.Count AndAlso added < _rowsPerTick
                    _view.ImportRow(_full.Rows(_nextRowIndex))
                    _nextRowIndex += 1
                    added += 1
                End While
            Finally
                _grid.ResumeLayout()
            End Try

            UpdateLabels()
            SetProgress(True)

            If _nextRowIndex >= _full.Rows.Count Then
                FinishLoading(True)
            End If
        End Sub

        Private Sub FinishLoading(success As Boolean)
            [Stop]()
            _isLoading = False

            If _grid IsNot Nothing Then
                _grid.Enabled = True
                _grid.Cursor = Cursors.Default
            End If

            If success AndAlso _grid IsNot Nothing Then
                _grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                _grid.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            End If

            SetProgress(False)
            UpdateLabels()
        End Sub

        Private Sub UpdateLabels()
            If _owner Is Nothing OrElse _grid Is Nothing OrElse _rowLabel Is Nothing Then Exit Sub

            If _totalLabel IsNot Nothing AndAlso Not String.IsNullOrWhiteSpace(_totalPrefix) Then
                _owner.UpdateGridRowCountLabel(_grid, _rowLabel, _rowPrefix, _totalLabel, _totalPrefix)
            Else
                _owner.UpdateGridRowCountLabel(_grid, _rowLabel, _rowPrefix)
            End If
        End Sub

        Private Sub SetProgress(isVisible As Boolean)
            If _rowLabel Is Nothing Then Exit Sub

            If isVisible Then
                Dim totalRows As Integer = If(_full Is Nothing, 0, _full.Rows.Count)
                _rowLabel.Text = $"{_loadingMessage} {_nextRowIndex:N0} / {totalRows:N0} rows"
            Else
                UpdateLabels()
            End If
        End Sub
    End Class

    Private Sub btnComplaintPositionSearch_Click(sender As Object, e As EventArgs) Handles btnComplaintPositionSearch.Click
        Dim controllerName As String =
        If(btnComplaintPositionSearch.Name.StartsWith("btn"),
           btnComplaintPositionSearch.Name.Substring(3),
           btnComplaintPositionSearch.Name)

        Dim routeName As String = ""

        Try
            If rbComplainantPositionCaseRecord.Checked Then
                routeName = rbComplainantPositionCaseRecord.Name & " / " & btnComplaintPositionSearch.Name
            ElseIf rbComplainantPositionPartyDetails.Checked Then
                routeName = rbComplainantPositionPartyDetails.Name & " / " & btnComplaintPositionSearch.Name
            Else
                routeName = btnComplaintPositionSearch.Name
            End If

            Dim dateErrorMessage As String = ""

            If Not ValidateComplainantPositionDateRange(dateErrorMessage) Then
                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                BuildComplainantPositionAuditParams(0),
                "FAILED",
                dateErrorMessage
            )

                MessageBox.Show(dateErrorMessage,
                            "Invalid Date Range",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)

                Exit Sub
            End If

            If rbComplainantPositionCaseRecord.Checked Then
                LoadComplainantPositionCaseRecords()

                Dim resultCount As Integer = GetComplainantPositionResultCountForAudit()

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                BuildComplainantPositionAuditParams(resultCount),
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            If rbComplainantPositionPartyDetails.Checked Then
                LoadComplainantPositionPartyDetails()

                Dim resultCount As Integer = GetComplainantPositionResultCountForAudit()

                InsertNetAuditTrail(
                Me.GetType().Name,
                controllerName,
                "Search",
                routeName,
                BuildComplainantPositionAuditParams(resultCount),
                "SUCCESS",
                ""
            )

                Exit Sub
            End If

            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            BuildComplainantPositionAuditParams(0),
            "FAILED",
            "Please select either Case Records or Party Details."
        )

            MessageBox.Show("Please select either Case Records or Party Details.",
                        "Missing Selection",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)

        Catch ex As Exception
            InsertNetAuditTrail(
            Me.GetType().Name,
            controllerName,
            "Search",
            routeName,
            BuildComplainantPositionAuditParams(0),
            "FAILED",
            ex.Message
        )

            MessageBox.Show("Error loading complainant position search: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function BuildComplainantPositionAuditParams(Optional resultCount As Integer = 0) As String
        Dim dateFromText As String = ""
        Dim dateToText As String = ""
        Dim rabText As String = ""
        Dim positionsText As String = ""

        If dtpComplainantPositionFROM IsNot Nothing Then
            dateFromText = dtpComplainantPositionFROM.Value.ToString("yyyy-MM-dd")
        End If

        If dtpComplainantPositionTO IsNot Nothing Then
            dateToText = dtpComplainantPositionTO.Value.ToString("yyyy-MM-dd")
        End If

        rabText = GetSelectedComplainantPositionRABForAudit()

        Try
            Dim positions As List(Of String) = GetComplainantPositions()

            If positions IsNot Nothing AndAlso positions.Count > 0 Then
                positionsText = String.Join(" | ", positions.Select(Function(x) x.Trim()).Where(Function(x) x <> ""))
            End If
        Catch
            positionsText = ""
        End Try

        Return "DateFrom=" & dateFromText &
           "; DateTo=" & dateToText &
           "; RAB=" & rabText &
           "; Position=" & positionsText &
           "; ResultCount=" & resultCount.ToString()
    End Function

    Private Function GetSelectedComplainantPositionRABForAudit() As String
        If cmbComplainantPositionRAB Is Nothing Then Return ""

        Dim selectedRab As String = ""

        If cmbComplainantPositionRAB.SelectedValue IsNot Nothing AndAlso
       Not TypeOf cmbComplainantPositionRAB.SelectedValue Is DataRowView Then

            selectedRab = cmbComplainantPositionRAB.SelectedValue.ToString().Trim()

        ElseIf TypeOf cmbComplainantPositionRAB.SelectedItem Is DataRowView Then
            Dim drv As DataRowView = DirectCast(cmbComplainantPositionRAB.SelectedItem, DataRowView)

            If drv.Row.Table.Columns.Contains("org_code") Then
                selectedRab = Convert.ToString(drv("org_code")).Trim()
            Else
                selectedRab = cmbComplainantPositionRAB.Text.Trim()
            End If

        ElseIf cmbComplainantPositionRAB.SelectedItem IsNot Nothing Then
            selectedRab = cmbComplainantPositionRAB.SelectedItem.ToString().Trim()
        Else
            selectedRab = cmbComplainantPositionRAB.Text.Trim()
        End If

        If selectedRab.Equals("System.Data.DataRowView", StringComparison.OrdinalIgnoreCase) Then
            selectedRab = ""
        End If

        Return selectedRab
    End Function

    Private Function GetComplainantPositionResultCountForAudit() As Integer
        If dvgComplainantPosition Is Nothing Then Return 0

        If TypeOf dvgComplainantPosition.DataSource Is DataTable Then
            Return DirectCast(dvgComplainantPosition.DataSource, DataTable).Rows.Count
        End If

        If TypeOf dvgComplainantPosition.DataSource Is DataView Then
            Return DirectCast(dvgComplainantPosition.DataSource, DataView).Count
        End If

        Dim rowCount As Integer = 0

        For Each row As DataGridViewRow In dvgComplainantPosition.Rows
            If Not row.IsNewRow Then rowCount += 1
        Next

        Return rowCount
    End Function

    Private Function ValidateComplainantPositionDateRange(ByRef errorMessage As String) As Boolean
        errorMessage = ""

        If dtpComplainantPositionFROM Is Nothing OrElse dtpComplainantPositionTO Is Nothing Then
            errorMessage = "Date picker controls are not initialized."
            Return False
        End If

        Dim dateFrom As Date = dtpComplainantPositionFROM.Value.Date
        Dim dateTo As Date = dtpComplainantPositionTO.Value.Date

        If dateFrom > dateTo Then
            errorMessage = "Date From cannot be later than Date To."
            Return False
        End If

        Return True
    End Function

    Private Sub LoadComplainantPositionCaseRecords()
        UpdateGridRowCountLabel(dvgComplainantPosition, lblComplaintPositionResult, "No of Rows: ")

        'VALIDATION
        If dvgComplainantPosition Is Nothing Then Exit Sub

        Dim positions As List(Of String) = GetComplainantPositions()

        If positions.Count = 0 Then
            MessageBox.Show("Please enter at least one complainant position.",
                    "Missing Position",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim selectedRab As String = ""

        If cmbComplainantPositionRAB IsNot Nothing Then
            If cmbComplainantPositionRAB.SelectedValue IsNot Nothing AndAlso
           Not TypeOf cmbComplainantPositionRAB.SelectedValue Is DataRowView Then

                selectedRab = cmbComplainantPositionRAB.SelectedValue.ToString().Trim()

            ElseIf TypeOf cmbComplainantPositionRAB.SelectedItem Is DataRowView Then
                Dim drv As DataRowView = DirectCast(cmbComplainantPositionRAB.SelectedItem, DataRowView)

                If drv.Row.Table.Columns.Contains("org_code") Then
                    selectedRab = Convert.ToString(drv("org_code")).Trim()
                Else
                    selectedRab = cmbComplainantPositionRAB.Text.Trim()
                End If

            Else
                selectedRab = cmbComplainantPositionRAB.Text.Trim()
            End If
        End If

        If selectedRab.Equals("ALL", StringComparison.OrdinalIgnoreCase) OrElse
       selectedRab.Equals("System.Data.DataRowView", StringComparison.OrdinalIgnoreCase) Then
            selectedRab = ""
        End If

        Dim wherePosition As New List(Of String)

        For i As Integer = 0 To positions.Count - 1
            wherePosition.Add($"p.position LIKE @position{i}")
        Next

        Dim sql As String =
"SELECT DISTINCT
    d.docket_number AS `DOCKET NUMBER`,
    c.case_type_code AS `CASE TYPE`,
    d.org_code AS `RAB`,
    c.employment_type_flag AS `Employment Type`,
    pe.deploy_nature_code AS 'Nature of Employment',
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Date Filed`,
    YEAR(c.filed_date) AS `Year Filed`,
    MONTH(c.filed_date) AS `Month Filed`,
    DAY(c.filed_date) AS `Day Filed`,
    IFNULL(dd.date_disposed, 'Pending') AS `Date disposed`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`,
    d2.amount_awarded AS `Judgement Award`,
    IFNULL(cac.nature_of_case, 'N/A') AS `Nature of case`,
    IFNULL(cac.action_cause_code, 'N/A') AS `Action Cause Code`
FROM ects.cases c
JOIN ects.dockets d 
    ON d.docket_id = c.docket_id

LEFT JOIN (
    SELECT docket_id, MAX(date_disposed) AS date_disposed
    FROM ects.docket_disposition
    GROUP BY docket_id
) dd 
    ON dd.docket_id = c.docket_id
LEFT JOIN ects.docket_disposition d2 
    ON d2.docket_id = dd.docket_id 
   AND d2.date_disposed = dd.date_disposed

LEFT JOIN ects.param_disposition_types pdt 
    ON pdt.disposition_type_id = d2.disposition_type_id
LEFT JOIN ects.case_parties cp
    ON cp.case_id = c.case_id
    AND cp.case_party_type LIKE 'P%'
LEFT JOIN ects.party_employments pe
    ON pe.party_id = cp.party_id
LEFT JOIN (
    SELECT
        ca.case_id,
        GROUP_CONCAT(
            DISTINCT IF(
                pac.others_flag = 'Y',
                CONCAT(pac.action_cause_name, ' - ', IFNULL(ca.action_cause_others, '')),
                pac.action_cause_name
            )
            ORDER BY pac.action_cause_name
            SEPARATOR '|'
        ) AS nature_of_case,
        GROUP_CONCAT(
            DISTINCT pac.action_cause_code
            ORDER BY pac.action_cause_code
            SEPARATOR ', '
        ) AS action_cause_code
    FROM ects.case_action_causes ca
    LEFT JOIN ects.param_action_causes pac
        ON pac.action_cause_id = ca.action_cause_id
    GROUP BY ca.case_id
) cac
    ON cac.case_id = c.case_id

WHERE
    c.process_by IS NOT NULL
    AND d.docket_number IS NOT NULL
    AND c.case_type_code = 'CASE'
    AND c.filed_date BETWEEN @dateFrom AND @dateTo
    AND (@RAB = '' OR d.org_code = @RAB)
    AND EXISTS (
        SELECT 1
        FROM ects.case_parties cp
        JOIN ects.parties p
            ON p.party_id = cp.party_id
        WHERE cp.case_id = c.case_id
          AND cp.case_party_type LIKE 'P%'
          AND (" & String.Join(" OR ", wherePosition) & ")
    )
ORDER BY c.filed_date DESC, d.docket_number;"

        Try
            Using conn As New MySqlConnection(ms_connection2)
                Using cmd As New MySqlCommand(sql, conn)

                    cmd.Parameters.Add("@dateFrom", MySqlDbType.DateTime).Value = dtpComplainantPositionFROM.Value.Date
                    cmd.Parameters.Add("@dateTo", MySqlDbType.DateTime).Value = dtpComplainantPositionTO.Value.Date.AddDays(1).AddSeconds(-1)
                    cmd.Parameters.Add("@RAB", MySqlDbType.VarChar).Value = selectedRab

                    For i As Integer = 0 To positions.Count - 1
                        cmd.Parameters.Add($"@position{i}", MySqlDbType.VarChar).Value = "%" & positions(i).Trim() & "%"
                    Next

                    Dim dt As New DataTable()

                    Using da As New MySqlDataAdapter(cmd)
                        conn.Open()
                        da.Fill(dt)
                    End Using

                    dvgComplainantPosition.DataSource = dt

                    If dvgComplainantPosition.Columns.Contains("DOCKET NUMBER") Then
                        With dvgComplainantPosition.Columns("DOCKET NUMBER")
                            .DefaultCellStyle.ForeColor = Color.Blue
                            .DefaultCellStyle.Font = New Font(dvgComplainantPosition.Font, FontStyle.Underline)
                        End With
                    End If
                End Using
            End Using

            UpdateGridRowCountLabel(dvgComplainantPosition, lblComplaintPositionResult, "No of Rows: ")

        Catch ex As Exception
            MessageBox.Show("Error loading complainant position case records: " & ex.Message,
                    "Database Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub dvgComplainantPosition_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles dvgComplainantPosition.CellContentClick
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub
        If Not dvgComplainantPosition.Columns.Contains("DOCKET NUMBER") Then Exit Sub

        Dim clickedColumnName As String = dvgComplainantPosition.Columns(e.ColumnIndex).Name
        If Not clickedColumnName.Equals("DOCKET NUMBER", StringComparison.OrdinalIgnoreCase) Then Exit Sub

        Dim docketNumber As String = Convert.ToString(dvgComplainantPosition.Rows(e.RowIndex).Cells("DOCKET NUMBER").Value).Trim()

        If String.IsNullOrWhiteSpace(docketNumber) Then
            MessageBox.Show("No docket number found.",
                        "Missing Docket Number",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
            Exit Sub
        End If

        ShowComplainantPositionPartiesWindow(docketNumber)
    End Sub

    Private Sub ShowComplainantPositionPartiesWindow(docketNumber As String)
        If String.IsNullOrWhiteSpace(docketNumber) Then Exit Sub

        Dim sql As String =
"SELECT 
    p.first_name AS `First Name`,
    p.last_name AS `Last Name`,
    p.position AS `Position`,
    p.company_name AS `Company Name`,
    cp.case_party_type AS `Case Party Type`
FROM ects.parties p
LEFT JOIN ects.case_parties cp 
    ON cp.party_id = p.party_id
LEFT JOIN ects.cases c 
    ON c.case_id = cp.case_id
WHERE c.docket_number = @docketNumber;"

        Try
            Dim dt As New DataTable()

            Using conn As New MySqlConnection(ms_connection2)
                Using cmd As New MySqlCommand(sql, conn)
                    cmd.Parameters.AddWithValue("@docketNumber", docketNumber)

                    Using da As New MySqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using
                End Using
            End Using

            Dim detailForm As New System.Windows.Forms.Form With {
            .Text = "Parties - " & docketNumber,
            .StartPosition = FormStartPosition.CenterParent,
            .Size = New Size(900, 500),
            .MinimizeBox = True,
            .MaximizeBox = True
            }

            Dim lblTitle As New System.Windows.Forms.Label()
            lblTitle.Text = "Docket Number: " & docketNumber
            lblTitle.Dock = DockStyle.Top
            lblTitle.Height = 35
            lblTitle.Font = New Font("Segoe UI", 10, FontStyle.Bold)
            lblTitle.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
            lblTitle.Padding = New Padding(10, 0, 0, 0)

            Dim dgvDetails As New System.Windows.Forms.DataGridView With {
            .Dock = DockStyle.Fill,
            .ReadOnly = True,
            .AllowUserToAddRows = False,
            .AllowUserToDeleteRows = False,
            .RowHeadersVisible = False,
            .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            .SelectionMode = DataGridViewSelectionMode.CellSelect,
            .DataSource = dt
            }

            detailForm.Controls.Add(dgvDetails)
            detailForm.Controls.Add(lblTitle)

            detailForm.ShowDialog(Me)

        Catch ex As Exception
            MessageBox.Show("Error loading parties for docket number: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub LoadComplainantPositionPartyDetails()
        UpdateGridRowCountLabel(dvgComplainantPosition, lblComplaintPositionResult, "No of Rows: ")

        'VALIDATION
        If dvgComplainantPosition Is Nothing Then Exit Sub

        Dim positions As List(Of String) = GetComplainantPositions()

        If positions.Count = 0 Then
            MessageBox.Show("Please enter at least one complainant position.",
                    "Missing Position",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim dateFrom As DateTime = dtpComplainantPositionFROM.Value.Date
        Dim dateToExclusive As DateTime = dtpComplainantPositionTO.Value.Date.AddDays(1)

        If dateToExclusive <= dateFrom Then
            MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                    "Invalid Date Range",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim selectedRab As String = ""

        If cmbComplainantPositionRAB IsNot Nothing Then
            If cmbComplainantPositionRAB.SelectedValue IsNot Nothing AndAlso
           Not TypeOf cmbComplainantPositionRAB.SelectedValue Is DataRowView Then

                selectedRab = cmbComplainantPositionRAB.SelectedValue.ToString().Trim()

            ElseIf TypeOf cmbComplainantPositionRAB.SelectedItem Is DataRowView Then
                Dim drv As DataRowView = DirectCast(cmbComplainantPositionRAB.SelectedItem, DataRowView)

                If drv.Row.Table.Columns.Contains("org_code") Then
                    selectedRab = Convert.ToString(drv("org_code")).Trim()
                Else
                    selectedRab = cmbComplainantPositionRAB.Text.Trim()
                End If
            Else
                selectedRab = cmbComplainantPositionRAB.Text.Trim()
            End If
        End If

        If selectedRab.Equals("ALL", StringComparison.OrdinalIgnoreCase) OrElse
       selectedRab.Equals("System.Data.DataRowView", StringComparison.OrdinalIgnoreCase) Then
            selectedRab = ""
        End If

        Dim wherePosition As New List(Of String)

        For i As Integer = 0 To positions.Count - 1
            wherePosition.Add($"p.position LIKE @position{i}")
        Next

        Dim sql As String =
"SELECT
    d.docket_number AS `DOCKET NUMBER`,
    c.case_type_code AS `CASE TYPE`,
    d.org_code AS `RAB`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Date Filed`,
    c.employment_type_flag AS `Employment Type`,
    pe.deploy_nature_code AS 'Nature of Employment',
    YEAR(c.filed_date) AS `Year Filed`,
    MONTH(c.filed_date) AS `Month Filed`,
    DAY(c.filed_date) AS `Day Filed`,
    UPPER(CONCAT(p.last_name, ', ', p.first_name, ' ', IF(p.middle_name = '' OR p.middle_name IS NULL, '', p.middle_name))) AS `Party Name`,
    p.position AS `Position`,
    CASE
        WHEN p.sex_flag = 'M' THEN 'Male'
        WHEN p.sex_flag = 'F' THEN 'Female'
        ELSE 'N/A'
    END AS `Sex`,
    p.age AS `Age`,
    IFNULL(pcs.civil_status_name, 'N/A') AS `Civil Status`,
    pa.address AS `Address`,
    pcc.contact_info AS `Contact Info`,
    IFNULL(dd.date_disposed, 'Pending') AS `Date disposed`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id

LEFT JOIN ects.case_parties cp
    ON cp.case_id = c.case_id
   AND cp.case_party_type LIKE 'P%'
LEFT JOIN ects.party_employments pe
    ON pe.party_id = cp.party_id
LEFT JOIN ects.parties p
    ON p.party_id = cp.party_id

LEFT JOIN ects.party_addresses pa
    ON pa.party_id = p.party_id

LEFT JOIN ects.party_contacts pcc
    ON pcc.party_id = p.party_id

LEFT JOIN ects.param_civil_status pcs
    ON pcs.civil_status_id = p.civil_status_id

LEFT JOIN (
    SELECT docket_id, MAX(date_disposed) AS date_disposed
    FROM ects.docket_disposition
    GROUP BY docket_id
) dd
    ON dd.docket_id = c.docket_id

LEFT JOIN ects.docket_disposition d2
    ON d2.docket_id = dd.docket_id
   AND d2.date_disposed = dd.date_disposed

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = d2.disposition_type_id

WHERE
    c.process_by IS NOT NULL
    AND d.docket_number IS NOT NULL
    AND c.case_type_code = 'CASE'
    AND c.filed_date >= @DateFrom
    AND c.filed_date < @DateToExclusive
    AND (@RAB = '' OR d.org_code = @RAB)
    AND p.party_id IS NOT NULL
    AND (" & String.Join(" OR ", wherePosition) & ")
GROUP BY
    p.party_id,
    c.case_id
ORDER BY
    c.filed_date DESC,
    d.docket_number,
    p.last_name,
    p.first_name;"

        Try
            Using conn As New MySqlConnection(ms_connection2)
                Using cmd As New MySqlCommand(sql, conn)

                    cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                    cmd.Parameters.Add("@DateToExclusive", MySqlDbType.DateTime).Value = dateToExclusive
                    cmd.Parameters.Add("@RAB", MySqlDbType.VarChar).Value = selectedRab

                    For i As Integer = 0 To positions.Count - 1
                        cmd.Parameters.Add($"@position{i}", MySqlDbType.VarChar).Value = "%" & positions(i).Trim() & "%"
                    Next

                    Dim dt As New DataTable()

                    Using da As New MySqlDataAdapter(cmd)
                        conn.Open()
                        da.Fill(dt)
                    End Using

                    dvgComplainantPosition.DataSource = dt
                    dvgComplainantPosition.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                    dvgComplainantPosition.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
                End Using
            End Using

            UpdateGridRowCountLabel(dvgComplainantPosition, lblComplaintPositionResult, "No of Rows: ")

        Catch ex As Exception
            MessageBox.Show("Error loading complainant position party details: " & ex.Message,
                    "Database Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub tbComplainantPositionSearch_TextChanged(sender As Object, e As EventArgs) Handles tbComplainantPositionSearch.TextChanged
        FilterComplainantPositionGrid()
    End Sub

    Private Sub FilterComplainantPositionGrid()
        'VALIDATION
        If dvgComplainantPosition Is Nothing Then Exit Sub
        If dvgComplainantPosition.DataSource Is Nothing Then Exit Sub

        Dim keyword As String = If(tbComplainantPositionSearch.Text, "").Trim().Replace("'", "''")

        Dim dt As DataTable = Nothing

        If TypeOf dvgComplainantPosition.DataSource Is DataTable Then
            dt = DirectCast(dvgComplainantPosition.DataSource, DataTable)
        ElseIf TypeOf dvgComplainantPosition.DataSource Is DataView Then
            dt = DirectCast(dvgComplainantPosition.DataSource, DataView).Table
        End If

        If dt Is Nothing Then Exit Sub

        If keyword = "" Then
            dvgComplainantPosition.DataSource = dt
            UpdateGridRowCountLabel(dvgComplainantPosition, lblComplaintPositionResult, "No of Rows: ")
            Exit Sub
        End If

        Dim filterParts As New List(Of String)

        For Each col As DataColumn In dt.Columns
            If col.DataType Is GetType(String) Then
                filterParts.Add(String.Format("[{0}] LIKE '%{1}%'", col.ColumnName, keyword))
            ElseIf col.DataType Is GetType(Integer) OrElse
               col.DataType Is GetType(Long) OrElse
               col.DataType Is GetType(Decimal) OrElse
               col.DataType Is GetType(Double) OrElse
               col.DataType Is GetType(Single) Then

                filterParts.Add(String.Format("CONVERT([{0}], 'System.String') LIKE '%{1}%'", col.ColumnName, keyword))
            ElseIf col.DataType Is GetType(DateTime) Then
                filterParts.Add(String.Format("CONVERT([{0}], 'System.String') LIKE '%{1}%'", col.ColumnName, keyword))
            End If
        Next

        If filterParts.Count = 0 Then Exit Sub

        Dim dv As New DataView(dt)
        dv.RowFilter = String.Join(" OR ", filterParts)

        dvgComplainantPosition.DataSource = dv
        UpdateGridRowCountLabel(dvgComplainantPosition, lblComplaintPositionResult, "No of Rows: ")
    End Sub

    Private pnlComplainantPositions As FlowLayoutPanel
    Private lblAddMoreComplainantPosition As Label
    Private complainantPositionCount As Integer = 0
    Private lblClearAllComplainantPosition As Label

    Private Sub SetupComplainantPositionInputPanel()
        If cmbComplainantPosition Is Nothing Then Exit Sub

        pnlComplainantPositions = New FlowLayoutPanel With {
    .Name = "pnlComplainantPositions",
    .FlowDirection = FlowDirection.TopDown,
    .WrapContents = False,
    .AutoSize = True,
    .AutoSizeMode = AutoSizeMode.GrowAndShrink,
    .Visible = False,
    .Width = cmbComplainantPosition.Width,
    .BackColor = Color.White,
    .BorderStyle = BorderStyle.FixedSingle,
    .TabStop = True
}

        Me.Controls.Add(pnlComplainantPositions)
        pnlComplainantPositions.BringToFront()

        lblAddMoreComplainantPosition = New Label With {
        .Text = "Add more",
        .AutoSize = True,
        .Cursor = Cursors.Hand,
        .ForeColor = Color.Blue,
        .Margin = New Padding(3, 5, 3, 5)
    }

        AddHandler lblAddMoreComplainantPosition.Click, AddressOf AddMoreComplainantPosition_Click

        lblClearAllComplainantPosition = New Label With {
    .Text = "Clear all",
    .AutoSize = True,
    .Cursor = Cursors.Hand,
    .ForeColor = Color.Red,
    .Margin = New Padding(3, 2, 3, 5)
}

        AddHandler lblClearAllComplainantPosition.Click, AddressOf ClearAllComplainantPositions_Click

        Me.Controls.Add(pnlComplainantPositions)
        pnlComplainantPositions.BringToFront()

        AddComplainantPositionTextBox()
        RegisterOutsideClickClose(Me)
    End Sub

    Private Sub AddComplainantPositionTextBox()
        If pnlComplainantPositions Is Nothing Then Exit Sub
        If cmbComplainantPosition Is Nothing Then Exit Sub

        complainantPositionCount += 1

        ' Remove old action panel if existing
        For i As Integer = pnlComplainantPositions.Controls.Count - 1 To 0 Step -1
            If pnlComplainantPositions.Controls(i).Name = "pnlComplainantPositionActions" Then
                pnlComplainantPositions.Controls.RemoveAt(i)
            End If
        Next

        Dim lbl As New Label With {
        .Name = $"lblComplainantPosition{complainantPositionCount}",
        .Text = $"Position {complainantPositionCount}",
        .AutoSize = True,
        .Margin = New Padding(3, 5, 3, 0)
    }

        Dim tb As New System.Windows.Forms.TextBox With {
        .Name = $"tbComplainantPosition{complainantPositionCount}",
        .Width = cmbComplainantPosition.Width - 10,
        .Margin = New Padding(3, 2, 3, 0)
    }

        pnlComplainantPositions.Controls.Add(lbl)
        pnlComplainantPositions.Controls.Add(tb)

        Dim pnlActions As New Panel With {
        .Name = "pnlComplainantPositionActions",
        .Width = cmbComplainantPosition.Width - 10,
        .Height = 25,
        .Margin = New Padding(3, 5, 3, 3)
    }

        lblAddMoreComplainantPosition.AutoSize = True
        lblAddMoreComplainantPosition.Location = New Point(0, 3)

        lblClearAllComplainantPosition.AutoSize = True
        lblClearAllComplainantPosition.Location = New Point(
        pnlActions.Width - lblClearAllComplainantPosition.PreferredWidth,
        3
    )

        pnlActions.Controls.Add(lblAddMoreComplainantPosition)
        pnlActions.Controls.Add(lblClearAllComplainantPosition)

        pnlComplainantPositions.Controls.Add(pnlActions)

        tb.Focus()
    End Sub

    Private Sub ClearAllComplainantPositions_Click(sender As Object, e As EventArgs)
        If pnlComplainantPositions Is Nothing Then Exit Sub

        pnlComplainantPositions.Controls.Clear()
        complainantPositionCount = 0

        AddComplainantPositionTextBox()

        For Each ctrl As Control In pnlComplainantPositions.Controls
            Dim tb = TryCast(ctrl, System.Windows.Forms.TextBox)
            If tb IsNot Nothing Then
                tb.Clear()
                tb.Focus()
                Exit For
            End If
        Next
    End Sub

    Private Sub AddMoreComplainantPosition_Click(sender As Object, e As EventArgs)
        AddComplainantPositionTextBox()
    End Sub

    Private Sub cmbComplainantPosition_Click(sender As Object, e As EventArgs) Handles cmbComplainantPosition.Click
        If pnlComplainantPositions Is Nothing Then Exit Sub

        cmbComplainantPosition.DroppedDown = False

        'If already open, close it
        If pnlComplainantPositions.Visible Then
            pnlComplainantPositions.Visible = False
            Exit Sub
        End If

        Dim screenPoint As Point = cmbComplainantPosition.PointToScreen(
        New Point(0, cmbComplainantPosition.Height + 5)
    )

        Dim formPoint As Point = Me.PointToClient(screenPoint)

        pnlComplainantPositions.Location = formPoint
        pnlComplainantPositions.Width = cmbComplainantPosition.Width
        pnlComplainantPositions.Visible = True
        pnlComplainantPositions.BringToFront()
    End Sub

    Private Function GetComplainantPositions() As List(Of String)
        Dim positions As New List(Of String)

        If pnlComplainantPositions Is Nothing Then Return positions

        For Each ctrl As Control In pnlComplainantPositions.Controls
            Dim tb = TryCast(ctrl, System.Windows.Forms.TextBox)

            If tb IsNot Nothing AndAlso Not String.IsNullOrWhiteSpace(tb.Text) Then
                positions.Add(tb.Text.Trim())
            End If
        Next

        Return positions
    End Function

    Private Sub RegisterOutsideClickClose(parent As Control)
        For Each ctrl As Control In parent.Controls
            If ctrl IsNot cmbComplainantPosition AndAlso
           ctrl IsNot pnlComplainantPositions AndAlso
           Not pnlComplainantPositions.Controls.Contains(ctrl) Then

                AddHandler ctrl.MouseDown, AddressOf AnyControl_MouseDown
            End If

            If ctrl.HasChildren Then
                RegisterOutsideClickClose(ctrl)
            End If
        Next
    End Sub

    Private Sub AnyControl_MouseDown(sender As Object, e As MouseEventArgs)
        If pnlComplainantPositions Is Nothing OrElse Not pnlComplainantPositions.Visible Then Exit Sub

        Dim clickedControl As Control = TryCast(sender, Control)
        If clickedControl Is Nothing Then Exit Sub

        Dim screenPoint As Point = clickedControl.PointToScreen(e.Location)
        Dim formPoint As Point = Me.PointToClient(screenPoint)

        If Not pnlComplainantPositions.Bounds.Contains(formPoint) Then
            pnlComplainantPositions.Visible = False
        End If
    End Sub

    Private Sub frmOpaqueControls_MouseDown(sender As Object, e As MouseEventArgs) Handles Me.MouseDown
        If pnlComplainantPositions Is Nothing Then Exit Sub
        If Not pnlComplainantPositions.Visible Then Exit Sub

        If Not pnlComplainantPositions.Bounds.Contains(e.Location) Then
            pnlComplainantPositions.Visible = False
        End If
    End Sub

    Private Sub btnNLRCDevicesGenerateDevices_Click(sender As Object, e As EventArgs) Handles btnNLRCDevicesGenerateDevices.Click
        LoadNLRCDevices()
    End Sub

    Private Sub LoadNLRCDevices()
        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show(
            "Connection string is not set.",
            "Validation",
            MessageBoxButtons.OK,
            MessageBoxIcon.Warning
        )
            Exit Sub
        End If

        If dgvNLRCDevices Is Nothing Then
            MessageBox.Show(
            "dgvNLRCDevices not found.",
            "Validation",
            MessageBoxButtons.OK,
            MessageBoxIcon.Warning
        )
            Exit Sub
        End If

        If dtpNLRCDevicesFROM Is Nothing OrElse dtpNLRCDevicesTO Is Nothing Then
            MessageBox.Show(
            "Date range controls are missing.",
            "Validation",
            MessageBoxButtons.OK,
            MessageBoxIcon.Warning
        )
            Exit Sub
        End If

        Dim dateFrom As DateTime = dtpNLRCDevicesFROM.Value.Date
        Dim dateTo As DateTime = dtpNLRCDevicesTO.Value.Date

        If dateFrom > dateTo Then
            MessageBox.Show(
            "FROM date cannot be later than TO date.",
            "Validation",
            MessageBoxButtons.OK,
            MessageBoxIcon.Warning
        )
            Exit Sub
        End If

        'Use exclusive end date to include the whole TO day.
        Dim dateToExclusive As DateTime = dateTo.AddDays(1)

        Dim sql As String =
"SELECT *
 FROM main_nlrc_db.M_NLRCDevice2
 WHERE NDLastSeen >= @date_from
   AND NDLastSeen < @date_to_exclusive
 ORDER BY NDLastSeen DESC;"

        Try
            Dim dt As New DataTable()

            Using conn As New MySqlConnection(ms_connection2)
                conn.Open()

                Using cmd As New MySqlCommand(sql, conn)
                    cmd.Parameters.Add("@date_from", MySqlDbType.DateTime).Value = dateFrom
                    cmd.Parameters.Add("@date_to_exclusive", MySqlDbType.DateTime).Value = dateToExclusive

                    Using da As New MySqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using
                End Using
            End Using

            dgvNLRCDevices.SuspendLayout()

            dgvNLRCDevices.AutoGenerateColumns = True
            dgvNLRCDevices.DataSource = Nothing
            dgvNLRCDevices.Columns.Clear()
            dgvNLRCDevices.DataSource = dt

            dgvNLRCDevices.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
            dgvNLRCDevices.AllowUserToAddRows = False
            dgvNLRCDevices.AllowUserToDeleteRows = False
            dgvNLRCDevices.ReadOnly = True
            dgvNLRCDevices.SelectionMode = DataGridViewSelectionMode.CellSelect

            If dgvNLRCDevices.Columns.Contains("NDLastSeen") Then
                dgvNLRCDevices.Columns("NDLastSeen").HeaderText = "Last Seen"
                dgvNLRCDevices.Columns("NDLastSeen").DefaultCellStyle.Format = "yyyy-MM-dd HH:mm:ss"
            End If

            dgvNLRCDevices.ResumeLayout()

            If dt.Rows.Count = 0 Then
                MessageBox.Show(
                "No NLRC devices found for the selected date range.",
                "No Records",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information
            )
            End If

        Catch ex As Exception
            MessageBox.Show(
            "Error loading NLRC devices: " & ex.Message,
            "Load Error",
            MessageBoxButtons.OK,
            MessageBoxIcon.Error
        )
        End Try
    End Sub

    Private Sub tbNLRCDevicesSearchDevice_TextChanged(sender As Object, e As EventArgs) Handles tbNLRCDevicesSearchDevice.TextChanged
        ApplyNLRCDevicesSearchFilter()
    End Sub

    Private Sub ApplyNLRCDevicesSearchFilter()
        'VALIDATION
        If dgvNLRCDevices Is Nothing Then Exit Sub
        If tbNLRCDevicesSearchDevice Is Nothing Then Exit Sub

        Dim dt As DataTable = TryCast(dgvNLRCDevices.DataSource, DataTable)

        If dt Is Nothing Then
            Dim bsTry As BindingSource = TryCast(dgvNLRCDevices.DataSource, BindingSource)
            If bsTry IsNot Nothing Then
                dt = TryCast(bsTry.DataSource, DataTable)
            End If
        End If

        If dt Is Nothing Then
            Exit Sub
        End If

        Dim term As String = If(tbNLRCDevicesSearchDevice.Text, "").Trim()

        If term = "" Then
            dt.DefaultView.RowFilter = ""
            Return
        End If

        term = term.Replace("'", "''")
        term = EscapeNLRCDevicesRowFilterLikeValue(term)

        Dim parts As New List(Of String)()

        For Each col As DataGridViewColumn In dgvNLRCDevices.Columns
            If col Is Nothing Then Continue For
            If Not col.Visible Then Continue For

            Dim colName As String = col.DataPropertyName

            If String.IsNullOrWhiteSpace(colName) Then
                colName = col.Name
            End If

            If String.IsNullOrWhiteSpace(colName) Then Continue For
            If Not dt.Columns.Contains(colName) Then Continue For

            parts.Add($"CONVERT([{colName}], 'System.String') LIKE '%{term}%'")
        Next

        If parts.Count = 0 Then
            dt.DefaultView.RowFilter = ""
            Return
        End If

        dt.DefaultView.RowFilter = String.Join(" OR ", parts)
    End Sub

    Private Function EscapeNLRCDevicesRowFilterLikeValue(value As String) As String
        If value Is Nothing Then Return ""

        value = value.Replace("[", "[[]")
        value = value.Replace("%", "[%]")
        value = value.Replace("_", "[_]")

        Return value
    End Function
End Class
