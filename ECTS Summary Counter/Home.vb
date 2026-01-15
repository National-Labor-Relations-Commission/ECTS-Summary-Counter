Imports System.Globalization
Imports System.Text.RegularExpressions
Imports System.Windows.Forms.VisualStyles.VisualStyleElement
Imports MySql.Data.MySqlClient
Imports MySqlConnector
Imports System.Linq

Public Class Home
    Public ms_connection2 As String

    Private clockTimer As New Timer()
    Private dbClockBase As DateTime
    Private localStart As DateTime

    Private Sub ClearGrid(grid As DataGridView)
        ' Detach old binding + clear rows/columns safely
        grid.DataSource = Nothing
        grid.Rows.Clear()
        grid.Columns.Clear()
        grid.Refresh()
    End Sub
    Private Sub Form1_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        If String.Equals(AppSession.UAModule, "GENERAL", StringComparison.OrdinalIgnoreCase) Then
            Button1.Visible = False
            Button5.Visible = False
        End If

        Dim ms_server = My.Settings.Server
        Dim ms_database = My.Settings.Database
        Dim ms_username = My.Settings.Username
        Dim ms_password = My.Settings.Password

        ms_connection2 = "Data Source='" & ms_server & "';Initial Catalog='" & ms_database & "';User ID=" & ms_username & ";Password=" & ms_password & ";Convert Zero Datetime=True;default command timeout=6000"

        cmbMonth1.DrawMode = DrawMode.OwnerDrawFixed
        cmbMonth2.DrawMode = DrawMode.OwnerDrawFixed
        cmbYear1.DrawMode = DrawMode.OwnerDrawFixed
        cmbYear2.DrawMode = DrawMode.OwnerDrawFixed
        cmbBranch.DrawMode = DrawMode.OwnerDrawFixed

        cmbMonth1.SelectedIndex = 0
        cmbYear1.SelectedIndex = 0
        cmbYear8.SelectedIndex = 0
        cmbMonthDuration.SelectedIndex = 0
        cmbYearDuration.SelectedIndex = 0
        ComboBox3.SelectedIndex = 0
        ComboBox7.SelectedIndex = 0
        cmbMonth11.SelectedIndex = 0
        cmbYear11.SelectedIndex = 0
        cmbMonth5.SelectedIndex = 0
        cmbYear5.SelectedIndex = 0
        cmbMonth3.SelectedIndex = 0
        cmbYear3.SelectedIndex = 0
        cmbYearSummary.SelectedIndex = 0
        cmbRaffleRAB.SelectedIndex = 0
        cmbRaffleMonth3.SelectedIndex = 0
        cmbRaffleYear3.SelectedIndex = 0
        cmbRaffleMonth4.SelectedIndex = 0
        cmbRaffleYear4.SelectedIndex = 0
        cmbMailingMonth1.SelectedIndex = 0
        cmbMailingYear1.SelectedIndex = 0
        cmbMailingStatus.SelectedIndex = 0

        LoadIndustryClassifications()
        LoadRaffleRAB()
        StartDbRunningClock()
        LoadDocketTags()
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
                Dim da As New MySqlDataAdapter(cmd)

                conn.Open()
                da.Fill(dt)

                cmbDocketTag.DataSource = dt
                cmbDocketTag.DisplayMember = "docket_tag_name"
                cmbDocketTag.ValueMember = "docket_tag_id"
                cmbDocketTag.SelectedIndex = 0 ' nothing selected by default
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

    Private Sub LoadRaffleRAB()
        Dim sql As String =
"SELECT DISTINCT org_code
 FROM ects_core.users
 WHERE org_code IS NOT NULL
   AND TRIM(org_code) <> ''
   AND UPPER(TRIM(org_code)) NOT IN ('FIRST','SECOND','THIRD','FOURTH','FIFTH','SIXTH','SEVENTH','EIGHTH')
 ORDER BY org_code ASC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                Dim dt As New DataTable()
                Dim da As New MySqlDataAdapter(cmd)

                conn.Open()
                da.Fill(dt)

                cmbRaffleRAB.DataSource = dt
                cmbRaffleRAB.DisplayMember = "org_code"
                cmbRaffleRAB.ValueMember = "org_code"
                cmbRaffleRAB.SelectedIndex = 1 ' nothing selected by default

                cmbRAB2.DataSource = dt
                cmbRAB2.DisplayMember = "org_code"
                cmbRAB2.ValueMember = "org_code"
                cmbRAB2.SelectedIndex = 1 ' nothing selected by default

                cmbRABDuration.DataSource = dt
                cmbRABDuration.DisplayMember = "org_code"
                cmbRABDuration.ValueMember = "org_code"
                cmbRABDuration.SelectedIndex = 1 ' nothing selected by default

                cmbRABEdits.DataSource = dt
                cmbRABEdits.DisplayMember = "org_code"
                cmbRABEdits.ValueMember = "org_code"
                cmbRABEdits.SelectedIndex = 1 ' nothing selected by default

                cmbBranch.DataSource = dt
                cmbBranch.DisplayMember = "org_code"
                cmbBranch.ValueMember = "org_code"
                cmbBranch.SelectedIndex = 1 ' nothing selected by default

                cmbIndustryRAB.DataSource = dt
                cmbIndustryRAB.DisplayMember = "org_code"
                cmbIndustryRAB.ValueMember = "org_code"
                cmbIndustryRAB.SelectedIndex = 1 ' nothing selected by default

                ComboBox12.DataSource = dt
                ComboBox12.DisplayMember = "org_code"
                ComboBox12.ValueMember = "org_code"
                ComboBox12.SelectedIndex = 1 ' nothing selected by default

                cmbRAB1.DataSource = dt
                cmbRAB1.DisplayMember = "org_code"
                cmbRAB1.ValueMember = "org_code"
                cmbRAB1.SelectedIndex = 1 ' nothing selected by default

                cmbInternetRAB.DataSource = dt
                cmbInternetRAB.DisplayMember = "org_code"
                cmbInternetRAB.ValueMember = "org_code"
                cmbInternetRAB.SelectedIndex = 1 ' nothing selected by default

                ComboBox2.DataSource = dt
                ComboBox2.DisplayMember = "org_code"
                ComboBox2.ValueMember = "org_code"
                ComboBox2.SelectedIndex = 1 ' nothing selected by default

                cmbMailingRAB.DataSource = dt
                cmbMailingRAB.DisplayMember = "org_code"
                cmbMailingRAB.ValueMember = "org_code"
                cmbMailingRAB.SelectedIndex = 1 ' nothing selected by default
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading RAB list: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub btnLoginCount_Click(sender As Object, e As EventArgs) Handles btnLoginCount.Click
        ClearGrid(dvgSummary)
        ' --- Validate year from cmbYearSummary ---
        If String.IsNullOrWhiteSpace(cmbYearSummary.Text) Then
            MessageBox.Show("Please select a year first.",
                        "Missing Year",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim yearSummary As Integer
        If Not Integer.TryParse(cmbYearSummary.Text, yearSummary) Then
            MessageBox.Show("Invalid year value. Please check your selection.",
                        "Invalid Year",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' Branch filter (optional): blank = all branches
        Dim branch As String = ""
        If cmbRAB2.Text IsNot Nothing Then
            branch = cmbRAB2.Text.Trim()
        End If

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

                cmd.Parameters.AddWithValue("@YearSummary", yearSummary)
                cmd.Parameters.AddWithValue("@Branch", branch)

                Dim da As New MySqlDataAdapter(cmd)
                Dim dt As New DataTable()

                conn.Open()
                da.Fill(dt)

                dvgSummary.DataSource = dt
                dvgSummary.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgSummary.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading login counts: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub btnMonthlyCount_Click(sender As Object, e As EventArgs) Handles btnMonthlyCount.Click
        ClearGrid(dvgSummary)
        ' --- Validate year from cmbYearSummary ---
        If String.IsNullOrWhiteSpace(cmbYearSummary.Text) Then
            MessageBox.Show("Please select a year first.",
                        "Missing Year",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim yearSummary As Integer
        If Not Integer.TryParse(cmbYearSummary.Text, yearSummary) Then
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
        GROUP BY 
            VABranch
        ORDER BY 
            VABranch;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@YearSummary", yearSummary)

                Dim da As New MySqlDataAdapter(cmd)
                Dim dt As New DataTable()

                conn.Open()
                da.Fill(dt)

                dvgSummary.DataSource = dt
                dvgSummary.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgSummary.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading monthly login counts: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub dvgSummary_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dvgSummary.CellClick
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub
        If dvgSummary.Columns(e.ColumnIndex).Name <> "LoginCount" Then Exit Sub

        Dim yearSummary As Integer = CInt(dvgSummary.Rows(e.RowIndex).Cells("Year").Value)
        Dim rab As String = dvgSummary.Rows(e.RowIndex).Cells("RAB").Value.ToString()
        Dim pcName As String = dvgSummary.Rows(e.RowIndex).Cells("PC Name").Value.ToString()
        Dim mac As String = dvgSummary.Rows(e.RowIndex).Cells("Mac Address").Value.ToString()
        Dim ip As String = dvgSummary.Rows(e.RowIndex).Cells("IP Address").Value.ToString()

        Dim dt As DataTable = GetLoginDetails(yearSummary, rab, pcName, mac, ip)
        ShowDataGridPopup(dt, $"Login Details - {yearSummary} | {rab} | {pcName}")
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

    Private Sub btnExecute_Click(sender As Object, e As EventArgs) Handles btnRABCount.Click
        ClearGrid(dvgLoad)

        ' --- Validate that all date fields have values ---
        If String.IsNullOrWhiteSpace(cmbMonth1.Text) OrElse
       String.IsNullOrWhiteSpace(cmbMonth2.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYear1.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYear2.Text) Then

            MessageBox.Show("Please select both FROM and TO month/year before executing.",
                        "Missing Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim monthFrom As Integer, yearFrom As Integer, monthTo As Integer, yearTo As Integer

        If Not Integer.TryParse(cmbMonth1.Text, monthFrom) OrElse
       Not Integer.TryParse(cmbMonth2.Text, monthTo) OrElse
       Not Integer.TryParse(cmbYear1.Text, yearFrom) OrElse
       Not Integer.TryParse(cmbYear2.Text, yearTo) Then

            MessageBox.Show("Invalid month or year value. Please check your selections.",
                        "Invalid Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        If (yearTo < yearFrom) OrElse (yearTo = yearFrom AndAlso monthTo < monthFrom) Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date. Please check the selected dates.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Validate docket tag selection ---
        If cmbDocketTag.SelectedValue Is Nothing OrElse Not IsNumeric(cmbDocketTag.SelectedValue) Then
            MessageBox.Show("Please select a docket tag first.",
                        "Missing Docket Tag",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim docketTagId As Integer = CInt(cmbDocketTag.SelectedValue)

        Dim sql As String =
"SELECT
    t.RAB,
    t.TotalCases,
    t.TotalContract,
    t.Percentage
FROM
(
    -- per RAB rows
    SELECT
        q.RAB,
        q.TotalCases,
        q.TotalContract,
        CASE 
            WHEN q.TotalCases = 0 THEN 0
            ELSE (q.TotalContract * 100.0) / q.TotalCases
        END AS Percentage,
        0 AS SortOrder
    FROM (
        SELECT
            d.org_code AS RAB,
            COUNT(DISTINCT CASE WHEN c.case_type_code = 'CASE' THEN c.case_id END) AS TotalCases,
            COUNT(DISTINCT CASE WHEN dt.docket_tag_id = @DocketTagId THEN c.case_id END) AS TotalContract
        FROM ects.cases c
        JOIN ects.dockets d
            ON c.docket_id = d.docket_id
        LEFT JOIN ects.docket_tags dt
            ON d.docket_id = dt.docket_id
        WHERE
            (
                (YEAR(c.filed_date) > @YearFrom OR
                 (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
                AND
                (YEAR(c.filed_date) < @YearTo OR
                 (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
            )
        GROUP BY
            d.org_code
    ) AS q

    UNION ALL

    -- TOTAL row
    SELECT
        'TOTAL' AS RAB,
        COUNT(DISTINCT CASE WHEN c.case_type_code = 'CASE' THEN c.case_id END) AS TotalCases,
        COUNT(DISTINCT CASE WHEN dt.docket_tag_id = @DocketTagId THEN c.case_id END) AS TotalContract,
        CASE
            WHEN COUNT(DISTINCT CASE WHEN c.case_type_code = 'CASE' THEN c.case_id END) = 0 THEN 0
            ELSE (COUNT(DISTINCT CASE WHEN dt.docket_tag_id = @DocketTagId THEN c.case_id END) * 100.0)
                 / COUNT(DISTINCT CASE WHEN c.case_type_code = 'CASE' THEN c.case_id END)
        END AS Percentage,
        1 AS SortOrder
    FROM ects.cases c
    JOIN ects.dockets d
        ON c.docket_id = d.docket_id
    LEFT JOIN ects.docket_tags dt
        ON d.docket_id = dt.docket_id
    WHERE
        (
            (YEAR(c.filed_date) > @YearFrom OR
             (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
            AND
            (YEAR(c.filed_date) < @YearTo OR
             (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
        )
) AS t
ORDER BY
    t.SortOrder,
    t.RAB;"

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
            cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
            cmd.Parameters.AddWithValue("@MonthTo", monthTo)
            cmd.Parameters.AddWithValue("@YearTo", yearTo)
            cmd.Parameters.AddWithValue("@DocketTagId", docketTagId)

            Dim da As New MySqlDataAdapter(cmd)
            Dim dt As New DataTable()

            conn.Open()
            da.Fill(dt)

            dvgLoad.DataSource = dt

            If dvgLoad.Columns.Contains("Percentage") Then
                dvgLoad.Columns("Percentage").HeaderText = "Percentage(%)"
                dvgLoad.Columns("Percentage").DefaultCellStyle.Format = "N2"
            End If
        End Using
    End Sub


    Private Sub dvgLoad1_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dvgLoad.CellClick
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        If dvgLoad.Columns(e.ColumnIndex).Name <> "TotalContract" Then Exit Sub
        If Not dvgLoad.Columns.Contains("RAB") Then Exit Sub

        If cmbDocketTag.SelectedValue Is Nothing OrElse Not IsNumeric(cmbDocketTag.SelectedValue) Then
            MessageBox.Show("Please select a docket tag first.",
                        "Missing Docket Tag",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim docketTagId As Integer = CInt(cmbDocketTag.SelectedValue)

        Dim orgCode As String = dvgLoad.Rows(e.RowIndex).Cells("RAB").Value.ToString().Trim()
        Dim orgFilter As String = If(orgCode.Equals("TOTAL", StringComparison.OrdinalIgnoreCase), "", orgCode)

        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(dvgLoad.Rows(e.RowIndex).Cells("TotalContract").Value), cnt)
        If cnt = 0 Then
            MessageBox.Show("No cases to display for this row.",
                        "No Data",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information)
            Exit Sub
        End If

        Dim monthFrom As Integer, yearFrom As Integer, monthTo As Integer, yearTo As Integer
        If Not Integer.TryParse(cmbMonth1.Text, monthFrom) OrElse
       Not Integer.TryParse(cmbYear1.Text, yearFrom) OrElse
       Not Integer.TryParse(cmbMonth2.Text, monthTo) OrElse
       Not Integer.TryParse(cmbYear2.Text, yearTo) Then

            MessageBox.Show("Invalid month/year selection. Please check FROM/TO values.",
                        "Invalid Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dt As DataTable = GetLaborContractCaseDetails(orgFilter, docketTagId, monthFrom, yearFrom, monthTo, yearTo)

        Dim titleOrg As String = If(orgFilter = "", "ALL RAB", orgFilter)
        ShowDataGridPopup(dt, $"Cases (Tag {docketTagId}) - {titleOrg} | {yearFrom}-{monthFrom:D2} to {yearTo}-{monthTo:D2}")
    End Sub

    Private Function GetLaborContractCaseDetails(orgCode As String,
                                            docketTagId As Integer,
                                            monthFrom As Integer, yearFrom As Integer,
                                            monthTo As Integer, yearTo As Integer) As DataTable

        Dim sql As String =
"SELECT DISTINCT
    d.org_code AS `RAB`,
    UPPER(CONCAT(
        eu.lname, ', ', eu.fname,
        IF(eu.mname IS NULL OR eu.mname = '', '', CONCAT(' ', eu.mname))
    )) AS `Arbiter`,
    d.docket_number AS `Docket No`,
    c.case_id AS `Case ID`,
    c.case_title AS `Case Title`,
    c.case_type_code AS `Case Type`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Filed Date`
FROM ects.cases c
JOIN ects.dockets d
    ON c.docket_id = d.docket_id
JOIN ects.docket_tags dt
    ON dt.docket_id = d.docket_id
   AND dt.docket_tag_id = @DocketTagId
LEFT JOIN ects_core.users eu
    ON eu.user_id = c.process_by
WHERE
    c.case_type_code = 'CASE'
    AND (
        (YEAR(c.filed_date) > @YearFrom OR (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
        AND
        (YEAR(c.filed_date) < @YearTo OR (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
    )
    AND (@OrgCode = '' OR d.org_code = @OrgCode)
ORDER BY
    d.org_code,
    eu.lname,
    c.filed_date,
    d.docket_number;"

        Dim dtResult As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
            cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
            cmd.Parameters.AddWithValue("@MonthTo", monthTo)
            cmd.Parameters.AddWithValue("@YearTo", yearTo)
            cmd.Parameters.AddWithValue("@OrgCode", orgCode)
            cmd.Parameters.AddWithValue("@DocketTagId", docketTagId)

            Dim da As New MySqlDataAdapter(cmd)
            conn.Open()
            da.Fill(dtResult)
        End Using

        Return dtResult
    End Function



    Private Sub btnArbiterCount_Click(sender As Object, e As EventArgs) Handles btnArbiterCount.Click
        ClearGrid(dvgLoad)

        ' --- Validate dates ---
        If String.IsNullOrWhiteSpace(cmbMonth1.Text) OrElse
       String.IsNullOrWhiteSpace(cmbMonth2.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYear1.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYear2.Text) Then

            MessageBox.Show("Please select both FROM and TO month/year before executing.",
                        "Missing Date Values", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim monthFrom As Integer, yearFrom As Integer, monthTo As Integer, yearTo As Integer
        If Not Integer.TryParse(cmbMonth1.Text, monthFrom) OrElse
       Not Integer.TryParse(cmbMonth2.Text, monthTo) OrElse
       Not Integer.TryParse(cmbYear1.Text, yearFrom) OrElse
       Not Integer.TryParse(cmbYear2.Text, yearTo) Then

            MessageBox.Show("Invalid month or year value. Please check your selections.",
                        "Invalid Date Values", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        If (yearTo < yearFrom) OrElse (yearTo = yearFrom AndAlso monthTo < monthFrom) Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- REQUIRED: org_code filter ---
        Dim orgCode As String = If(cmbBranch.Text, "").Trim()
        If orgCode = "" Then
            MessageBox.Show("Please select a branch/office.", "Missing Branch",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' --- REQUIRED: docket tag selection ---
        If cmbDocketTag.SelectedValue Is Nothing OrElse String.IsNullOrWhiteSpace(cmbDocketTag.SelectedValue.ToString()) Then
            MessageBox.Show("Please select a docket tag.", "Missing Tag",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim tagId As Integer
        If Not Integer.TryParse(cmbDocketTag.SelectedValue.ToString(), tagId) Then
            MessageBox.Show("Invalid docket tag selection.", "Invalid Tag",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim sql As String =
"SELECT
    q.RAB,
    q.ArbiterId,
    q.Arbiter,
    q.TotalCases,
    q.LaborContract,
    CASE WHEN q.TotalCases = 0 THEN 0 ELSE ROUND((q.LaborContract * 100.0) / q.TotalCases, 2) END AS Percentage
FROM (
    SELECT
        d.org_code AS RAB,
        eu.user_id AS ArbiterId,
        UPPER(CONCAT(
            eu.lname, ', ', eu.fname,
            IF(eu.mname IS NULL OR eu.mname = '', '', CONCAT(' ', eu.mname))
        )) AS Arbiter,
        COUNT(DISTINCT c.case_id) AS TotalCases,
        COUNT(DISTINCT CASE WHEN dt.docket_tag_id = @TagId THEN c.case_id END) AS LaborContract
    FROM ects.cases c
    JOIN ects.dockets d ON c.docket_id = d.docket_id
    LEFT JOIN ects.docket_tags dt ON d.docket_id = dt.docket_id
    JOIN ects_core.users eu ON eu.user_id = c.process_by
    JOIN ects_core.user_roles ur ON ur.user_id = eu.user_id
    WHERE
        c.case_type_code = 'CASE'
        AND c.process_by IS NOT NULL
        AND ur.role_code = 'LABOR_ARBITER'
        AND eu.status = 'STATUS_ACTIVE'
        AND d.org_code = @OrgCode
        AND (
            (YEAR(c.filed_date) > @YearFrom OR (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
            AND
            (YEAR(c.filed_date) < @YearTo OR (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
        )
    GROUP BY d.org_code, eu.user_id, eu.lname, eu.fname, eu.mname
) AS q
ORDER BY q.RAB, q.Arbiter;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
                cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
                cmd.Parameters.AddWithValue("@MonthTo", monthTo)
                cmd.Parameters.AddWithValue("@YearTo", yearTo)
                cmd.Parameters.AddWithValue("@OrgCode", orgCode)
                cmd.Parameters.AddWithValue("@TagId", tagId)

                Dim da As New MySqlDataAdapter(cmd)
                Dim dt As New DataTable()

                conn.Open()
                da.Fill(dt)

                dvgLoad.DataSource = dt
                dvgLoad.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells

                ' Hide ArbiterId but keep it usable for click filtering
                If dvgLoad.Columns.Contains("ArbiterId") Then
                    dvgLoad.Columns("ArbiterId").Visible = False
                End If

                ' Format Percentage
                If dvgLoad.Columns.Contains("Percentage") Then
                    dvgLoad.Columns("Percentage").HeaderText = "Percentage(%)"
                    dvgLoad.Columns("Percentage").DefaultCellStyle.Format = "N2"
                End If

                ' Make tagged column look clickable
                If dvgLoad.Columns.Contains("LaborContract") Then
                    dvgLoad.Columns("LaborContract").HeaderText = $"{cmbDocketTag.Text.Trim()} Cases"
                    dvgLoad.Columns("LaborContract").DefaultCellStyle.ForeColor = Color.Blue
                    dvgLoad.Columns("LaborContract").DefaultCellStyle.Font = New Font(dvgLoad.Font, FontStyle.Underline)
                End If
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading arbiter counts: " & ex.Message,
                        "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub dvgLoad_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dvgLoad.CellClick
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        Dim col As DataGridViewColumn = dvgLoad.Columns(e.ColumnIndex)
        If col Is Nothing Then Exit Sub

        ' Must be the tagged-count column
        If Not String.Equals(col.Name, "LaborContract", StringComparison.OrdinalIgnoreCase) Then Exit Sub

        ' if count is 0, don't open
        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(dvgLoad.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        ' must have these fields
        If Not dvgLoad.Columns.Contains("RAB") OrElse Not dvgLoad.Columns.Contains("ArbiterId") Then
            MessageBox.Show("Missing required columns (RAB / ArbiterId).", "Missing Columns",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim orgCode As String = Convert.ToString(dvgLoad.Rows(e.RowIndex).Cells("RAB").Value).Trim()

        Dim arbiterId As Integer = 0
        Integer.TryParse(Convert.ToString(dvgLoad.Rows(e.RowIndex).Cells("ArbiterId").Value), arbiterId)
        If arbiterId <= 0 Then Exit Sub

        Dim arbiterName As String = ""
        If dvgLoad.Columns.Contains("Arbiter") Then
            arbiterName = Convert.ToString(dvgLoad.Rows(e.RowIndex).Cells("Arbiter").Value).Trim()
        End If

        ' read selected tag
        Dim tagId As Integer
        If cmbDocketTag.SelectedValue Is Nothing OrElse Not Integer.TryParse(cmbDocketTag.SelectedValue.ToString(), tagId) Then
            MessageBox.Show("Please select a valid docket tag.", "Invalid Tag",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' date filters again
        Dim monthFrom As Integer, yearFrom As Integer, monthTo As Integer, yearTo As Integer
        If Not Integer.TryParse(cmbMonth1.Text, monthFrom) OrElse
       Not Integer.TryParse(cmbYear1.Text, yearFrom) OrElse
       Not Integer.TryParse(cmbMonth2.Text, monthTo) OrElse
       Not Integer.TryParse(cmbYear2.Text, yearTo) Then

            MessageBox.Show("Invalid FROM/TO month/year.", "Invalid Filters",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dtDetails As DataTable =
        GetLaborContractCaseDetails1(orgCode, arbiterId, tagId, monthFrom, yearFrom, monthTo, yearTo)

        Dim titleArb As String = If(arbiterName = "", $"ArbiterId={arbiterId}", arbiterName)
        ShowDataGridPopup(dtDetails, $"Cases | {orgCode} | {titleArb} | Tag {tagId} ({cmbDocketTag.Text.Trim()})")
    End Sub

    Private Function GetLaborContractCaseDetails1(orgCode As String, arbiterId As Integer, tagId As Integer,
                                              monthFrom As Integer, yearFrom As Integer,
                                              monthTo As Integer, yearTo As Integer) As DataTable

        Dim sql As String =
"SELECT DISTINCT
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

-- ✅ selected tag
JOIN ects.docket_tags dt
    ON d.docket_id = dt.docket_id
   AND dt.docket_tag_id = @TagId

LEFT JOIN ects_core.users eu
    ON eu.user_id = c.process_by

-- Latest disposition per docket
LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MaxDate
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) xm ON bb.docket_id = xm.docket_id AND bb.disposition_id = xm.MaxDate
) dd ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    c.case_type_code = 'CASE'
    AND c.process_by IS NOT NULL
    AND d.org_code = @OrgCode
    AND c.process_by = @ArbiterId
    AND (
        (YEAR(c.filed_date) > @YearFrom OR (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
        AND
        (YEAR(c.filed_date) < @YearTo OR (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
    )
ORDER BY d.created_date DESC;"

        Dim dtResult As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.AddWithValue("@OrgCode", orgCode)
            cmd.Parameters.AddWithValue("@ArbiterId", arbiterId)
            cmd.Parameters.AddWithValue("@TagId", tagId)

            cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
            cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
            cmd.Parameters.AddWithValue("@MonthTo", monthTo)
            cmd.Parameters.AddWithValue("@YearTo", yearTo)

            Dim da As New MySqlDataAdapter(cmd)
            conn.Open()
            da.Fill(dtResult)
        End Using

        Return dtResult
    End Function

    Private Sub btnDispositionCount_Click(sender As Object, e As EventArgs) Handles btnDispositionCount.Click
        ClearGrid(DataGridView1)
        ' --- Validate that all date fields have values ---
        If String.IsNullOrWhiteSpace(ComboBox3.Text) OrElse
       String.IsNullOrWhiteSpace(ComboBox9.Text) OrElse
       String.IsNullOrWhiteSpace(ComboBox7.Text) OrElse
       String.IsNullOrWhiteSpace(ComboBox11.Text) Then

            MessageBox.Show("Please select both FROM and TO month/year before executing.",
                        "Missing Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Safely parse month/year values ---
        Dim monthFrom As Integer
        Dim yearFrom As Integer
        Dim monthTo As Integer
        Dim yearTo As Integer

        If Not Integer.TryParse(ComboBox3.Text, monthFrom) OrElse
       Not Integer.TryParse(ComboBox9.Text, monthTo) OrElse
       Not Integer.TryParse(ComboBox7.Text, yearFrom) OrElse
       Not Integer.TryParse(ComboBox11.Text, yearTo) Then

            MessageBox.Show("Invalid month or year value. Please check your selections.",
                        "Invalid Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Read and validate month/year range (FROM: 1, TO: 2) ---
        If (yearTo < yearFrom) OrElse (yearTo = yearFrom AndAlso monthTo < monthFrom) Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Branch / office code ---
        Dim orgCode As String = ComboBox12.Text.Trim()
        If orgCode = "" Then
            MessageBox.Show("Please select a branch/office.", "Missing Branch",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim sql As String =
        "SELECT
            YEAR(c.filed_date) AS `Year`,
            IFNULL(pdt.disposition_type, 'Pending') AS `Disposition Type`,
            COUNT(DISTINCT c.case_id) AS `No of Cases`
        FROM ects.cases c
        JOIN ects.dockets d
            ON c.docket_id = d.docket_id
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
            (
                (YEAR(c.filed_date) > @YearFrom OR
                 (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
                AND
                (YEAR(c.filed_date) < @YearTo OR
                 (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
            )
            AND d.org_code = @OrgCode
        GROUP BY
            YEAR(c.filed_date),
            `Disposition Type`
        ORDER BY
            `Year`,
            `Disposition Type`;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
                cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
                cmd.Parameters.AddWithValue("@MonthTo", monthTo)
                cmd.Parameters.AddWithValue("@YearTo", yearTo)
                cmd.Parameters.AddWithValue("@OrgCode", orgCode)

                Dim da As New MySqlDataAdapter(cmd)
                Dim dt As New DataTable()

                conn.Open()
                da.Fill(dt)

                DataGridView1.DataSource = dt

                DataGridView1.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading disposition counts: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub DataGridView1_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView1.CellClick
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        Dim header As String = DataGridView1.Columns(e.ColumnIndex).HeaderText

        ' Only respond to these clickable columns
        Dim clickable As String() = {"No of Cases", "Updated", "Total cases", "AUpdated", "ATotal cases"}
        If Not clickable.Any(Function(h) String.Equals(h, header, StringComparison.OrdinalIgnoreCase)) Then Exit Sub

        ' If clicked value is 0, do nothing
        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(DataGridView1.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        ' Read date filters (shared)
        Dim monthFrom As Integer, yearFrom As Integer, monthTo As Integer, yearTo As Integer
        If Not Integer.TryParse(ComboBox3.Text, monthFrom) OrElse
       Not Integer.TryParse(ComboBox7.Text, yearFrom) OrElse
       Not Integer.TryParse(ComboBox9.Text, monthTo) OrElse
       Not Integer.TryParse(ComboBox11.Text, yearTo) Then
            MessageBox.Show("Invalid month/year filters.", "Invalid Filters", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- DISPOSITION SUMMARY: No of Cases ---
        If String.Equals(header, "No of Cases", StringComparison.OrdinalIgnoreCase) Then
            Dim orgCode As String = ComboBox12.Text.Trim()
            If orgCode = "" Then Exit Sub

            Dim yr As Integer = CInt(DataGridView1.Rows(e.RowIndex).Cells("Year").Value)
            Dim disp As String = Convert.ToString(DataGridView1.Rows(e.RowIndex).Cells("Disposition Type").Value)

            Dim dtDetails = GetDispositionCaseDetails(orgCode, yr, disp, monthFrom, yearFrom, monthTo, yearTo)
            ShowDataGridPopup(dtDetails, $"Cases | {orgCode} | {yr} | {disp}")
            Exit Sub
        End If

        ' --- ARBITER GRID: AUpdated / ATotal cases ---
        If String.Equals(header, "AUpdated", StringComparison.OrdinalIgnoreCase) OrElse
       String.Equals(header, "ATotal cases", StringComparison.OrdinalIgnoreCase) Then

            Dim orgCode As String = ComboBox12.Text.Trim()
            If orgCode = "" Then Exit Sub

            Dim fullName As String = Convert.ToString(DataGridView1.Rows(e.RowIndex).Cells("Full Name").Value).Trim()
            If fullName = "" Then Exit Sub

            Dim dt As DataTable
            If String.Equals(header, "AUpdated", StringComparison.OrdinalIgnoreCase) Then
                dt = GetArbiterUpdatedDetails(fullName, orgCode, monthFrom, yearFrom, monthTo, yearTo)
                ShowDataGridPopup(dt, $"Updated Details | {orgCode} | {fullName}")
            Else
                dt = GetArbiterTotalCasesDetails(fullName, orgCode, monthFrom, yearFrom, monthTo, yearTo)
                ShowDataGridPopup(dt, $"Total Cases | {orgCode} | {fullName}")
            End If

            Exit Sub
        End If

        ' --- RAB DOCKET TYPE GRID: Updated / Total cases ---
        If String.Equals(header, "Updated", StringComparison.OrdinalIgnoreCase) OrElse
       String.Equals(header, "Total cases", StringComparison.OrdinalIgnoreCase) Then

            Dim rab As String = Convert.ToString(DataGridView1.Rows(e.RowIndex).Cells("RAB").Value).Trim()
            Dim docketType As String = Convert.ToString(DataGridView1.Rows(e.RowIndex).Cells("Docket Type").Value).Trim()

            Dim dt As DataTable
            If String.Equals(header, "Updated", StringComparison.OrdinalIgnoreCase) Then
                dt = GetUpdatedDocketDetails(rab, docketType, monthFrom, yearFrom, monthTo, yearTo)
                ShowDataGridPopup(dt, $"Updated Details | {rab} | {docketType}")
            Else
                dt = GetTotalCaseDetails(rab, docketType, monthFrom, yearFrom, monthTo, yearTo)
                ShowDataGridPopup(dt, $"Total Case Details | {rab} | {docketType}")
            End If

            Exit Sub
        End If
    End Sub

    Private Function GetDispositionCaseDetails(orgCode As String, yr As Integer, dispType As String,
                                          monthFrom As Integer, yearFrom As Integer,
                                          monthTo As Integer, yearTo As Integer) As DataTable

        Dim sql As String =
"SELECT DISTINCT
    d.docket_id AS `Docket ID`,
    d.docket_number AS `Docket Number`,
    DATE_FORMAT(d.created_date, '%Y-%m-%d %H:%i:%s') AS `Created Date`,
    c.case_title AS `Case Title`,
    CONCAT(u.lname, ', ', u.fname) AS `Labor Arbiter`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition Type`
FROM ects.cases c
JOIN ects.dockets d ON d.docket_id = c.docket_id
JOIN ects_core.users u ON u.user_id = c.process_by

LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MaxDate
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) xm ON bb.docket_id = xm.docket_id AND bb.disposition_id = xm.MaxDate
) dd ON dd.docket_id = d.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    d.org_code = @OrgCode
    AND YEAR(c.filed_date) = @YearClicked
    AND IFNULL(pdt.disposition_type, 'Pending') = @DispType
    AND (
        (YEAR(c.filed_date) > @YearFrom OR (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
        AND
        (YEAR(c.filed_date) < @YearTo OR (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
    )
ORDER BY d.created_date DESC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.AddWithValue("@OrgCode", orgCode)
            cmd.Parameters.AddWithValue("@YearClicked", yr)
            cmd.Parameters.AddWithValue("@DispType", dispType)

            cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
            cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
            cmd.Parameters.AddWithValue("@MonthTo", monthTo)
            cmd.Parameters.AddWithValue("@YearTo", yearTo)

            Dim da As New MySqlDataAdapter(cmd)
            conn.Open()
            da.Fill(dt)
        End Using

        Return dt
    End Function




    Private Sub btnDispositionCount1_Click(sender As Object, e As EventArgs) Handles btnDispositionCount1.Click
        ClearGrid(DataGridView1)
        ' --- Validate that all date fields have values ---
        If String.IsNullOrWhiteSpace(ComboBox3.Text) OrElse
       String.IsNullOrWhiteSpace(ComboBox9.Text) OrElse
       String.IsNullOrWhiteSpace(ComboBox7.Text) OrElse
       String.IsNullOrWhiteSpace(ComboBox11.Text) Then

            MessageBox.Show("Please select both FROM and TO month/year before executing.",
                        "Missing Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Safely parse month/year values ---
        Dim monthFrom As Integer
        Dim yearFrom As Integer
        Dim monthTo As Integer
        Dim yearTo As Integer

        If Not Integer.TryParse(ComboBox3.Text, monthFrom) OrElse
       Not Integer.TryParse(ComboBox9.Text, monthTo) OrElse
       Not Integer.TryParse(ComboBox7.Text, yearFrom) OrElse
       Not Integer.TryParse(ComboBox11.Text, yearTo) Then

            MessageBox.Show("Invalid month or year value. Please check your selections.",
                        "Invalid Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Validate month/year range ---
        If (yearTo < yearFrom) OrElse (yearTo = yearFrom AndAlso monthTo < monthFrom) Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Validate branch/office (needed by @OrgCode) ---
        Dim orgCode As String = If(ComboBox12.Text, "").Trim()
        If orgCode = "" Then
            MessageBox.Show("Please select a branch/office.",
                        "Missing Branch",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim sql As String =
        "SELECT 
            x.`Full Name`,
            x.Updated AS `AUpdated`,
            x.TotalCases AS `ATotal cases`,
            CASE WHEN x.TotalCases = 0 THEN 0 ELSE ROUND((x.Updated * 100.0) / x.TotalCases, 2) END AS `Percentage`
        FROM
        (
            SELECT
                CONCAT(u.lname, ', ', u.fname) AS `Full Name`,
                COUNT(DISTINCT CASE WHEN dd.date_disposed IS NOT NULL THEN d.docket_id END) AS Updated,
                COUNT(DISTINCT d.docket_id) AS TotalCases
            FROM ects.cases c
            JOIN ects.dockets d
                ON d.docket_id = c.docket_id

            -- latest disposition per docket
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

            JOIN ects_core.users u
                ON u.user_id = c.process_by
            JOIN ects_core.user_roles ur
                ON ur.user_id = u.user_id

            WHERE
                c.process_by IS NOT NULL
                AND c.case_type_code = 'CASE'
                AND ur.role_code = 'LABOR_ARBITER'
                AND u.status = 'STATUS_ACTIVE'
                AND d.org_code = @OrgCode
                AND (
                    (YEAR(c.filed_date) > @YearFrom OR (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
                    AND
                    (YEAR(c.filed_date) < @YearTo OR (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
                )
            GROUP BY
                u.user_id, u.lname, u.fname
        ) x
        ORDER BY x.`Full Name`;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
                cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
                cmd.Parameters.AddWithValue("@MonthTo", monthTo)
                cmd.Parameters.AddWithValue("@YearTo", yearTo)
                cmd.Parameters.AddWithValue("@OrgCode", orgCode)

                Dim da As New MySqlDataAdapter(cmd)
                Dim dt As New DataTable()

                conn.Open()
                da.Fill(dt)

                DataGridView1.DataSource = dt

                DataGridView1.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
            End Using

            ' Format Percentage column
            If DataGridView1.Columns.Contains("Percentage") Then
                DataGridView1.Columns("Percentage").HeaderText = "Percentage(%)"
                DataGridView1.Columns("Percentage").DefaultCellStyle.Format = "N2"
            End If

        Catch ex As Exception
            MessageBox.Show("Error loading arbiter disposed/total counts: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub DataGridView1_ArbiterUpdated_CellClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        ' Trigger only when clicking the Updated column
        If DataGridView1.Columns(e.ColumnIndex).HeaderText <> "AUpdated" Then Exit Sub

        ' If Updated = 0, do nothing
        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(DataGridView1.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        ' Get the Arbiter name exactly as displayed
        Dim fullName As String = Convert.ToString(DataGridView1.Rows(e.RowIndex).Cells("Full Name").Value).Trim()
        If fullName = "" Then Exit Sub

        ' Get OrgCode again
        Dim orgCode As String = If(ComboBox12.Text, "").Trim()
        If orgCode = "" Then
            MessageBox.Show("Please select a branch/office first.", "Missing Branch",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' Get date filters
        Dim monthFrom As Integer, yearFrom As Integer, monthTo As Integer, yearTo As Integer
        If Not Integer.TryParse(ComboBox3.Text, monthFrom) OrElse
       Not Integer.TryParse(ComboBox7.Text, yearFrom) OrElse
       Not Integer.TryParse(ComboBox9.Text, monthTo) OrElse
       Not Integer.TryParse(ComboBox11.Text, yearTo) Then

            MessageBox.Show("Invalid month/year filters.", "Invalid Filters",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        ' Load detail data
        Dim dt As DataTable = GetArbiterUpdatedDetails(fullName, orgCode, monthFrom, yearFrom, monthTo, yearTo)

        ' Show popup window containing only a DataGridView
        ShowDataGridPopup(dt, $"Updated Details | {orgCode} | {fullName}")
    End Sub

    Private Function GetArbiterUpdatedDetails(fullName As String,
                                         orgCode As String,
                                         monthFrom As Integer, yearFrom As Integer,
                                         monthTo As Integer, yearTo As Integer) As DataTable

        Dim sql As String =
"SELECT DISTINCT
    d.docket_number AS `Docket Number`,
    DATE_FORMAT(d.created_date, '%Y-%m-%d %H:%i:%s') AS `Created Date`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Status`,
    CONCAT(u.lname, ', ', u.fname) AS `Labor Arbiter`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id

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

JOIN ects_core.users u
    ON u.user_id = c.process_by

JOIN ects_core.user_roles ur
    ON ur.user_id = u.user_id

WHERE
    c.process_by IS NOT NULL
    AND c.case_type_code = 'CASE'
    AND ur.role_code = 'LABOR_ARBITER'
    AND u.status = 'STATUS_ACTIVE'
    AND d.org_code = @OrgCode
    AND CONCAT(u.lname, ', ', u.fname) = @FullName
    AND dd.date_disposed IS NOT NULL
    AND (
        (YEAR(c.filed_date) > @YearFrom OR (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
        AND
        (YEAR(c.filed_date) < @YearTo OR (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
    )
ORDER BY d.created_date DESC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.AddWithValue("@OrgCode", orgCode)
            cmd.Parameters.AddWithValue("@FullName", fullName)

            cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
            cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
            cmd.Parameters.AddWithValue("@MonthTo", monthTo)
            cmd.Parameters.AddWithValue("@YearTo", yearTo)

            Dim da As New MySqlDataAdapter(cmd)
            conn.Open()
            da.Fill(dt)
        End Using

        Return dt
    End Function

    Private Sub DataGridView1_ArbiterTotalCases_CellClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        Dim colHeader As String = DataGridView1.Columns(e.ColumnIndex).HeaderText

        ' Only react to these two columns
        If colHeader <> "AUpdated" AndAlso colHeader <> "ATotal cases" Then Exit Sub

        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(DataGridView1.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        Dim fullName As String = Convert.ToString(DataGridView1.Rows(e.RowIndex).Cells("Full Name").Value).Trim()
        If fullName = "" Then Exit Sub

        Dim orgCode As String = If(ComboBox12.Text, "").Trim()
        If orgCode = "" Then
            MessageBox.Show("Please select a branch/office first.", "Missing Branch",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim monthFrom As Integer, yearFrom As Integer, monthTo As Integer, yearTo As Integer
        If Not Integer.TryParse(ComboBox3.Text, monthFrom) OrElse
       Not Integer.TryParse(ComboBox7.Text, yearFrom) OrElse
       Not Integer.TryParse(ComboBox9.Text, monthTo) OrElse
       Not Integer.TryParse(ComboBox11.Text, yearTo) Then

            MessageBox.Show("Invalid month/year filters.", "Invalid Filters",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dt As DataTable

        If colHeader = "Updated" Then
            dt = GetArbiterUpdatedDetails(fullName, orgCode, monthFrom, yearFrom, monthTo, yearTo)
            ShowDataGridPopup(dt, $"UPDATED Cases | {orgCode} | {fullName}")
        Else
            dt = GetArbiterTotalCasesDetails(fullName, orgCode, monthFrom, yearFrom, monthTo, yearTo)
            ShowDataGridPopup(dt, $"TOTAL Cases | {orgCode} | {fullName}")
        End If
    End Sub

    Private Function GetArbiterTotalCasesDetails(fullName As String,
                                            orgCode As String,
                                            monthFrom As Integer, yearFrom As Integer,
                                            monthTo As Integer, yearTo As Integer) As DataTable

        Dim sql As String =
"SELECT DISTINCT
    d.docket_number AS `Docket Number`,
    DATE_FORMAT(d.created_date, '%Y-%m-%d %H:%i:%s') AS `Created Date`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Status`,
    CONCAT(u.lname, ', ', u.fname) AS `Labor Arbiter`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id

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

JOIN ects_core.users u
    ON u.user_id = c.process_by

JOIN ects_core.user_roles ur
    ON ur.user_id = u.user_id

WHERE
    c.process_by IS NOT NULL
    AND c.case_type_code = 'CASE'
    AND ur.role_code = 'LABOR_ARBITER'
    AND u.status = 'STATUS_ACTIVE'
    AND d.org_code = @OrgCode
    AND CONCAT(u.lname, ', ', u.fname) = @FullName
    AND (
        (YEAR(c.filed_date) > @YearFrom OR (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
        AND
        (YEAR(c.filed_date) < @YearTo OR (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
    )
ORDER BY d.created_date DESC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.AddWithValue("@OrgCode", orgCode)
            cmd.Parameters.AddWithValue("@FullName", fullName)

            cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
            cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
            cmd.Parameters.AddWithValue("@MonthTo", monthTo)
            cmd.Parameters.AddWithValue("@YearTo", yearTo)

            Dim da As New MySqlDataAdapter(cmd)
            conn.Open()
            da.Fill(dt)
        End Using

        Return dt
    End Function


    Private Sub ComboBoxes_DrawItem(sender As Object, e As DrawItemEventArgs) _
    Handles cmbMonth1.DrawItem, cmbMonth2.DrawItem, cmbYear1.DrawItem, cmbYear2.DrawItem, cmbBranch.DrawItem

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

    Private Sub btnDispositionCount2_Click(sender As Object, e As EventArgs) Handles btnDispositionCount2.Click
        ClearGrid(DataGridView1)

        ' --- Validate that all date fields have values ---
        If String.IsNullOrWhiteSpace(ComboBox3.Text) OrElse
       String.IsNullOrWhiteSpace(ComboBox7.Text) OrElse
       String.IsNullOrWhiteSpace(ComboBox9.Text) OrElse
       String.IsNullOrWhiteSpace(ComboBox11.Text) Then

            MessageBox.Show("Please select both FROM and TO month/year before executing.",
                        "Missing Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Safely parse month/year values ---
        Dim monthFrom As Integer, yearFrom As Integer, monthTo As Integer, yearTo As Integer

        If Not Integer.TryParse(ComboBox3.Text, monthFrom) OrElse
       Not Integer.TryParse(ComboBox7.Text, yearFrom) OrElse
       Not Integer.TryParse(ComboBox9.Text, monthTo) OrElse
       Not Integer.TryParse(ComboBox11.Text, yearTo) Then

            MessageBox.Show("Invalid month or year value. Please check your selections.",
                        "Invalid Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Validate date range ---
        If (yearTo < yearFrom) OrElse (yearTo = yearFrom AndAlso monthTo < monthFrom) Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim sql As String =
        "SELECT
            d.docket_type_code AS `Docket Type`,
            d.org_code        AS `RAB`,
            COUNT(DISTINCT CASE WHEN dd.date_disposed IS NOT NULL THEN d.docket_id END) AS Updated,
            COUNT(DISTINCT d.docket_id) AS `Total cases`,
            CASE 
                WHEN COUNT(DISTINCT d.docket_id) = 0 THEN 0
                ELSE ROUND(
                    (COUNT(DISTINCT CASE WHEN dd.date_disposed IS NOT NULL THEN d.docket_id END) * 100.0)
                    / COUNT(DISTINCT d.docket_id)
                , 2)
            END AS Percentage
        FROM cases c
        JOIN dockets d 
            ON d.docket_id = c.docket_id
        LEFT JOIN (
            SELECT bb.*
            FROM docket_disposition AS bb
            INNER JOIN (
                SELECT docket_id, MIN(disposition_id) AS MaxDate
                FROM docket_disposition
                GROUP BY docket_id
            ) xm 
                ON bb.docket_id = xm.docket_id 
               AND bb.disposition_id = xm.MaxDate
        ) AS dd 
            ON dd.docket_id = d.docket_id
        LEFT JOIN param_disposition_types pdt 
            ON pdt.disposition_type_id = dd.disposition_type_id
        WHERE
            c.process_by IS NOT NULL
            AND c.case_type_code = 'CASE'
            AND (
                (YEAR(c.filed_date) > @YearFrom OR (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
                AND
                (YEAR(c.filed_date) < @YearTo OR (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
            )
        GROUP BY
            d.org_code, d.docket_type_code
        ORDER BY
            d.org_code ASC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
                cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
                cmd.Parameters.AddWithValue("@MonthTo", monthTo)
                cmd.Parameters.AddWithValue("@YearTo", yearTo)

                Dim da As New MySqlDataAdapter(cmd)
                Dim dt As New DataTable()

                conn.Open()
                da.Fill(dt)

                DataGridView1.DataSource = dt

                ' Attach click handler once
                DataGridView1.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells

                ' Format Percentage column
                If DataGridView1.Columns.Contains("Percentage") Then
                    DataGridView1.Columns("Percentage").HeaderText = "Percentage(%)"
                    DataGridView1.Columns("Percentage").DefaultCellStyle.Format = "N2"
                End If
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading disposition count: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try

    End Sub

    Private Sub DataGridView1_TotalCases_CellClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        Dim col = DataGridView1.Columns(e.ColumnIndex)
        If col Is Nothing OrElse col.HeaderText <> "Updated" Then Exit Sub

        ' If updated = 0, do nothing
        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(DataGridView1.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        ' Read row filters
        Dim rab As String = Convert.ToString(DataGridView1.Rows(e.RowIndex).Cells("RAB").Value).Trim()
        Dim docketType As String = Convert.ToString(DataGridView1.Rows(e.RowIndex).Cells("Docket Type").Value).Trim()

        ' Read the date range again from your comboboxes
        Dim monthFrom As Integer, yearFrom As Integer, monthTo As Integer, yearTo As Integer
        If Not Integer.TryParse(ComboBox3.Text, monthFrom) OrElse
       Not Integer.TryParse(ComboBox7.Text, yearFrom) OrElse
       Not Integer.TryParse(ComboBox9.Text, monthTo) OrElse
       Not Integer.TryParse(ComboBox11.Text, yearTo) Then
            MessageBox.Show("Invalid month/year filters.", "Invalid Filters",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dt As DataTable = GetUpdatedDocketDetails(rab, docketType, monthFrom, yearFrom, monthTo, yearTo)

        ShowDataGridPopup(dt, $"Updated Details | {rab} | {docketType}")
    End Sub

    Private Function GetUpdatedDocketDetails(rab As String,
                                        docketType As String,
                                        monthFrom As Integer, yearFrom As Integer,
                                        monthTo As Integer, yearTo As Integer) As DataTable

        Dim sql As String =
"SELECT DISTINCT
    d.docket_number AS `Docket Number`,
    DATE_FORMAT(d.created_date, '%Y-%m-%d %H:%i:%s') AS `Created Date`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Status`
FROM cases c
JOIN dockets d
    ON d.docket_id = c.docket_id
LEFT JOIN (
    SELECT bb.*
    FROM docket_disposition AS bb
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MaxDate
        FROM docket_disposition
        GROUP BY docket_id
    ) xm
        ON bb.docket_id = xm.docket_id
       AND bb.disposition_id = xm.MaxDate
) AS dd
    ON dd.docket_id = d.docket_id
LEFT JOIN param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id
WHERE
    c.process_by IS NOT NULL
    AND c.case_type_code = 'CASE'
    AND d.org_code = @RAB
    AND d.docket_type_code = @DocketType
    AND dd.date_disposed IS NOT NULL
    AND (
        (YEAR(c.filed_date) > @YearFrom OR (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
        AND
        (YEAR(c.filed_date) < @YearTo OR (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
    )
ORDER BY d.created_date DESC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.AddWithValue("@RAB", rab)
            cmd.Parameters.AddWithValue("@DocketType", docketType)
            cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
            cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
            cmd.Parameters.AddWithValue("@MonthTo", monthTo)
            cmd.Parameters.AddWithValue("@YearTo", yearTo)

            Dim da As New MySqlDataAdapter(cmd)
            conn.Open()
            da.Fill(dt)
        End Using

        Return dt
    End Function

    Private Sub DataGridView1_Updated_CellClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        Dim clickedHeader As String = DataGridView1.Columns(e.ColumnIndex).HeaderText

        If clickedHeader <> "Updated" AndAlso clickedHeader <> "Total cases" Then Exit Sub

        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(DataGridView1.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        Dim rab As String = Convert.ToString(DataGridView1.Rows(e.RowIndex).Cells("RAB").Value).Trim()
        Dim docketType As String = Convert.ToString(DataGridView1.Rows(e.RowIndex).Cells("Docket Type").Value).Trim()

        Dim monthFrom As Integer, yearFrom As Integer, monthTo As Integer, yearTo As Integer
        If Not Integer.TryParse(ComboBox3.Text, monthFrom) OrElse
       Not Integer.TryParse(ComboBox7.Text, yearFrom) OrElse
       Not Integer.TryParse(ComboBox9.Text, monthTo) OrElse
       Not Integer.TryParse(ComboBox11.Text, yearTo) Then

            MessageBox.Show("Invalid month/year filters.", "Invalid Filters",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dt As DataTable

        If clickedHeader = "Updated" Then
            dt = GetUpdatedDocketDetails(rab, docketType, monthFrom, yearFrom, monthTo, yearTo)
            ShowDataGridPopup(dt, $"Updated Details | {rab} | {docketType}")
        Else
            dt = GetTotalCaseDetails(rab, docketType, monthFrom, yearFrom, monthTo, yearTo)
            ShowDataGridPopup(dt, $"Total Case Details | {rab} | {docketType}")
        End If
    End Sub

    Private Function GetTotalCaseDetails(rab As String,
                                    docketType As String,
                                    monthFrom As Integer, yearFrom As Integer,
                                    monthTo As Integer, yearTo As Integer) As DataTable

        Dim sql As String =
"SELECT DISTINCT
    d.docket_number AS `Docket Number`,
    DATE_FORMAT(d.created_date, '%Y-%m-%d %H:%i:%s') AS `Created Date`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Status`
FROM cases c
JOIN dockets d
    ON d.docket_id = c.docket_id
LEFT JOIN (
    SELECT bb.*
    FROM docket_disposition AS bb
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MaxDate
        FROM docket_disposition
        GROUP BY docket_id
    ) xm
        ON bb.docket_id = xm.docket_id
       AND bb.disposition_id = xm.MaxDate
) AS dd
    ON dd.docket_id = d.docket_id
LEFT JOIN param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id
WHERE
    c.process_by IS NOT NULL
    AND c.case_type_code = 'CASE'
    AND d.org_code = @RAB
    AND d.docket_type_code = @DocketType
    AND (
        (YEAR(c.filed_date) > @YearFrom OR (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
        AND
        (YEAR(c.filed_date) < @YearTo OR (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
    )
ORDER BY d.created_date DESC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.AddWithValue("@RAB", rab)
            cmd.Parameters.AddWithValue("@DocketType", docketType)
            cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
            cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
            cmd.Parameters.AddWithValue("@MonthTo", monthTo)
            cmd.Parameters.AddWithValue("@YearTo", yearTo)

            Dim da As New MySqlDataAdapter(cmd)
            conn.Open()
            da.Fill(dt)
        End Using

        Return dt
    End Function



    Private Sub btnSeaCase_Click(sender As Object, e As EventArgs) Handles btnSeaCase.Click
        ClearGrid(dvgSBLB)
        ' --- Validate that all date fields have values ---
        If String.IsNullOrWhiteSpace(cmbMonth3.Text) OrElse
       String.IsNullOrWhiteSpace(cmbMonth4.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYear3.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYear4.Text) Then

            MessageBox.Show("Please select both FROM and TO month/year before executing.",
                        "Missing Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Safely parse month/year values ---
        Dim monthFrom As Integer
        Dim yearFrom As Integer
        Dim monthTo As Integer
        Dim yearTo As Integer

        If Not Integer.TryParse(cmbMonth3.Text, monthFrom) OrElse
       Not Integer.TryParse(cmbMonth4.Text, monthTo) OrElse
       Not Integer.TryParse(cmbYear3.Text, yearFrom) OrElse
       Not Integer.TryParse(cmbYear4.Text, yearTo) Then

            MessageBox.Show("Invalid month or year value. Please check your selections.",
                        "Invalid Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Read and validate month/year range (FROM: 3, TO: 4) ---
        If (yearTo < yearFrom) OrElse (yearTo = yearFrom AndAlso monthTo < monthFrom) Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim sql As String =
"SELECT 
    DISTINCT 
    d.docket_number AS `Docket number`,
    c.case_title AS `Case title`,
    c.case_type_code AS `Case type`, 
    CONCAT(p.first_name, 
           IF(p.middle_name IS NULL OR p.middle_name = '', '', CONCAT(' ', p.middle_name)), 
           ' ', p.last_name) AS `Complainant`,
    IF(p2.company_name IS NULL OR p2.company_name = '', 
       CONCAT(p2.last_name, ', ', p2.first_name), 
       p2.company_name) AS `Respondent`,
    d.org_code AS `Rab`,
    pe.deploy_nature_code AS `Deploy nature code`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Date Filed`,
    DATE_FORMAT(c.filed_date, '%Y') AS `Year Filed`,
    DATE_FORMAT(c.filed_date, '%m') AS `Month Filed`,
    DATE_FORMAT(c.filed_date, '%d') AS `Day Filed`,
    CONCAT(u.lname, ', ', u.fname) AS `Labor Arbiter`,
    cac.actioni AS `Nature of case`,
    COUNT(DISTINCT p.party_id) AS `No of workers involved`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`,
    IFNULL(dd.date_disposed, 'Pending') AS `Date disposed`,
    p.position AS `Position`,
    dd.amount_awarded AS `Amount awarded`
FROM cases c
JOIN dockets d 
    ON d.docket_id = c.docket_id
JOIN case_parties cp 
    ON cp.case_id = c.case_id AND cp.case_party_type LIKE 'P%'
JOIN ects_core.users u 
    ON u.user_id = c.process_by
JOIN parties p 
    ON p.party_id = cp.party_id
LEFT JOIN party_employments pe 
    ON pe.party_id = p.party_id
INNER JOIN case_parties cp2 
    ON cp2.case_id = c.case_id AND cp2.case_party_type LIKE 'C%'
INNER JOIN parties p2 
    ON p2.party_id = cp2.party_id
LEFT JOIN (
    SELECT bb.* 
    FROM docket_disposition AS bb 
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MaxDate 
        FROM docket_disposition 
        GROUP BY docket_id
    ) xm ON bb.docket_id = xm.docket_id 
       AND bb.disposition_id = xm.MaxDate
) AS dd ON dd.docket_id = d.docket_id
LEFT JOIN param_disposition_types pdt 
    ON pdt.disposition_type_id = dd.disposition_type_id
LEFT JOIN (
    SELECT 
        aaa.case_id,
        GROUP_CONCAT(
            DISTINCT IF(bbb.others_flag = 'Y',
                        CONCAT(bbb.action_cause_short_name, ' - ', aaa.action_cause_others),
                        bbb.action_cause_short_name)
            SEPARATOR '|'
        ) AS actioni
    FROM case_action_causes aaa
    LEFT JOIN param_action_causes bbb 
        ON bbb.action_cause_id = aaa.action_cause_id
    GROUP BY aaa.case_id
) AS cac ON c.case_id = cac.case_id
WHERE
    c.case_type_code = 'CASE'
    AND pe.deploy_nature_code = 'SB'
    AND c.employment_type_flag = 'OFW'
    AND (
        (YEAR(c.filed_date) > @YearFrom OR
         (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
        AND
        (YEAR(c.filed_date) < @YearTo OR
         (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
    )
    AND cac.actioni IS NOT NULL
    AND TRIM(cac.actioni) <> ''
    AND cac.actioni LIKE '%disability_benefits%'
GROUP BY d.docket_id
ORDER BY d.docket_id ASC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
                cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
                cmd.Parameters.AddWithValue("@MonthTo", monthTo)
                cmd.Parameters.AddWithValue("@YearTo", yearTo)

                Dim da As New MySqlDataAdapter(cmd)
                Dim dt As New DataTable()

                conn.Open()
                da.Fill(dt)

                dvgSBLB.DataSource = dt

                ' Optional UI tweaks
                dvgSBLB.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgSBLB.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading land cases: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub


    Private Sub btnLandCase_Click(sender As Object, e As EventArgs) Handles btnLandCase.Click
        ClearGrid(dvgSBLB)
        ' --- Validate that all date fields have values ---
        If String.IsNullOrWhiteSpace(cmbMonth3.Text) OrElse
       String.IsNullOrWhiteSpace(cmbMonth4.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYear3.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYear4.Text) Then

            MessageBox.Show("Please select both FROM and TO month/year before executing.",
                        "Missing Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Safely parse month/year values ---
        Dim monthFrom As Integer
        Dim yearFrom As Integer
        Dim monthTo As Integer
        Dim yearTo As Integer

        If Not Integer.TryParse(cmbMonth3.Text, monthFrom) OrElse
       Not Integer.TryParse(cmbMonth4.Text, monthTo) OrElse
       Not Integer.TryParse(cmbYear3.Text, yearFrom) OrElse
       Not Integer.TryParse(cmbYear4.Text, yearTo) Then

            MessageBox.Show("Invalid month or year value. Please check your selections.",
                        "Invalid Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Validate month/year range (FROM: 3, TO: 4) ---
        If (yearTo < yearFrom) OrElse (yearTo = yearFrom AndAlso monthTo < monthFrom) Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim sql As String =
"SELECT 
    DISTINCT 
    d.docket_number AS `Docket number`,
    c.case_title AS `Case title`,
    c.case_type_code AS `Case type`, 
    CONCAT(p.first_name, 
           IF(p.middle_name IS NULL OR p.middle_name = '', '', CONCAT(' ', p.middle_name)), 
           ' ', p.last_name) AS `Complainant`,
    IF(p2.company_name IS NULL OR p2.company_name = '', 
       CONCAT(p2.last_name, ', ', p2.first_name), 
       p2.company_name) AS `Respondent`,
    d.org_code AS `Rab`,
    pe.deploy_nature_code AS `Deploy nature code`,
    DATE_FORMAT(c.filed_date, '%Y-%m-%d %H:%i:%s') AS `Date Filed`,
    DATE_FORMAT(c.filed_date, '%Y') AS `Year Filed`,
    DATE_FORMAT(c.filed_date, '%m') AS `Month Filed`,
    DATE_FORMAT(c.filed_date, '%d') AS `Day Filed`,
    CONCAT(u.lname, ', ', u.fname) AS `Labor Arbiter`,
    cac.actioni AS `Nature of case`,
    COUNT(DISTINCT p.party_id) AS `No of workers involved`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`,
    IFNULL(dd.date_disposed, 'Pending') AS `Date disposed`,
    p.position AS `Position`,
    dd.amount_awarded AS `Amount awarded`
FROM cases c
JOIN dockets d 
    ON d.docket_id = c.docket_id
JOIN case_parties cp 
    ON cp.case_id = c.case_id AND cp.case_party_type LIKE 'P%'
JOIN ects_core.users u 
    ON u.user_id = c.process_by
JOIN parties p 
    ON p.party_id = cp.party_id
LEFT JOIN party_employments pe 
    ON pe.party_id = p.party_id
INNER JOIN case_parties cp2 
    ON cp2.case_id = c.case_id AND cp2.case_party_type LIKE 'C%'
INNER JOIN parties p2 
    ON p2.party_id = cp2.party_id
LEFT JOIN (
    SELECT bb.* 
    FROM docket_disposition AS bb 
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MaxDate 
        FROM docket_disposition 
        GROUP BY docket_id
    ) xm ON bb.docket_id = xm.docket_id 
       AND bb.disposition_id = xm.MaxDate
) AS dd ON dd.docket_id = d.docket_id
LEFT JOIN param_disposition_types pdt 
    ON pdt.disposition_type_id = dd.disposition_type_id
LEFT JOIN (
    SELECT 
        aaa.case_id,
        GROUP_CONCAT(
            DISTINCT IF(bbb.others_flag = 'Y',
                        CONCAT(bbb.action_cause_short_name, ' - ', aaa.action_cause_others),
                        bbb.action_cause_short_name)
            SEPARATOR '|'
        ) AS actioni
    FROM case_action_causes aaa
    LEFT JOIN param_action_causes bbb 
        ON bbb.action_cause_id = aaa.action_cause_id
    GROUP BY aaa.case_id
) AS cac ON c.case_id = cac.case_id
WHERE
    c.case_type_code = 'CASE'
    AND pe.deploy_nature_code = 'LB'
    AND c.employment_type_flag = 'OFW'
    AND (
        (YEAR(c.filed_date) > @YearFrom OR
         (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
        AND
        (YEAR(c.filed_date) < @YearTo OR
         (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
    )
    AND cac.actioni IS NOT NULL
    AND TRIM(cac.actioni) <> ''
    AND cac.actioni LIKE '%disability_benefits%'
GROUP BY d.docket_id
ORDER BY d.docket_id ASC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
                cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
                cmd.Parameters.AddWithValue("@MonthTo", monthTo)
                cmd.Parameters.AddWithValue("@YearTo", yearTo)

                Dim da As New MySqlDataAdapter(cmd)
                Dim dt As New DataTable()

                conn.Open()
                da.Fill(dt)

                dvgSBLB.DataSource = dt

                ' Optional UI tweaks
                dvgSBLB.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgSBLB.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading land cases: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub


    Private Sub btnSeaCount_Click(sender As Object, e As EventArgs) Handles btnSeaLandCount.Click
        ClearGrid(dvgSBLB)
        ' --- Validate that all date fields have values ---
        If String.IsNullOrWhiteSpace(cmbMonth3.Text) OrElse
       String.IsNullOrWhiteSpace(cmbMonth4.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYear3.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYear4.Text) Then

            MessageBox.Show("Please select both FROM and TO month/year before executing.",
                        "Missing Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Safely parse month/year values ---
        Dim monthFrom As Integer
        Dim yearFrom As Integer
        Dim monthTo As Integer
        Dim yearTo As Integer

        If Not Integer.TryParse(cmbMonth3.Text, monthFrom) OrElse
       Not Integer.TryParse(cmbMonth4.Text, monthTo) OrElse
       Not Integer.TryParse(cmbYear3.Text, yearFrom) OrElse
       Not Integer.TryParse(cmbYear4.Text, yearTo) Then

            MessageBox.Show("Invalid month or year value. Please check your selections.",
                        "Invalid Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Read and validate month/year range (FROM: 3, TO: 4) ---
        If (yearTo < yearFrom) OrElse (yearTo = yearFrom AndAlso monthTo < monthFrom) Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim sql As String =
"SELECT
    d.org_code AS `RAB`,
    pe.deploy_nature_code AS `Deploy nature code`,
    COUNT(DISTINCT d.docket_id) AS `No of cases`
FROM cases c
JOIN dockets d 
    ON d.docket_id = c.docket_id
JOIN case_parties cp 
    ON cp.case_id = c.case_id AND cp.case_party_type LIKE 'P%'
JOIN parties p 
    ON p.party_id = cp.party_id
LEFT JOIN party_employments pe 
    ON pe.party_id = p.party_id
JOIN ects_core.users u 
    ON u.user_id = c.process_by
JOIN case_parties cp2 
    ON cp2.case_id = c.case_id AND cp2.case_party_type LIKE 'C%'
JOIN parties p2 
    ON p2.party_id = cp2.party_id

LEFT JOIN (
    SELECT bb.* 
    FROM docket_disposition AS bb 
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MaxDate 
        FROM docket_disposition 
        GROUP BY docket_id
    ) xm ON bb.docket_id = xm.docket_id 
       AND bb.disposition_id = xm.MaxDate
) AS dd ON dd.docket_id = d.docket_id

LEFT JOIN param_disposition_types pdt 
    ON pdt.disposition_type_id = dd.disposition_type_id

LEFT JOIN (
    SELECT 
        aaa.case_id,
        GROUP_CONCAT(
            DISTINCT IF(bbb.others_flag = 'Y',
                        CONCAT(bbb.action_cause_short_name, ' - ', aaa.action_cause_others),
                        bbb.action_cause_short_name)
            SEPARATOR '|'
        ) AS actioni
    FROM case_action_causes aaa
    LEFT JOIN param_action_causes bbb 
        ON bbb.action_cause_id = aaa.action_cause_id
    GROUP BY aaa.case_id
) AS cac ON c.case_id = cac.case_id

WHERE
    c.case_type_code = 'CASE'
    AND c.employment_type_flag = 'OFW'
    AND pe.deploy_nature_code IN ('SB','LB')
    AND (
        (YEAR(c.filed_date) > @YearFrom OR
         (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
        AND
        (YEAR(c.filed_date) < @YearTo OR
         (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
    )
    AND cac.actioni IS NOT NULL
    AND TRIM(cac.actioni) <> ''
    AND cac.actioni LIKE '%disability_benefits%'

GROUP BY
    d.org_code,
    pe.deploy_nature_code
ORDER BY
    pe.deploy_nature_code ASC,
    d.org_code ASC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
                cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
                cmd.Parameters.AddWithValue("@MonthTo", monthTo)
                cmd.Parameters.AddWithValue("@YearTo", yearTo)

                Dim da As New MySqlDataAdapter(cmd)
                Dim dt As New DataTable()

                conn.Open()
                da.Fill(dt)

                dvgSBLB.DataSource = dt

                dvgSBLB.Tag = "COUNT"

                RemoveHandler dvgSBLB.CellClick, AddressOf dvgSBLB_CellClick_Main
                AddHandler dvgSBLB.CellClick, AddressOf dvgSBLB_CellClick_Main

                ' Optional: auto-size for one small row
                dvgSBLB.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading sea-based count: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function GetSeaLandCountCaseDetails(orgCode As String,
                                           deployCode As String,
                                           monthFrom As Integer, yearFrom As Integer,
                                           monthTo As Integer, yearTo As Integer) As DataTable

        Dim sql As String =
"SELECT DISTINCT
    d.docket_number AS `Docket Number`,
    c.case_title AS `Case title`,
    DATE_FORMAT(d.created_date, '%Y-%m-%d %H:%i:%s') AS `Created date`,
    CONCAT(u.lname, ', ', u.fname) AS `Labor Arbiter`,
    d.org_code AS `RAB`
FROM cases c
JOIN dockets d 
    ON d.docket_id = c.docket_id
JOIN ects_core.users u 
    ON u.user_id = c.process_by
JOIN case_parties cp 
    ON cp.case_id = c.case_id AND cp.case_party_type LIKE 'P%'
JOIN parties p 
    ON p.party_id = cp.party_id
LEFT JOIN party_employments pe 
    ON pe.party_id = p.party_id
JOIN case_parties cp2 
    ON cp2.case_id = c.case_id AND cp2.case_party_type LIKE 'C%'
JOIN parties p2 
    ON p2.party_id = cp2.party_id

LEFT JOIN (
    SELECT bb.* 
    FROM docket_disposition AS bb 
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MaxDate 
        FROM docket_disposition 
        GROUP BY docket_id
    ) xm ON bb.docket_id = xm.docket_id 
       AND bb.disposition_id = xm.MaxDate
) AS dd ON dd.docket_id = d.docket_id

LEFT JOIN param_disposition_types pdt 
    ON pdt.disposition_type_id = dd.disposition_type_id

LEFT JOIN (
    SELECT 
        aaa.case_id,
        GROUP_CONCAT(
            DISTINCT IF(bbb.others_flag = 'Y',
                        CONCAT(bbb.action_cause_short_name, ' - ', aaa.action_cause_others),
                        bbb.action_cause_short_name)
            SEPARATOR '|'
        ) AS actioni
    FROM case_action_causes aaa
    LEFT JOIN param_action_causes bbb 
        ON bbb.action_cause_id = aaa.action_cause_id
    GROUP BY aaa.case_id
) AS cac ON c.case_id = cac.case_id

WHERE
    c.case_type_code = 'CASE'
    AND c.employment_type_flag = 'OFW'
    AND pe.deploy_nature_code = @DeployCode
    AND (@OrgCode = '' OR d.org_code = @OrgCode)
    AND (
        (YEAR(c.filed_date) > @YearFrom OR (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
        AND
        (YEAR(c.filed_date) < @YearTo OR (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
    )
    AND cac.actioni IS NOT NULL
    AND TRIM(cac.actioni) <> ''
    AND cac.actioni LIKE '%disability_benefits%'
ORDER BY d.docket_id;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.AddWithValue("@OrgCode", If(orgCode, "").Trim())
            cmd.Parameters.AddWithValue("@DeployCode", deployCode)
            cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
            cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
            cmd.Parameters.AddWithValue("@MonthTo", monthTo)
            cmd.Parameters.AddWithValue("@YearTo", yearTo)

            Dim da As New MySqlDataAdapter(cmd)
            conn.Open()
            da.Fill(dt)
        End Using

        Return dt
    End Function


    Private Sub btnSeaDisposition_Click(sender As Object, e As EventArgs) Handles btnSeaLandDisposition.Click
        ClearGrid(dvgSBLB)
        ' --- Validate that all date fields have values ---
        If String.IsNullOrWhiteSpace(cmbMonth3.Text) OrElse
       String.IsNullOrWhiteSpace(cmbMonth4.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYear3.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYear4.Text) Then

            MessageBox.Show("Please select both FROM and TO month/year before executing.",
                        "Missing Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Safely parse month/year values ---
        Dim monthFrom As Integer
        Dim yearFrom As Integer
        Dim monthTo As Integer
        Dim yearTo As Integer

        If Not Integer.TryParse(cmbMonth3.Text, monthFrom) OrElse
       Not Integer.TryParse(cmbMonth4.Text, monthTo) OrElse
       Not Integer.TryParse(cmbYear3.Text, yearFrom) OrElse
       Not Integer.TryParse(cmbYear4.Text, yearTo) Then

            MessageBox.Show("Invalid month or year value. Please check your selections.",
                        "Invalid Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Basic validation: TO must not be earlier than FROM ---
        If (yearTo < yearFrom) OrElse (yearTo = yearFrom AndAlso monthTo < monthFrom) Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If
        ' --- Optional org filter: blank = ALL ---
        Dim orgCode As String = If(ComboBox2.Text, "").Trim()

        Dim sql As String =
"SELECT   
    d.org_code AS `RAB`,
    DATE_FORMAT(c.filed_date, '%Y') AS `Year Filed`,
    pe.deploy_nature_code AS `Deploy nature code`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`,
    COUNT(DISTINCT d.docket_id) AS `No of cases`
FROM cases c
JOIN dockets d 
    ON d.docket_id = c.docket_id
JOIN case_parties cp 
    ON cp.case_id = c.case_id 
   AND cp.case_party_type LIKE 'P%'
JOIN ects_core.users u 
    ON u.user_id = c.process_by
JOIN parties p 
    ON p.party_id = cp.party_id
LEFT JOIN party_employments pe 
    ON pe.party_id = p.party_id
JOIN case_parties cp2 
    ON cp2.case_id = c.case_id 
   AND cp2.case_party_type LIKE 'C%'
JOIN parties p2 
    ON p2.party_id = cp2.party_id

LEFT JOIN (
    SELECT bb.* 
    FROM docket_disposition AS bb 
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MaxDate 
        FROM docket_disposition 
        GROUP BY docket_id
    ) xm 
      ON bb.docket_id = xm.docket_id 
     AND bb.disposition_id = xm.MaxDate
) AS dd 
  ON dd.docket_id = d.docket_id

LEFT JOIN param_disposition_types pdt 
  ON pdt.disposition_type_id = dd.disposition_type_id

LEFT JOIN (
    SELECT 
        aaa.case_id,
        GROUP_CONCAT(
            DISTINCT IF(
                bbb.others_flag = 'Y',
                CONCAT(bbb.action_cause_short_name, ' - ', aaa.action_cause_others),
                bbb.action_cause_short_name
            )
            SEPARATOR '|'
        ) AS actioni
    FROM case_action_causes aaa
    LEFT JOIN param_action_causes bbb 
      ON bbb.action_cause_id = aaa.action_cause_id
    GROUP BY aaa.case_id
) AS cac 
  ON c.case_id = cac.case_id

WHERE
    c.case_type_code = 'CASE'
    AND c.employment_type_flag = 'OFW'
    AND pe.deploy_nature_code IN ('SB','LB')
    AND (
        (YEAR(c.filed_date) > @YearFrom OR
         (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
        AND
        (YEAR(c.filed_date) < @YearTo OR
         (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
    )
    AND (@OrgCode = '' OR d.org_code = @OrgCode)
    AND cac.actioni IS NOT NULL
    AND TRIM(cac.actioni) <> ''
    AND cac.actioni LIKE '%disability_benefits%'

GROUP BY 
    d.org_code,
    DATE_FORMAT(c.filed_date, '%Y'),
    pe.deploy_nature_code,
    `Disposition type`

ORDER BY 
    d.org_code,
    `Year Filed`,
    `Deploy nature code`,
    `Disposition type`;"

        Using conn As New MySqlConnection(ms_connection2),
      cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
            cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
            cmd.Parameters.AddWithValue("@MonthTo", monthTo)
            cmd.Parameters.AddWithValue("@YearTo", yearTo)
            cmd.Parameters.AddWithValue("@OrgCode", orgCode) ' ✅ filter from ComboBox2 (blank = all)

            Dim da As New MySqlDataAdapter(cmd)
            Dim dt As New DataTable()

            conn.Open()
            da.Fill(dt)

            dvgSBLB.DataSource = dt

            dvgSBLB.Tag = "DISPOSITION"
            RemoveHandler dvgSBLB.CellClick, AddressOf dvgSBLB_CellClick_Main
            AddHandler dvgSBLB.CellClick, AddressOf dvgSBLB_CellClick_Main

            dvgSBLB.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
        End Using
    End Sub

    Private Function GetCellValueByHeader(dgv As DataGridView, rowIndex As Integer, headerText As String) As Object
        Dim col = dgv.Columns.Cast(Of DataGridViewColumn)().
        FirstOrDefault(Function(c) String.Equals(c.HeaderText.Trim(),
                                                 headerText.Trim(),
                                                 StringComparison.OrdinalIgnoreCase))

        If col Is Nothing Then Return Nothing
        Return dgv.Rows(rowIndex).Cells(col.Index).Value
    End Function
    Private Function GetSeaLandDispositionCaseDetails(orgCode As String,
                                                 yearFiled As Integer,
                                                 deployCode As String,
                                                 dispositionType As String,
                                                 monthFrom As Integer, yearFrom As Integer,
                                                 monthTo As Integer, yearTo As Integer) As DataTable

        Dim sql As String =
"SELECT DISTINCT
    d.org_code AS `RAB`,
    d.docket_number AS `Docket Number`,
    c.case_title AS `Case title`,
    DATE_FORMAT(d.created_date, '%Y-%m-%d %H:%i:%s') AS `Created date`,
    CONCAT(u.lname, ', ', u.fname) AS `Labor Arbiter`
FROM cases c
JOIN dockets d 
    ON d.docket_id = c.docket_id
JOIN ects_core.users u 
    ON u.user_id = c.process_by
JOIN case_parties cp 
    ON cp.case_id = c.case_id AND cp.case_party_type LIKE 'P%'
JOIN parties p 
    ON p.party_id = cp.party_id
LEFT JOIN party_employments pe 
    ON pe.party_id = p.party_id
JOIN case_parties cp2 
    ON cp2.case_id = c.case_id AND cp2.case_party_type LIKE 'C%'
JOIN parties p2 
    ON p2.party_id = cp2.party_id

LEFT JOIN (
    SELECT bb.* 
    FROM docket_disposition AS bb 
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MaxDate 
        FROM docket_disposition 
        GROUP BY docket_id
    ) xm 
      ON bb.docket_id = xm.docket_id 
     AND bb.disposition_id = xm.MaxDate
) AS dd 
  ON dd.docket_id = d.docket_id

LEFT JOIN param_disposition_types pdt 
  ON pdt.disposition_type_id = dd.disposition_type_id

LEFT JOIN (
    SELECT 
        aaa.case_id,
        GROUP_CONCAT(
            DISTINCT IF(
                bbb.others_flag = 'Y',
                CONCAT(bbb.action_cause_short_name, ' - ', aaa.action_cause_others),
                bbb.action_cause_short_name
            )
            SEPARATOR '|'
        ) AS actioni
    FROM case_action_causes aaa
    LEFT JOIN param_action_causes bbb 
      ON bbb.action_cause_id = aaa.action_cause_id
    GROUP BY aaa.case_id
) AS cac 
  ON c.case_id = cac.case_id

WHERE
    c.case_type_code = 'CASE'
    AND c.employment_type_flag = 'OFW'
    AND pe.deploy_nature_code = @DeployCode
    AND YEAR(c.filed_date) = @YearFiled
    AND IFNULL(pdt.disposition_type, 'Pending') = @DispositionType
    AND (@OrgCode = '' OR d.org_code = @OrgCode)
    AND (
        (YEAR(c.filed_date) > @YearFrom OR (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
        AND
        (YEAR(c.filed_date) < @YearTo OR (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
    )
    AND cac.actioni IS NOT NULL
    AND TRIM(cac.actioni) <> ''
    AND cac.actioni LIKE '%disability_benefits%'
ORDER BY d.docket_id;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.AddWithValue("@DeployCode", deployCode)
            cmd.Parameters.AddWithValue("@YearFiled", yearFiled)
            cmd.Parameters.AddWithValue("@DispositionType", dispositionType)

            cmd.Parameters.AddWithValue("@OrgCode", If(orgCode, "").Trim()) ' ✅ blank = ALL

            cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
            cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
            cmd.Parameters.AddWithValue("@MonthTo", monthTo)
            cmd.Parameters.AddWithValue("@YearTo", yearTo)

            Dim da As New MySqlDataAdapter(cmd)
            conn.Open()
            da.Fill(dt)
        End Using

        Return dt
    End Function

    Private Sub dvgSBLB_CellClick_Main(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        ' Only when clicking "No of cases"
        Dim clickedCol = dvgSBLB.Columns(e.ColumnIndex)
        If clickedCol Is Nothing OrElse clickedCol.HeaderText.Trim() <> "No of cases" Then Exit Sub

        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(dvgSBLB.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        ' date range
        Dim monthFrom As Integer, yearFrom As Integer, monthTo As Integer, yearTo As Integer
        If Not Integer.TryParse(cmbMonth3.Text, monthFrom) OrElse
       Not Integer.TryParse(cmbYear3.Text, yearFrom) OrElse
       Not Integer.TryParse(cmbMonth4.Text, monthTo) OrElse
       Not Integer.TryParse(cmbYear4.Text, yearTo) Then

            MessageBox.Show("Invalid month/year filters.", "Invalid Filters",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim mode As String = Convert.ToString(dvgSBLB.Tag)

        If mode = "COUNT" Then
            ' COUNT view only has Deploy nature code + No of cases
            Dim deployObj = GetCellValueByHeader(dvgSBLB, e.RowIndex, "Deploy nature code")
            If deployObj Is Nothing Then
                MessageBox.Show("Missing column: Deploy nature code", "Missing Columns",
                            MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim deployCode As String = Convert.ToString(deployObj).Trim()
            If deployCode = "" Then Exit Sub

            Dim orgCode As String = ComboBox2.Text.Trim() ' blank = all
            Dim dt As DataTable = GetSeaLandCountCaseDetails(orgCode, deployCode, monthFrom, yearFrom, monthTo, yearTo)
            ShowDataGridPopup(dt, $"Case Details | {orgCode} | {deployCode}")

        ElseIf mode = "DISPOSITION" Then
            ' DISPOSITION view has Year Filed + Deploy nature code + Disposition type
            Dim yearObj = GetCellValueByHeader(dvgSBLB, e.RowIndex, "Year Filed")
            Dim deployObj = GetCellValueByHeader(dvgSBLB, e.RowIndex, "Deploy nature code")
            Dim dispObj = GetCellValueByHeader(dvgSBLB, e.RowIndex, "Disposition type")

            If yearObj Is Nothing OrElse deployObj Is Nothing OrElse dispObj Is Nothing Then
                MessageBox.Show("Missing columns required for disposition view (Year Filed / Deploy nature code / Disposition type).",
                            "Missing Columns", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim yearFiled As Integer = CInt(yearObj)
            Dim deployCode As String = Convert.ToString(deployObj).Trim()
            Dim dispositionType As String = Convert.ToString(dispObj).Trim()

            Dim orgCode As String = If(ComboBox2.Text, "").Trim()

            Dim dt As DataTable =
            GetSeaLandDispositionCaseDetails(orgCode, yearFiled, deployCode, dispositionType,
                                     monthFrom, yearFrom, monthTo, yearTo)
            ShowDataGridPopup(dt, $"Case Details | {deployCode} | {yearFiled} | {dispositionType}")
        End If
    End Sub
    Private Sub btnConstructionRawData_Click(sender As Object, e As EventArgs) Handles btnConstructionRawData.Click
        ClearGrid(dvgConstruction)

        ' --- Validate FROM/TO month/year ---
        If String.IsNullOrWhiteSpace(cmbMonth11.Text) OrElse
       String.IsNullOrWhiteSpace(cmbMonth12.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYear11.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYear12.Text) Then

            MessageBox.Show("Please select both FROM and TO month/year before executing.",
                        "Missing Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Parse month/year values ---
        Dim monthFrom As Integer
        Dim yearFrom As Integer
        Dim monthTo As Integer
        Dim yearTo As Integer

        If Not Integer.TryParse(cmbMonth11.Text, monthFrom) OrElse
       Not Integer.TryParse(cmbMonth12.Text, monthTo) OrElse
       Not Integer.TryParse(cmbYear11.Text, yearFrom) OrElse
       Not Integer.TryParse(cmbYear12.Text, yearTo) Then

            MessageBox.Show("Invalid month or year value. Please check your selections.",
                        "Invalid Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Validate range ---
        If (yearTo < yearFrom) OrElse (yearTo = yearFrom AndAlso monthTo < monthFrom) Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Optional filters ---
        Dim orgCode As String = GetSelectedOrgCode()

        Dim industryId As Integer = GetSelectedIndustryId()
        If cmbIndustryClass.SelectedValue IsNot Nothing Then
            Integer.TryParse(cmbIndustryClass.SelectedValue.ToString(), industryId)
        End If
        ' If no selection, industryId remains 0 = no filter

        Dim sql As String =
"SELECT 
    d.docket_number AS `Docket number`,
    c.case_title AS `Case title`,
    c.case_type_code AS `Case type`, 

    GROUP_CONCAT(
        DISTINCT CONCAT(
            p.first_name,
            IF(p.middle_name IS NULL OR p.middle_name = '', '', CONCAT(' ', p.middle_name)),
            ' ',
            p.last_name
        )
        ORDER BY p.last_name
        SEPARATOR ' | '
    ) AS `Complainant`,

    GROUP_CONCAT(
        DISTINCT IF(
            p.position IS NULL OR p.position = '',
            '',
            p.position
        )
        ORDER BY p.position
        SEPARATOR ' | '
    ) AS `Position`,

    IF(
        p2.company_name IS NULL OR p2.company_name = '',
        CONCAT(p2.last_name, ', ', p2.first_name),
        p2.company_name
    ) AS `Respondent`,

    d.org_code AS `RAB`,
    COUNT(DISTINCT p.party_id) AS `No of workers involved`,
    c.filed_date AS `Filed date`,
    CONCAT(u.lname, ', ', u.fname) AS `Labor Arbiter`,
    cacd.actioni AS `Nature of case`,
    pic.industry_classification_name AS `Industry Name`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`,
    IFNULL(dd.date_disposed, 'Pending') AS `Date disposed`,
    dd.amount_awarded AS `Amount awarded`

FROM cases c
JOIN dockets d ON d.docket_id = c.docket_id
JOIN case_parties cp ON cp.case_id = c.case_id AND cp.case_party_type LIKE 'P%'
JOIN parties p ON p.party_id = cp.party_id
JOIN ects_core.users u ON u.user_id = c.process_by
JOIN case_parties cp2 ON cp2.case_id = c.case_id AND cp2.case_party_type LIKE 'C%'
JOIN parties p2 ON p2.party_id = cp2.party_id
JOIN party_companies pc ON pc.party_id = p2.party_id
JOIN param_industry_classifications pic ON pic.industry_classification_id = pc.industry_classification_id

LEFT JOIN (
  SELECT 
      aaa.case_id,
      GROUP_CONCAT(
        DISTINCT IF(
            bbb.others_flag = 'Y',
            CONCAT(bbb.action_cause_short_name, ' - ', aaa.action_cause_others),
            bbb.action_cause_short_name
        )
        SEPARATOR '|'
      ) AS actioni,
      GROUP_CONCAT(DISTINCT aaa.action_cause_id) AS cause_ids
  FROM case_action_causes aaa
  LEFT JOIN param_action_causes bbb ON bbb.action_cause_id = aaa.action_cause_id
  GROUP BY aaa.case_id
) AS cacd ON cacd.case_id = c.case_id

LEFT JOIN (
  SELECT bb.* 
  FROM docket_disposition bb
  INNER JOIN (
    SELECT docket_id, MIN(disposition_id) AS MaxDate 
    FROM docket_disposition GROUP BY docket_id
  ) xm ON bb.docket_id = xm.docket_id AND bb.disposition_id = xm.MaxDate
) AS dd ON dd.docket_id = d.docket_id

LEFT JOIN param_disposition_types pdt ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    c.case_type_code = 'CASE'
    AND (
        (YEAR(c.filed_date) > @YearFrom OR
         (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
        AND
        (YEAR(c.filed_date) < @YearTo OR
         (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
    )
    AND (@OrgCode = '' OR d.org_code = @OrgCode)
    AND (@IndustryId = 0 OR pic.industry_classification_id = @IndustryId)
    AND cacd.actioni IS NOT NULL
    AND TRIM(cacd.actioni) <> ''

GROUP BY d.docket_id
ORDER BY d.docket_id ASC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
                cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
                cmd.Parameters.AddWithValue("@MonthTo", monthTo)
                cmd.Parameters.AddWithValue("@YearTo", yearTo)

                cmd.Parameters.AddWithValue("@OrgCode", orgCode)
                cmd.Parameters.AddWithValue("@IndustryId", industryId)

                Dim da As New MySqlDataAdapter(cmd)
                Dim dt As New DataTable()

                conn.Open()
                da.Fill(dt)

                dvgConstruction.DataSource = dt
                dvgConstruction.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgConstruction.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading construction raw data: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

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

    Private Sub btnConstructionCount_Click(sender As Object, e As EventArgs) Handles btnConstructionCount.Click
        ClearGrid(dvgConstruction)

        ' --- Validate month/year inputs ---
        If String.IsNullOrWhiteSpace(cmbMonth11.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYear11.Text) OrElse
       String.IsNullOrWhiteSpace(cmbMonth12.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYear12.Text) Then

            MessageBox.Show("Please select both FROM and TO month/year before executing.",
                        "Missing Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim monthFrom As Integer, yearFrom As Integer, monthTo As Integer, yearTo As Integer

        If Not Integer.TryParse(cmbMonth11.Text, monthFrom) OrElse
       Not Integer.TryParse(cmbYear11.Text, yearFrom) OrElse
       Not Integer.TryParse(cmbMonth12.Text, monthTo) OrElse
       Not Integer.TryParse(cmbYear12.Text, yearTo) Then

            MessageBox.Show("Invalid month or year value. Please check your selections.",
                        "Invalid Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Range validation ---
        If (yearTo < yearFrom) OrElse (yearTo = yearFrom AndAlso monthTo < monthFrom) Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Optional RAB filter: blank => ALL ---
        Dim orgCode As String = ""
        If cmbIndustryRAB IsNot Nothing Then
            Dim t As String = If(cmbIndustryRAB.Text, "").Trim()
            If Not String.IsNullOrWhiteSpace(t) Then orgCode = t
        End If

        Dim sql As String =
"SELECT
    pic.industry_classification_name AS `Industry Class`,
    COUNT(DISTINCT d.docket_id) AS `No of cases`
FROM cases c
JOIN dockets d 
    ON d.docket_id = c.docket_id
JOIN case_parties cp 
    ON cp.case_id = c.case_id 
   AND cp.case_party_type LIKE 'P%'
JOIN parties p 
    ON p.party_id = cp.party_id
JOIN ects_core.users u 
    ON u.user_id = c.process_by
JOIN case_parties cp2 
    ON cp2.case_id = c.case_id 
   AND cp2.case_party_type LIKE 'C%'
JOIN parties p2 
    ON p2.party_id = cp2.party_id
JOIN party_companies pc 
    ON pc.party_id = p2.party_id
JOIN param_industry_classifications pic 
    ON pic.industry_classification_id = pc.industry_classification_id

LEFT JOIN (
  SELECT 
      aaa.case_id,
      GROUP_CONCAT(
        DISTINCT IF(
            bbb.others_flag = 'Y',
            CONCAT(bbb.action_cause_short_name, ' - ', aaa.action_cause_others),
            bbb.action_cause_short_name
        )
        SEPARATOR '|'
      ) AS actioni
  FROM case_action_causes aaa
  LEFT JOIN param_action_causes bbb 
    ON bbb.action_cause_id = aaa.action_cause_id
  GROUP BY aaa.case_id
) AS cacd 
  ON cacd.case_id = c.case_id

LEFT JOIN (
  SELECT bb.* 
  FROM docket_disposition bb
  INNER JOIN (
    SELECT docket_id, MIN(disposition_id) AS MaxDate 
    FROM docket_disposition 
    GROUP BY docket_id
  ) xm 
    ON bb.docket_id = xm.docket_id 
   AND bb.disposition_id = xm.MaxDate
) AS dd 
  ON dd.docket_id = d.docket_id

LEFT JOIN param_disposition_types pdt 
  ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    c.case_type_code = 'CASE'
    AND (
        (YEAR(c.filed_date) > @YearFrom OR
         (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
        AND
        (YEAR(c.filed_date) < @YearTo OR
         (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
    )
    AND (@OrgCode = '' OR d.org_code = @OrgCode)
    AND cacd.actioni IS NOT NULL
    AND TRIM(cacd.actioni) <> ''

GROUP BY pic.industry_classification_name
ORDER BY `No of cases` DESC, pic.industry_classification_name ASC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
                cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
                cmd.Parameters.AddWithValue("@MonthTo", monthTo)
                cmd.Parameters.AddWithValue("@YearTo", yearTo)
                cmd.Parameters.AddWithValue("@OrgCode", orgCode)

                Dim da As New MySqlDataAdapter(cmd)
                Dim dt As New DataTable()

                conn.Open()
                da.Fill(dt)

                dvgConstruction.DataSource = dt
                dvgConstruction.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells

                RemoveHandler dvgConstruction.CellClick, AddressOf dvgConstruction_NoCases_CellClick
                AddHandler dvgConstruction.CellClick, AddressOf dvgConstruction_NoCases_CellClick
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading construction count: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub dvgConstruction_NoCases_CellClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        ' Trigger only when clicking "No of cases"
        If dvgConstruction.Columns(e.ColumnIndex).HeaderText <> "No of cases" Then Exit Sub

        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(dvgConstruction.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        Dim industry As String = Convert.ToString(dvgConstruction.Rows(e.RowIndex).Cells("Industry Class").Value).Trim()
        If industry = "" Then Exit Sub

        ' Re-read filters (same combos used in the button)
        Dim monthFrom As Integer, yearFrom As Integer, monthTo As Integer, yearTo As Integer
        If Not Integer.TryParse(cmbMonth11.Text, monthFrom) OrElse
       Not Integer.TryParse(cmbYear11.Text, yearFrom) OrElse
       Not Integer.TryParse(cmbMonth12.Text, monthTo) OrElse
       Not Integer.TryParse(cmbYear12.Text, yearTo) Then
            MessageBox.Show("Invalid month/year filters.", "Invalid Filters",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim orgCode As String = If(cmbIndustryRAB?.Text, "").Trim() ' blank = all

        Dim dtDetails As DataTable = GetConstructionCaseDetails(industry, orgCode, monthFrom, yearFrom, monthTo, yearTo)

        ShowDataGridPopup(dtDetails, $"Construction Cases | {industry}" & If(orgCode = "", "", $" | {orgCode}"))
    End Sub

    Private Function GetConstructionCaseDetails(industryName As String,
                                           orgCode As String,
                                           monthFrom As Integer, yearFrom As Integer,
                                           monthTo As Integer, yearTo As Integer) As DataTable

        Dim sql As String =
"SELECT DISTINCT
    d.docket_number AS `Docket Number`,
    CONCAT(u.lname, ', ', u.fname) AS `Labor Arbiter`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Status`
FROM cases c
JOIN dockets d 
    ON d.docket_id = c.docket_id

JOIN ects_core.users u
    ON u.user_id = c.process_by

-- respondents for industry
JOIN case_parties cp2 
    ON cp2.case_id = c.case_id 
   AND cp2.case_party_type LIKE 'C%'
JOIN parties p2 
    ON p2.party_id = cp2.party_id
JOIN party_companies pc 
    ON pc.party_id = p2.party_id
JOIN param_industry_classifications pic 
    ON pic.industry_classification_id = pc.industry_classification_id

-- latest disposition per docket
LEFT JOIN (
  SELECT bb.* 
  FROM docket_disposition bb
  INNER JOIN (
    SELECT docket_id, MIN(disposition_id) AS MaxDate
    FROM docket_disposition
    GROUP BY docket_id
  ) xm
    ON bb.docket_id = xm.docket_id
   AND bb.disposition_id = xm.MaxDate
) dd
  ON dd.docket_id = d.docket_id

LEFT JOIN param_disposition_types pdt
  ON pdt.disposition_type_id = dd.disposition_type_id

-- nature of case (same logic as your count query)
LEFT JOIN (
  SELECT 
      aaa.case_id,
      GROUP_CONCAT(
        DISTINCT IF(
            bbb.others_flag = 'Y',
            CONCAT(bbb.action_cause_short_name, ' - ', aaa.action_cause_others),
            bbb.action_cause_short_name
        )
        SEPARATOR '|'
      ) AS actioni
  FROM case_action_causes aaa
  LEFT JOIN param_action_causes bbb 
    ON bbb.action_cause_id = aaa.action_cause_id
  GROUP BY aaa.case_id
) cacd
  ON cacd.case_id = c.case_id

WHERE
    c.case_type_code = 'CASE'
    AND pic.industry_classification_name = @IndustryName
    AND (@OrgCode = '' OR d.org_code = @OrgCode)
    AND (
        (YEAR(c.filed_date) > @YearFrom OR (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
        AND
        (YEAR(c.filed_date) < @YearTo OR (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
    )
    AND cacd.actioni IS NOT NULL
    AND TRIM(cacd.actioni) <> ''
ORDER BY d.docket_number;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.AddWithValue("@IndustryName", industryName)
            cmd.Parameters.AddWithValue("@OrgCode", orgCode)

            cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
            cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
            cmd.Parameters.AddWithValue("@MonthTo", monthTo)
            cmd.Parameters.AddWithValue("@YearTo", yearTo)

            Dim da As New MySqlDataAdapter(cmd)
            conn.Open()
            da.Fill(dt)
        End Using

        Return dt
    End Function

    Private Sub btnConstructionDisposition_Click(sender As Object, e As EventArgs) Handles btnConstructionDisposition.Click
        ClearGrid(dvgConstruction)
        ' --- Validate that all date fields have values (FROM: 11, TO: 12) ---
        If String.IsNullOrWhiteSpace(cmbMonth11.Text) OrElse
       String.IsNullOrWhiteSpace(cmbMonth12.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYear11.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYear12.Text) Then

            MessageBox.Show("Please select both FROM and TO month/year before executing.",
                        "Missing Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Safely parse month/year values ---
        Dim monthFrom As Integer
        Dim yearFrom As Integer
        Dim monthTo As Integer
        Dim yearTo As Integer

        If Not Integer.TryParse(cmbMonth11.Text, monthFrom) OrElse
       Not Integer.TryParse(cmbMonth12.Text, monthTo) OrElse
       Not Integer.TryParse(cmbYear11.Text, yearFrom) OrElse
       Not Integer.TryParse(cmbYear12.Text, yearTo) Then

            MessageBox.Show("Invalid month or year value. Please check your selections.",
                        "Invalid Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Basic validation: TO must not be earlier than FROM ---
        If (yearTo < yearFrom) OrElse (yearTo = yearFrom AndAlso monthTo < monthFrom) Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim sql As String =
"SELECT 
    DATE_FORMAT(c.filed_date, '%Y') AS `Year`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`,
    COUNT(DISTINCT d.docket_id) AS `No of Disposition`
FROM cases c
JOIN dockets d 
    ON d.docket_id = c.docket_id
-- complainants
JOIN case_parties cp 
    ON cp.case_id = c.case_id 
   AND cp.case_party_type LIKE 'P%'
JOIN parties p 
    ON p.party_id = cp.party_id
JOIN ects_core.users u 
    ON u.user_id = c.process_by
-- respondents for industry
JOIN case_parties cp2 
    ON cp2.case_id = c.case_id 
   AND cp2.case_party_type LIKE 'C%'
JOIN parties p2 
    ON p2.party_id = cp2.party_id
JOIN party_companies pc 
    ON pc.party_id = p2.party_id
JOIN param_industry_classifications pic 
    ON pic.industry_classification_id = pc.industry_classification_id

-- nature of case
LEFT JOIN (
  SELECT 
      aaa.case_id,
      GROUP_CONCAT(
        DISTINCT IF(
            bbb.others_flag = 'Y',
            CONCAT(bbb.action_cause_short_name, ' - ', aaa.action_cause_others),
            bbb.action_cause_short_name
        )
        SEPARATOR '|'
      ) AS actioni
  FROM case_action_causes aaa
  LEFT JOIN param_action_causes bbb 
    ON bbb.action_cause_id = aaa.action_cause_id
  GROUP BY aaa.case_id
) AS cacd 
    ON cacd.case_id = c.case_id

-- disposition
LEFT JOIN (
  SELECT bb.* 
  FROM docket_disposition bb
  INNER JOIN (
    SELECT docket_id, MIN(disposition_id) AS MaxDate 
    FROM docket_disposition 
    GROUP BY docket_id
  ) xm ON bb.docket_id = xm.docket_id 
      AND bb.disposition_id = xm.MaxDate
) AS dd 
    ON dd.docket_id = d.docket_id

LEFT JOIN param_disposition_types pdt 
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    c.case_type_code = 'CASE'
    AND (
        (YEAR(c.filed_date) > @YearFrom OR
         (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
        AND
        (YEAR(c.filed_date) < @YearTo OR
         (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
    )
    AND cacd.actioni IS NOT NULL
    AND TRIM(cacd.actioni) <> ''
GROUP BY 
    DATE_FORMAT(c.filed_date, '%Y'),
    `Disposition type`
ORDER BY 
    `Year`,
    `Disposition type`;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
                cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
                cmd.Parameters.AddWithValue("@MonthTo", monthTo)
                cmd.Parameters.AddWithValue("@YearTo", yearTo)

                Dim da As New MySqlDataAdapter(cmd)
                Dim dt As New DataTable()

                conn.Open()
                da.Fill(dt)

                dvgConstruction.DataSource = dt

                RemoveHandler dvgConstruction.CellClick, AddressOf dvgConstruction_Disposition_CellClick
                AddHandler dvgConstruction.CellClick, AddressOf dvgConstruction_Disposition_CellClick

                ' Optional: auto-size columns for readability
                dvgConstruction.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading construction disposition data: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub dvgConstruction_Disposition_CellClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        ' Only react to the count column
        If dvgConstruction.Columns(e.ColumnIndex).HeaderText <> "No of Disposition" Then Exit Sub

        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(dvgConstruction.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        ' Row values
        Dim yr As Integer = CInt(dvgConstruction.Rows(e.RowIndex).Cells("Year").Value)
        Dim dispType As String = Convert.ToString(dvgConstruction.Rows(e.RowIndex).Cells("Disposition type").Value)

        ' Date filter from comboboxes (same as your button uses)
        Dim monthFrom As Integer = CInt(cmbMonth11.Text)
        Dim yearFrom As Integer = CInt(cmbYear11.Text)
        Dim monthTo As Integer = CInt(cmbMonth12.Text)
        Dim yearTo As Integer = CInt(cmbYear12.Text)

        ' Load detail rows
        Dim dtDetails As DataTable = GetConstructionDispositionDetails(yr, dispType, monthFrom, yearFrom, monthTo, yearTo)

        ' Show popup datagrid
        ShowDataGridPopup(dtDetails, $"Disposition Details | {yr} | {dispType}")
    End Sub

    Private Function GetConstructionDispositionDetails(yr As Integer,
                                                  dispType As String,
                                                  monthFrom As Integer, yearFrom As Integer,
                                                  monthTo As Integer, yearTo As Integer) As DataTable

        Dim sql As String =
"SELECT DISTINCT
    d.docket_number AS `Docket Number`,
    CONCAT(u.lname, ', ', u.fname) AS `Arbiter`,
    DATE_FORMAT(d.created_date, '%Y-%m-%d %H:%i:%s') AS `Created Date`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`
FROM cases c
JOIN dockets d 
    ON d.docket_id = c.docket_id

JOIN ects_core.users u 
    ON u.user_id = c.process_by

-- respondents for industry
JOIN case_parties cp2 
    ON cp2.case_id = c.case_id AND cp2.case_party_type LIKE 'C%'
JOIN parties p2 
    ON p2.party_id = cp2.party_id
JOIN party_companies pc 
    ON pc.party_id = p2.party_id
JOIN param_industry_classifications pic 
    ON pic.industry_classification_id = pc.industry_classification_id

-- nature of case
LEFT JOIN (
  SELECT 
      aaa.case_id,
      GROUP_CONCAT(
        DISTINCT IF(
            bbb.others_flag = 'Y',
            CONCAT(bbb.action_cause_short_name, ' - ', aaa.action_cause_others),
            bbb.action_cause_short_name
        )
        SEPARATOR '|'
      ) AS actioni
  FROM case_action_causes aaa
  LEFT JOIN param_action_causes bbb 
    ON bbb.action_cause_id = aaa.action_cause_id
  GROUP BY aaa.case_id
) AS cacd 
    ON cacd.case_id = c.case_id

-- latest disposition per docket
LEFT JOIN (
  SELECT bb.* 
  FROM docket_disposition bb
  INNER JOIN (
    SELECT docket_id, MIN(disposition_id) AS MaxDate 
    FROM docket_disposition 
    GROUP BY docket_id
  ) xm 
    ON bb.docket_id = xm.docket_id 
   AND bb.disposition_id = xm.MaxDate
) AS dd 
    ON dd.docket_id = d.docket_id

LEFT JOIN param_disposition_types pdt 
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    c.case_type_code = 'CASE'
    AND YEAR(c.filed_date) = @YearClicked
    AND IFNULL(pdt.disposition_type, 'Pending') = @DispType
    AND (
        (YEAR(c.filed_date) > @YearFrom OR (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
        AND
        (YEAR(c.filed_date) < @YearTo OR (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
    )
    AND cacd.actioni IS NOT NULL
    AND TRIM(cacd.actioni) <> ''
ORDER BY d.created_date DESC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.AddWithValue("@YearClicked", yr)
            cmd.Parameters.AddWithValue("@DispType", dispType)

            cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
            cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
            cmd.Parameters.AddWithValue("@MonthTo", monthTo)
            cmd.Parameters.AddWithValue("@YearTo", yearTo)

            Dim da As New MySqlDataAdapter(cmd)
            conn.Open()
            da.Fill(dt)
        End Using

        Return dt
    End Function


    Private Sub btnSPMRawData_Click(sender As Object, e As EventArgs) Handles btnSPMRawData.Click
        ClearGrid(dvgSPM)
        ' --- Validate that all date fields have values (FROM: 5, TO: 6) ---
        If String.IsNullOrWhiteSpace(cmbMonth5.Text) OrElse
       String.IsNullOrWhiteSpace(cmbMonth6.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYear5.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYear6.Text) Then

            MessageBox.Show("Please select both FROM and TO month/year before executing.",
                        "Missing Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Safely parse month/year values ---
        Dim monthFrom As Integer
        Dim yearFrom As Integer
        Dim monthTo As Integer
        Dim yearTo As Integer

        If Not Integer.TryParse(cmbMonth5.Text, monthFrom) OrElse
       Not Integer.TryParse(cmbMonth6.Text, monthTo) OrElse
       Not Integer.TryParse(cmbYear5.Text, yearFrom) OrElse
       Not Integer.TryParse(cmbYear6.Text, yearTo) Then

            MessageBox.Show("Invalid month or year value. Please check your selections.",
                        "Invalid Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Basic validation: TO must not be earlier than FROM ---
        If (yearTo < yearFrom) OrElse (yearTo = yearFrom AndAlso monthTo < monthFrom) Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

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
            (SELECT COUNT(party_id) 
             FROM case_parties 
             WHERE case_id = c.case_id 
               AND case_party_type LIKE 'P%') AS `Requesting Party count`,
            IFNULL(dd.date_disposed, 'Pending') AS `Date disposed`,
            IFNULL(pdt.disposition_type, 'Pending') AS `Disposition type`,
            IFNULL(dd.amount_awarded, 'NA') AS `Amount awarded`, -- JUDGEMENT AWARD
            UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IF(u.mname = '' OR u.mname IS NULL, '', u.mname))) AS `LA`,
            cac.actioni AS `Nature of case`,
            part.perioni AS `Company name`,
            IFNULL(partt.perioni, 'NA') AS `Industry class`,
            fnames.first_names,
            mnames.middle_names,
            lnames.last_names,
            poss.positions,
            pay.salary_payments,
            rate.salary_rates
        FROM cases c 
        JOIN dockets d 
            ON d.docket_id = c.docket_id
        JOIN ects_core.users u 
            ON u.user_id = c.process_by
        LEFT JOIN case_parties cp 
            ON cp.case_id = c.case_id
        LEFT JOIN party_employments pem 
            ON pem.party_id = cp.party_id
        LEFT JOIN (
            SELECT bb.* 
            FROM docket_disposition AS bb 
            INNER JOIN (
                SELECT docket_id, MIN(disposition_id) AS MaxDate 
                FROM docket_disposition 
                GROUP BY docket_id
            ) xm 
                ON bb.docket_id = xm.docket_id 
               AND bb.disposition_id = xm.MaxDate
        ) AS dd 
            ON dd.docket_id = d.docket_id
        LEFT JOIN param_disposition_types pdt 
            ON pdt.disposition_type_id = dd.disposition_type_id
        LEFT JOIN (
            SELECT 
                aaa.case_id, 
                GROUP_CONCAT(
                    DISTINCT IF(
                        bbb.others_flag = 'Y',
                        CONCAT(bbb.action_cause_name, ' - ', aaa.action_cause_others),
                        bbb.action_cause_name
                    )
                    SEPARATOR '|'
                ) AS actioni,
                aaa.action_cause_id 
            FROM case_action_causes AS aaa 
            LEFT JOIN param_action_causes AS bbb 
                ON aaa.action_cause_id = bbb.action_cause_id 
            GROUP BY aaa.case_id
        ) AS cac 
            ON c.case_id = cac.case_id 
        LEFT JOIN (
            SELECT  
                cpp.case_id, 
                ppp.party_id, 
                GROUP_CONCAT(ppp.company_name SEPARATOR ' | ') AS perioni 
            FROM parties AS ppp
            LEFT JOIN case_parties AS cpp 
                ON cpp.party_id = ppp.party_id 
            GROUP BY cpp.case_id
        ) AS part 
            ON part.case_id = c.case_id
        LEFT JOIN (
            SELECT  
                cpp.case_id, 
                pppc.party_id, 
                GROUP_CONCAT(pic.industry_classification_name SEPARATOR ' | ') AS perioni 
            FROM party_companies AS pppc
            LEFT JOIN case_parties AS cpp 
                ON cpp.party_id = pppc.party_id
            LEFT JOIN param_industry_classifications AS pic 
                ON pppc.industry_classification_id = pic.industry_classification_id 
            GROUP BY cpp.case_id
        ) AS partt 
            ON partt.case_id = c.case_id
        LEFT JOIN (
            SELECT 
                cpp.case_id,
                GROUP_CONCAT(DISTINCT ppp.first_name ORDER BY ppp.first_name SEPARATOR ' | ') AS first_names
            FROM case_parties AS cpp
            JOIN parties AS ppp
                ON ppp.party_id = cpp.party_id
            JOIN party_employments AS pe
                ON pe.party_id = ppp.party_id
            JOIN param_salary_payment_modes AS spm
                ON spm.salary_payment_mode_id = pe.salary_payment_id
            WHERE cpp.case_party_type LIKE 'P%'
              AND spm.salary_payment_mode_id = 5 
            GROUP BY cpp.case_id
        ) AS fnames 
            ON fnames.case_id = c.case_id
        LEFT JOIN (
            SELECT 
                cpp.case_id,
                GROUP_CONCAT(DISTINCT ppp.middle_name ORDER BY ppp.middle_name SEPARATOR ' | ') AS middle_names
            FROM case_parties AS cpp
            JOIN parties AS ppp
                ON ppp.party_id = cpp.party_id
            JOIN party_employments AS pe
                ON pe.party_id = ppp.party_id
            JOIN param_salary_payment_modes AS spm
                ON spm.salary_payment_mode_id = pe.salary_payment_id
            WHERE cpp.case_party_type LIKE 'P%'
              AND spm.salary_payment_mode_id = 5 
            GROUP BY cpp.case_id
        ) AS mnames 
            ON mnames.case_id = c.case_id
        LEFT JOIN (
            SELECT 
                cpp.case_id,
                GROUP_CONCAT(DISTINCT ppp.last_name ORDER BY ppp.last_name SEPARATOR ' | ') AS last_names
            FROM case_parties AS cpp
            JOIN parties AS ppp
                ON ppp.party_id = cpp.party_id
            JOIN party_employments AS pe
                ON pe.party_id = ppp.party_id
            JOIN param_salary_payment_modes AS spm
                ON spm.salary_payment_mode_id = pe.salary_payment_id
            WHERE cpp.case_party_type LIKE 'P%'
              AND spm.salary_payment_mode_id = 5 
            GROUP BY cpp.case_id
        ) AS lnames 
            ON lnames.case_id = c.case_id
        LEFT JOIN (
            SELECT 
                cpp.case_id,
                GROUP_CONCAT(DISTINCT ppp.position ORDER BY ppp.position SEPARATOR ' | ') AS positions
            FROM case_parties AS cpp
            JOIN parties AS ppp
                ON ppp.party_id = cpp.party_id
            JOIN party_employments AS pe
                ON pe.party_id = ppp.party_id
            JOIN param_salary_payment_modes AS spm
                ON spm.salary_payment_mode_id = pe.salary_payment_id
            WHERE cpp.case_party_type LIKE 'P%'
              AND spm.salary_payment_mode_id = 5 
            GROUP BY cpp.case_id
        ) AS poss 
            ON poss.case_id = c.case_id
        LEFT JOIN (
            SELECT 
                cpp.case_id,
                GROUP_CONCAT(DISTINCT spm.salary_payment ORDER BY spm.salary_payment SEPARATOR ' | ') AS salary_payments
            FROM case_parties AS cpp
            JOIN party_employments AS pe
                ON pe.party_id = cpp.party_id
            JOIN param_salary_payment_modes AS spm
                ON spm.salary_payment_mode_id = pe.salary_payment_id
            WHERE cpp.case_party_type LIKE 'P%'
              AND spm.salary_payment_mode_id = 5 
            GROUP BY cpp.case_id
        ) AS pay 
            ON pay.case_id = c.case_id
        LEFT JOIN (
            SELECT
                cpp.case_id,
                GROUP_CONCAT(
                    DISTINCT pe.salary_rate
                    ORDER BY pe.salary_rate
                    SEPARATOR ' | '
                ) AS salary_rates
            FROM case_parties AS cpp
            JOIN party_employments AS pe
                ON pe.party_id = cpp.party_id
            JOIN param_salary_payment_modes AS spm
                ON spm.salary_payment_mode_id = pe.salary_payment_id
            WHERE cpp.case_party_type LIKE 'P%'
              AND spm.salary_payment_mode_id = 5 
            GROUP BY cpp.case_id
        ) AS rate
            ON rate.case_id = c.case_id
        WHERE c.case_id IN 
        (
            SELECT MIN(cp2.case_id) AS min_case_id
            FROM case_parties AS cp2
            WHERE cp2.case_party_type LIKE 'P%'
              AND cp2.party_id IN (
                  SELECT pe.party_id
                  FROM party_employments AS pe
                  JOIN param_salary_payment_modes AS spm
                    ON spm.salary_payment_mode_id = pe.salary_payment_id
                  WHERE spm.salary_payment_mode_id = 5 
              )
            GROUP BY cp2.case_id
        )
        AND c.case_type_code = 'CASE'
        AND (
            (YEAR(c.filed_date) > @YearFrom OR
             (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
            AND
            (YEAR(c.filed_date) < @YearTo OR
             (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
        )
        AND c.process_by IS NOT NULL
        ORDER BY c.filed_date, d.docket_number;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
                cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
                cmd.Parameters.AddWithValue("@MonthTo", monthTo)
                cmd.Parameters.AddWithValue("@YearTo", yearTo)

                Dim da As New MySqlDataAdapter(cmd)
                Dim dt As New DataTable()

                conn.Open()
                da.Fill(dt)

                dvgSPM.DataSource = dt
                dvgSPM.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgSPM.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading SPM raw data: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub


    Private Sub btnSPMCount_Click(sender As Object, e As EventArgs) Handles btnSPMCount.Click
        ClearGrid(dvgSPM)

        ' --- Validate that all date fields have values (FROM: 5, TO: 6) ---
        If String.IsNullOrWhiteSpace(cmbMonth5.Text) OrElse
       String.IsNullOrWhiteSpace(cmbMonth6.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYear5.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYear6.Text) Then

            MessageBox.Show("Please select both FROM and TO month/year before executing.",
                        "Missing Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Safely parse month/year values ---
        Dim monthFrom As Integer, yearFrom As Integer, monthTo As Integer, yearTo As Integer

        If Not Integer.TryParse(cmbMonth5.Text, monthFrom) OrElse
       Not Integer.TryParse(cmbMonth6.Text, monthTo) OrElse
       Not Integer.TryParse(cmbYear5.Text, yearFrom) OrElse
       Not Integer.TryParse(cmbYear6.Text, yearTo) Then

            MessageBox.Show("Invalid month or year value. Please check your selections.",
                        "Invalid Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Basic validation: TO must not be earlier than FROM ---
        If (yearTo < yearFrom) OrElse (yearTo = yearFrom AndAlso monthTo < monthFrom) Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim sql As String =
"SELECT
    t.RAB,
    t.`No of cases`
FROM
(
    -- per org_code rows
    SELECT
        d.org_code AS RAB,
        COUNT(DISTINCT c.case_id) AS `No of cases`,
        0 AS SortOrder
    FROM cases c
    JOIN dockets d ON d.docket_id = c.docket_id
    WHERE c.case_id IN
    (
        SELECT MIN(cp.case_id) AS min_case_id
        FROM case_parties AS cp
        WHERE cp.case_party_type LIKE 'P%'
          AND cp.party_id IN (
              SELECT pe.party_id
              FROM party_employments AS pe
              JOIN param_salary_payment_modes AS spm
                ON spm.salary_payment_mode_id = pe.salary_payment_id
              WHERE spm.salary_payment_mode_id = 5
          )
        GROUP BY cp.case_id
    )
      AND c.case_type_code = 'CASE'
      AND c.process_by IS NOT NULL
      AND (
            (YEAR(c.filed_date) > @YearFrom OR (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
            AND
            (YEAR(c.filed_date) < @YearTo OR (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
          )
    GROUP BY d.org_code

    UNION ALL

    -- TOTAL row
    SELECT
        'TOTAL' AS RAB,
        COUNT(DISTINCT c.case_id) AS `No of cases`,
        1 AS SortOrder
    FROM cases c
    JOIN dockets d ON d.docket_id = c.docket_id
    WHERE c.case_id IN
    (
        SELECT MIN(cp.case_id) AS min_case_id
        FROM case_parties AS cp
        WHERE cp.case_party_type LIKE 'P%'
          AND cp.party_id IN (
              SELECT pe.party_id
              FROM party_employments AS pe
              JOIN param_salary_payment_modes AS spm
                ON spm.salary_payment_mode_id = pe.salary_payment_id
              WHERE spm.salary_payment_mode_id = 5
          )
        GROUP BY cp.case_id
    )
      AND c.case_type_code = 'CASE'
      AND c.process_by IS NOT NULL
      AND (
            (YEAR(c.filed_date) > @YearFrom OR (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
            AND
            (YEAR(c.filed_date) < @YearTo OR (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
          )
) t
ORDER BY t.SortOrder, t.RAB;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
                cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
                cmd.Parameters.AddWithValue("@MonthTo", monthTo)
                cmd.Parameters.AddWithValue("@YearTo", yearTo)

                Dim da As New MySqlDataAdapter(cmd)
                Dim dt As New DataTable()

                conn.Open()
                da.Fill(dt)

                dvgSPM.DataSource = dt
                dvgSPM.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells

                RemoveHandler dvgSPM.CellClick, AddressOf dvgSPM_NoCases_CellClick
                AddHandler dvgSPM.CellClick, AddressOf dvgSPM_NoCases_CellClick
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

        ' Trigger only when clicking the "No of cases" column
        If dvgSPM.Columns(e.ColumnIndex).HeaderText <> "No of cases" Then Exit Sub

        ' Read count; if 0 do nothing
        Dim cnt As Integer = 0
        Integer.TryParse(Convert.ToString(dvgSPM.Rows(e.RowIndex).Cells(e.ColumnIndex).Value), cnt)
        If cnt <= 0 Then Exit Sub

        ' Read org_code (RAB). Ignore TOTAL row
        Dim rab As String = Convert.ToString(dvgSPM.Rows(e.RowIndex).Cells("RAB").Value).Trim()
        If rab = "" OrElse rab.ToUpper() = "TOTAL" Then Exit Sub

        ' Read date filters again
        Dim monthFrom As Integer, yearFrom As Integer, monthTo As Integer, yearTo As Integer
        If Not Integer.TryParse(cmbMonth5.Text, monthFrom) OrElse
       Not Integer.TryParse(cmbYear5.Text, yearFrom) OrElse
       Not Integer.TryParse(cmbMonth6.Text, monthTo) OrElse
       Not Integer.TryParse(cmbYear6.Text, yearTo) Then
            MessageBox.Show("Invalid month/year filters.", "Invalid Filters",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        ' Load detail table
        Dim dt As DataTable = GetSPMCaseDetails(rab, monthFrom, yearFrom, monthTo, yearTo)

        ' Show popup with a DataGridView
        ShowDataGridPopup(dt, $"SPM Cases | {rab}")
    End Sub

    Private Function GetSPMCaseDetails(rab As String,
                                  monthFrom As Integer, yearFrom As Integer,
                                  monthTo As Integer, yearTo As Integer) As DataTable

        Dim sql As String =
"SELECT DISTINCT
    d.docket_number AS `Docket Number`,
    CONCAT(u.lname, ', ', u.fname) AS `Arbiter`,
    IFNULL(pdt.disposition_type, 'Pending') AS `Status`
FROM cases c
JOIN dockets d
    ON d.docket_id = c.docket_id
JOIN ects_core.users u
    ON u.user_id = c.process_by

-- latest disposition per docket
LEFT JOIN (
    SELECT bb.*
    FROM docket_disposition AS bb
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MaxDate
        FROM docket_disposition
        GROUP BY docket_id
    ) xm
        ON bb.docket_id = xm.docket_id
       AND bb.disposition_id = xm.MaxDate
) AS dd
    ON dd.docket_id = d.docket_id

LEFT JOIN param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

WHERE
    d.org_code = @OrgCode
    AND c.case_type_code = 'CASE'
    AND c.process_by IS NOT NULL
    AND c.case_id IN
    (
        SELECT MIN(cp.case_id) AS min_case_id
        FROM case_parties AS cp
        WHERE cp.case_party_type LIKE 'P%'
          AND cp.party_id IN (
              SELECT pe.party_id
              FROM party_employments AS pe
              JOIN param_salary_payment_modes AS spm
                ON spm.salary_payment_mode_id = pe.salary_payment_id
              WHERE spm.salary_payment_mode_id = 5
          )
        GROUP BY cp.case_id
    )
    AND (
        (YEAR(c.filed_date) > @YearFrom OR (YEAR(c.filed_date) = @YearFrom AND MONTH(c.filed_date) >= @MonthFrom))
        AND
        (YEAR(c.filed_date) < @YearTo OR (YEAR(c.filed_date) = @YearTo AND MONTH(c.filed_date) <= @MonthTo))
    )
ORDER BY d.docket_number;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.AddWithValue("@OrgCode", rab)

            cmd.Parameters.AddWithValue("@MonthFrom", monthFrom)
            cmd.Parameters.AddWithValue("@YearFrom", yearFrom)
            cmd.Parameters.AddWithValue("@MonthTo", monthTo)
            cmd.Parameters.AddWithValue("@YearTo", yearTo)

            Dim da As New MySqlDataAdapter(cmd)
            conn.Open()
            da.Fill(dt)
        End Using

        Return dt
    End Function

    Private Sub btnCompanyData_Click(sender As Object, e As EventArgs) Handles btnRespondentData.Click
        ClearGrid(dvgRespondent)
        ' --- Basic validation ---
        Dim companyText As String = tbCompanyName.Text.Trim()

        If companyText = "" Then
            MessageBox.Show("Please enter a company name (or part of it) before searching.",
                        "Missing Company Name",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' SQL query with parameter
        Dim sql As String =
        "SELECT DISTINCT 
	    c.case_type_code AS 'Case type', 
        -- c.case_id     AS 'Case ID',
	    c.docket_number AS 'Docket Number',
        p.company_name  AS 'Company Name',
        c.case_title    AS 'Case Title',
        IFNULL(pdt.disposition_type, 'Pending') as 'Status'
        FROM ects.parties p 
        LEFT JOIN ects.case_parties cp 
        ON cp.party_id = p.party_id
        LEFT JOIN ects.cases c 
        ON c.case_id = cp.case_id
        LEFT JOIN ects.docket_disposition d 
	    ON d.docket_id = c.docket_id
        LEFT JOIN ects.param_disposition_types pdt
	    ON pdt.disposition_type_id = d.disposition_type_id
        WHERE p.company_name LIKE @CompanyName
        AND c.filed_date >= '2019-05-01'
        --   AND c.case_type_code = 'CASE'
        ;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                ' Use wildcard search: %text%
                cmd.Parameters.AddWithValue("@CompanyName", "%" & companyText & "%")

                Dim da As New MySqlDataAdapter(cmd)
                Dim dt As New DataTable()

                conn.Open()
                da.Fill(dt)

                dvgRespondent.DataSource = dt

                ' Optional: auto-size for readability
                dvgRespondent.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading company data: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub btnComplainantData_Click(sender As Object, e As EventArgs) Handles btnComplainantData.Click
        ClearGrid(dvgRespondent)
        ' --- Basic validation ---
        Dim companyText As String = tbComplainant.Text.Trim()

        If companyText = "" Then
            MessageBox.Show("Please enter a company name (or part of it) before searching.",
                        "Missing Company Name",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' SQL query with parameter
        Dim sql As String =
           "SELECT DISTINCT
            c.case_type_code AS 'Case type',
            c.docket_number AS 'Docket Number',
            pc.company_name AS 'Respondent',
            c.case_title AS 'Case Title',
            CONCAT(pp.first_name, ' '  , pp.middle_name, ' ' , pp.last_name) AS 'Complainant',
            pp.position AS 'Position',
            ppc.contact_info AS 'Contact',
            IFNULL(pdt.disposition_type, 'Pending') AS 'Status'
        FROM ects.cases c

        LEFT JOIN ects.case_parties cp_p
            ON cp_p.case_id = c.case_id
            AND cp_p.case_party_type LIKE 'P%'

        LEFT JOIN ects.parties pp
            ON pp.party_id = cp_p.party_id


        LEFT JOIN ects.case_parties cp_c
            ON cp_c.case_id = c.case_id
            AND cp_c.case_party_type LIKE 'C%'

        LEFT JOIN ects.parties pc
            ON pc.party_id = cp_c.party_id
    
        LEFT JOIN ects.party_contacts ppc
            ON ppc.party_id = cp_c.party_id


        LEFT JOIN ects.docket_disposition d
            ON d.docket_id = c.docket_id

        LEFT JOIN ects.param_disposition_types pdt
            ON pdt.disposition_type_id = d.disposition_type_id

        WHERE (pp.first_name LIKE @Complainant
        or pp.middle_name LIKE @Complainant
        or pp.last_name LIKE @Complainant)
        AND c.case_type_code = 'CASE'
        AND c.filed_date >= '2019-05-01';"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                ' Use wildcard search: %text%
                cmd.Parameters.AddWithValue("@Complainant", "%" & companyText & "%")

                Dim da As New MySqlDataAdapter(cmd)
                Dim dt As New DataTable()

                conn.Open()
                da.Fill(dt)

                dvgComplainant.DataSource = dt

                ' Optional: auto-size for readability
                dvgComplainant.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading company data: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub btnRABCaseBreakdown_Click(sender As Object, e As EventArgs) Handles btnRABCaseBreakdown.Click
        ClearGrid(dvgCaseBreakdown)
        ' --- Get and validate year from cmbRAB1 ---
        If String.IsNullOrWhiteSpace(cmbYear8.Text) Then
            MessageBox.Show("Please select a year.", "Missing Year",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim yearFilter As Integer
        If Not Integer.TryParse(cmbYear8.Text, yearFilter) Then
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
        FROM VW_tblcases
        WHERE
            case_type_code = 'CASE'
            AND case_year = @YearFilter
        GROUP BY
            org_code,
            case_year
        ORDER BY
            org_code,
            case_year;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@YearFilter", yearFilter)

                Dim da As New MySqlDataAdapter(cmd)
                Dim dt As New DataTable()

                conn.Open()
                da.Fill(dt)

                dvgCaseBreakdown.DataSource = dt
                dvgCaseBreakdown.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading RAB case breakdown: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub btnArbiterCaseBreakdown_Click(sender As Object, e As EventArgs) Handles btnArbiterCaseBreakdown.Click
        ClearGrid(dvgCaseBreakdown)
        ' --- Get and validate year from cmbYear8 ---
        If String.IsNullOrWhiteSpace(cmbYear8.Text) Then
            MessageBox.Show("Please select a year.", "Missing Year",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim yearFilter As Integer
        If Not Integer.TryParse(cmbYear8.Text, yearFilter) Then
            MessageBox.Show("Invalid year selected.", "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Optional org_code filter from cmbRAB1 ---
        Dim orgCode As String = cmbRAB1.Text.Trim()

        ' Base SQL (no org filter yet)
        Dim sql As String =
        "SELECT
            LA AS `Arbiter`,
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
        FROM VW_tblcases
        WHERE
            case_type_code = 'CASE'
            AND case_year = @YearFilter"

        ' If a specific org_code is selected, filter by it
        If orgCode <> "" Then
            sql &= " AND org_code = @OrgCode"
        End If

        sql &= "
        GROUP BY
            LA,
            case_year
        ORDER BY
            org_code,
            case_year;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@YearFilter", yearFilter)

                If orgCode <> "" Then
                    cmd.Parameters.AddWithValue("@OrgCode", orgCode)
                End If

                Dim da As New MySqlDataAdapter(cmd)
                Dim dt As New DataTable()

                conn.Open()
                da.Fill(dt)

                dvgCaseBreakdown.DataSource = dt
                dvgCaseBreakdown.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading arbiter case breakdown: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub btnCaseDuration_Click(sender As Object, e As EventArgs) Handles btnCaseDuration.Click

        ' OPTIONAL: clear old data first (use your helper if you already have it)
        ClearGrid(dvgCaseDuration)

        ' --- Validate required date fields ---
        If String.IsNullOrWhiteSpace(cmbMonthDuration.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYearDuration.Text) OrElse
       String.IsNullOrWhiteSpace(cmbMonthDuration1.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYearDuration1.Text) Then

            MessageBox.Show("Please select FROM and TO month/year.",
                        "Missing Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Parse month/year ---
        Dim monthFrom As Integer, yearFrom As Integer, monthTo As Integer, yearTo As Integer

        If Not Integer.TryParse(cmbMonthDuration.Text, monthFrom) OrElse
       Not Integer.TryParse(cmbYearDuration.Text, yearFrom) OrElse
       Not Integer.TryParse(cmbMonthDuration1.Text, monthTo) OrElse
       Not Integer.TryParse(cmbYearDuration1.Text, yearTo) Then

            MessageBox.Show("Invalid month/year values.",
                        "Invalid Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        If monthFrom < 1 OrElse monthFrom > 12 OrElse monthTo < 1 OrElse monthTo > 12 Then
            MessageBox.Show("Month must be between 1 and 12.",
                        "Invalid Month",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Validate range (TO cannot be earlier than FROM) ---
        If (yearTo < yearFrom) OrElse (yearTo = yearFrom AndAlso monthTo < monthFrom) Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' Build date range: [DateFrom, DateToExclusive)
        Dim dateFrom As Date = New Date(yearFrom, monthFrom, 1)
        Dim dateToExclusive As Date = New Date(yearTo, monthTo, 1).AddMonths(1)

        ' Org filter (blank = all)
        Dim orgCode As String = If(cmbRABDuration.Text, "").Trim()

        ' --- Query (avoid c.*, d.* to prevent duplicate column names in DataTable) ---
        Dim sql As String =
                "SELECT
            d.org_code AS `RAB`,
            d.docket_number AS `Docket Number`,         
            c.case_id AS `Case ID`,
            c.docket_id AS `Docket ID`,
            c.process_by AS `Processed by`,
            c.filed_date AS `Date Filled`,
            d.created_date AS `Date Created`,
            TIMEDIFF(c.filed_date, d.created_date) AS `Duration`
        FROM ects.dockets d
        LEFT JOIN ects.cases c
            ON c.docket_id = d.docket_id
        WHERE
            (@OrgCode = '' OR d.org_code = @OrgCode)
            AND d.created_date BETWEEN @DateFrom AND @DateTo
            AND c.process_by IS NOT NULL
        ORDER BY d.created_date;"
        Try
            Using conn As New MySqlConnection(ms_connection2),
                  cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@DateFrom", dateFrom)
                cmd.Parameters.AddWithValue("@DateTo", dateToExclusive)
                cmd.Parameters.AddWithValue("@OrgCode", orgCode)

                Dim da As New MySqlDataAdapter(cmd)
                Dim dt As New DataTable()

                conn.Open()
                da.Fill(dt)

                dvgCaseDuration.DataSource = dt
                dvgCaseDuration.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgCaseDuration.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading case duration data: " & ex.Message,
                            "Database Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
        End Try
    End Sub
    Private Sub btnRABAverageDuration_Click(sender As Object, e As EventArgs) Handles btnRABAverageDuration.Click

        ' Clear old data
        ClearGrid(dvgCaseDuration)

        ' --- Validate required date fields ---
        If String.IsNullOrWhiteSpace(cmbMonthDuration.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYearDuration.Text) OrElse
       String.IsNullOrWhiteSpace(cmbMonthDuration1.Text) OrElse
       String.IsNullOrWhiteSpace(cmbYearDuration1.Text) Then

            MessageBox.Show("Please select FROM and TO month/year.",
                        "Missing Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Parse month/year ---
        Dim monthFrom As Integer, yearFrom As Integer, monthTo As Integer, yearTo As Integer

        If Not Integer.TryParse(cmbMonthDuration.Text, monthFrom) OrElse
       Not Integer.TryParse(cmbYearDuration.Text, yearFrom) OrElse
       Not Integer.TryParse(cmbMonthDuration1.Text, monthTo) OrElse
       Not Integer.TryParse(cmbYearDuration1.Text, yearTo) Then

            MessageBox.Show("Invalid month/year values.",
                        "Invalid Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        If monthFrom < 1 OrElse monthFrom > 12 OrElse monthTo < 1 OrElse monthTo > 12 Then
            MessageBox.Show("Month must be between 1 and 12.",
                        "Invalid Month",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Validate range ---
        If (yearTo < yearFrom) OrElse (yearTo = yearFrom AndAlso monthTo < monthFrom) Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' Build date range: [DateFrom, DateToExclusive)
        Dim dateFrom As Date = New Date(yearFrom, monthFrom, 1)
        Dim dateToExclusive As Date = New Date(yearTo, monthTo, 1).AddMonths(1)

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
            AND d.created_date < @DateToExclusive
            AND c.filed_date >= d.created_date
            AND c.process_by IS NOT NULL
          GROUP BY d.org_code
        ) x
        ORDER BY x.org_code;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@DateFrom", dateFrom)
                cmd.Parameters.AddWithValue("@DateToExclusive", dateToExclusive)

                Dim da As New MySqlDataAdapter(cmd)
                Dim dt As New DataTable()

                conn.Open()
                da.Fill(dt)

                dvgCaseDuration.DataSource = dt
                dvgCaseDuration.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgCaseDuration.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading average duration: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try

    End Sub

    Private Sub btnSelectEdits_Click(sender As Object, e As EventArgs) Handles btnLAEdits.Click

        ' Clear old data first (if you have this helper)
        ClearGrid(dvgEdits)

        ' Read DateTimePickers (date only)
        Dim dateFrom As Date = dtpFROM2.Value.Date
        Dim dateTo As Date = dtpTO2.Value.Date

        ' Validate date range
        If dateTo < dateFrom Then
            MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' Optional org filter (blank = all)
        Dim orgCode As String = ""
        If cmbRABEdits.Text IsNot Nothing Then
            orgCode = cmbRABEdits.Text.Trim()
        End If

        Dim sql As String =
        "SELECT
          e.org_code AS `RAB`,
          CONCAT(e.fname, ' ', e.lname) AS `Edited by`,
          COUNT(DISTINCT m.docket_id) AS `# of Cases`,  
          GREATEST(COUNT(*) - COUNT(DISTINCT m.docket_id) , 0) AS `# of Edits`
        FROM main_nlrc_db.docket_disposition_history AS m
        LEFT JOIN ects_core.users AS e
          ON e.user_id = m.created_by
        LEFT JOIN ects.dockets AS d
            ON d.docket_id = m.docket_id
        WHERE
          m.date_submitted >= @DateFrom
          AND m.date_submitted < DATE_ADD(@DateTo, INTERVAL 1 DAY)
          AND (@OrgCode = '' OR e.org_code = @OrgCode)
        GROUP BY
          e.org_code, e.user_id, e.fname, e.lname
        ORDER BY
          m.created_by, e.user_id DESC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@DateFrom", dateFrom)
                cmd.Parameters.AddWithValue("@DateTo", dateTo)
                cmd.Parameters.AddWithValue("@OrgCode", orgCode)

                Dim da As New MySqlDataAdapter(cmd)
                Dim dt As New DataTable()

                conn.Open()
                da.Fill(dt)

                dvgEdits.DataSource = dt
                dvgEdits.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                dvgEdits.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading edit counts: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try

    End Sub

    Private Sub btnCaseEdits_Click(sender As Object, e As EventArgs) Handles btnCaseEdits.Click

        ClearGrid(dvgEdits)

        ' --- Validate DateTimePickers ---
        Dim dateFrom As Date = dtpFROM2.Value.Date
        Dim dateTo As Date = dtpTO2.Value.Date

        If dateTo < dateFrom Then
            MessageBox.Show("The TO date cannot be earlier than the FROM date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' Optional org filter (blank = all)
        Dim orgCode As String = If(cmbRABEdits.Text, "").Trim()

        Dim sql As String =
        "SELECT 
            d.org_code AS `RAB`,
            d.docket_number AS `Docket Number`,
            GREATEST(COUNT(*) - 1, 0) AS `# of Edits`
        FROM main_nlrc_db.docket_disposition_history AS m
        LEFT JOIN ects.dockets AS d
            ON d.docket_id = m.docket_id
        LEFT JOIN ects_core.users AS e
            ON e.user_id = m.created_by
        WHERE
            m.date_submitted >= @DateFrom
            AND m.date_submitted < DATE_ADD(@DateTo, INTERVAL 1 DAY)
            AND (@OrgCode = '' OR d.org_code = @OrgCode)
        GROUP BY
            d.org_code,
            d.docket_number
        ORDER BY
            m.created_by, e.user_id DESC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@DateFrom", dateFrom)
                cmd.Parameters.AddWithValue("@DateTo", dateTo)
                cmd.Parameters.AddWithValue("@OrgCode", orgCode)

                Dim da As New MySqlDataAdapter(cmd)
                Dim dt As New DataTable()

                conn.Open()
                da.Fill(dt)

                dvgEdits.DataSource = dt
                dvgEdits.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                dvgEdits.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading case edits: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try

    End Sub

    Private Sub LoadRaffle()
        Dim dateFrom As DateTime = dtpFROM.Value.Date
        Dim dateToNext As DateTime = dtpTO.Value.Date.AddDays(1)
        Dim orgCode As String = GetOrgCodeFromCombo() ' cmbRaffleRAB blank = all

        Dim raw As DataTable = GetRaffleRaw(dateFrom, dateToNext, orgCode)

        Dim pivot As DataTable = PivotRaffle(raw)

        ' ✅ 1) Remove duplicate LA rows (same RAB + LA name)
        pivot = MergeDuplicatePivotRows(pivot)

        ' ✅ 2) Fill blanks + fix (+/-) sequence values
        pivot = NormalizeAndFillRaffledSequence(pivot)

        dvgRaffle.AutoGenerateColumns = True
        dvgRaffle.DataSource = pivot

        ApplyRaffleHeaders(pivot) ' keep your existing header formatting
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
    Private Function GetRaffleRaw(dateFrom As DateTime, dateToNext As DateTime, orgCode As String) As DataTable
        Dim dt As New DataTable()

        Dim sql As String = "SELECT
    d.org_code      AS `RAB`,
    d.docket_number AS `Docket Number`,
    c.case_title    AS `Case Title`,

    /* Stable LA key */
    COALESCE(
  CASE
    WHEN x.transfer_date IS NOT NULL AND n.n IN (1,3) THEN x.from_id
    ELSE c.process_by
  END, 0
) AS `LA_ID`,

    /* LA display */
    CASE
      WHEN x.transfer_date IS NOT NULL AND n.n IN (1,3)
        THEN UPPER(CONCAT(from_u.lname, ', ', from_u.fname, ' ', IFNULL(from_u.mname,'')))
      ELSE
        UPPER(CONCAT(la.lname, ', ', la.fname, ' ', IFNULL(la.mname,'')))
    END AS `LA`,

    c.filed_date      AS `Filed Date`,
    x.transfer_date   AS `TransferDateRaw`,

    /* --- Pivot: create duplicate column for transfer rows --- */
    CASE
      WHEN x.transfer_date IS NOT NULL AND n.n <> 1 THEN 1 ELSE 0
    END AS `IsTransfer`,

    COALESCE(
  CASE
    WHEN x.transfer_date IS NOT NULL AND n.n <> 1
      THEN CONCAT(d.docket_number, '__TR')
    ELSE d.docket_number
    END,
  CONCAT('UNKNOWN_', d.docket_id)
        ) AS `PivotKey`,

    CASE
      WHEN x.transfer_date IS NOT NULL AND n.n <> 1
        THEN x.transfer_date
      ELSE c.filed_date
    END AS `ColSortDate`,

    /* ===== RAFFLED (your logic unchanged) ===== */
    CONCAT(
      (
        COALESCE(
          CAST(
            CASE
              WHEN x.transfer_date IS NOT NULL AND n.n IN (1,3) THEN pld_from.load
              ELSE pld.load
            END AS SIGNED
          ), 0
        )
        -
        SUM(
          CASE
            WHEN x.transfer_date IS NOT NULL AND n.n IN (1,3) THEN
              CASE WHEN n.n = 3
                   THEN -CAST(plw_from.weight AS SIGNED)
                   ELSE  CAST(plw_from.weight AS SIGNED)
              END
            ELSE
              CAST(COALESCE(plw.weight,0) AS SIGNED)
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
      ),
      ' (',
      CASE
        WHEN (
          CASE
            WHEN x.transfer_date IS NOT NULL AND n.n IN (1,3) THEN
              CASE WHEN n.n = 3 THEN -CAST(plw_from.weight AS SIGNED)
                   ELSE  CAST(plw_from.weight AS SIGNED)
              END
            ELSE CAST(COALESCE(plw.weight,0) AS SIGNED)
          END
        ) >= 0 THEN '+' ELSE ''
      END,
      (
        CASE
          WHEN x.transfer_date IS NOT NULL AND n.n IN (1,3) THEN
            CASE WHEN n.n = 3 THEN -CAST(plw_from.weight AS SIGNED)
                 ELSE  CAST(plw_from.weight AS SIGNED)
            END
          ELSE CAST(COALESCE(plw.weight,0) AS SIGNED)
        END
      ),
      ')'
    ) AS `RAFFLED`,

    n.n AS `StepN`

FROM cases c
JOIN dockets d ON d.docket_id = c.docket_id

LEFT JOIN ects_core.users la ON la.user_id = c.process_by
LEFT JOIN ects.param_actor_load pld ON pld.user_id = c.process_by
LEFT JOIN ects.param_actor_weights plw ON plw.user_id = c.process_by

/* Last transfer only */
LEFT JOIN (
    SELECT docket_id, transfer_date, from_id, to_id
    FROM (
        SELECT z.*, ROW_NUMBER() OVER (PARTITION BY docket_id ORDER BY transfer_date DESC) rn
        FROM (
            SELECT docket_id, date_processed AS transfer_date, process_by_from AS from_id, process_by_to AS to_id
            FROM docket_transfer
            UNION ALL
            SELECT docket_id, date_reassigned, current_actor_id, reassign_actor_id
            FROM docket_reassignment
            UNION ALL
            SELECT docket_id, ETTransferredDate, ETPrevResource, ETNewResource
            FROM main_nlrc_db.T_EditorTransfers
        ) z
    ) r
    WHERE rn = 1
) x ON x.docket_id = d.docket_id

LEFT JOIN ects_core.users from_u ON from_u.user_id = x.from_id
LEFT JOIN ects.param_actor_weights plw_from ON plw_from.user_id = x.from_id
LEFT JOIN ects.param_actor_load pld_from ON pld_from.user_id = x.from_id

JOIN (SELECT 1 n UNION ALL SELECT 2 UNION ALL SELECT 3) n
  ON (x.transfer_date IS NOT NULL OR n.n = 1)

    WHERE
    c.case_type_code = 'CASE'
    AND c.filed_date >= @DateFrom
    AND c.filed_date <  @DateToNext
    AND (@OrgCode = '' OR d.org_code = @OrgCode)
    AND (x.transfer_date IS NOT NULL OR n.n = 1);"

        Using con As New MySqlConnection(ms_connection2)
            Using cmd As New MySqlCommand(sql, con)
                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToNext", MySqlDbType.DateTime).Value = dateToNext
                cmd.Parameters.Add("@OrgCode", MySqlDbType.VarChar).Value = If(orgCode, "")

                Using da As New MySqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using
        End Using

        Return dt
    End Function

    ' -------------------------
    ' Pivot:
    ' - columns are ordered by ColSortDate ASC
    ' - transfer row creates duplicate column PivotKey = docket__TR
    ' -------------------------
    Private Function PivotRaffle(raw As DataTable) As DataTable
        Dim result As New DataTable()
        result.Columns.Add("RAB", GetType(String))
        result.Columns.Add("Arbiter", GetType(String))

        ' ✅ FILTER OUT BLANK LA ROWS FIRST
        Dim filtered = raw.AsEnumerable().
        Where(Function(r) Not String.IsNullOrWhiteSpace(NormalizeLA(r("LA"))))

        ' ---------- build ordered column list (Filed + Transfer by ColSortDate ASC) ----------
        Dim metas As List(Of ColMeta) =
        filtered.
        Select(Function(r) New ColMeta With {
            .Key = SafeStr(r, "PivotKey"),
            .Display = SafeStr(r, "Docket Number"),
            .SortDate = If(r.IsNull("ColSortDate"), DateTime.MinValue, Convert.ToDateTime(r("ColSortDate"))),
            .IsTransfer = (If(r.IsNull("IsTransfer"), 0, Convert.ToInt32(r("IsTransfer"))) = 1),
            .TransferDate = If(r.IsNull("TransferDateRaw"), CType(Nothing, DateTime?), Convert.ToDateTime(r("TransferDateRaw")))
        }).
        Where(Function(m) Not String.IsNullOrWhiteSpace(m.Key)).
        GroupBy(Function(m) m.Key).
        Select(Function(g) g.OrderBy(Function(x) x.SortDate).First()).
        OrderBy(Function(m) m.SortDate).
        ThenBy(Function(m) m.Display).
        ToList()

        ' Create pivot columns
        For Each m In metas
            result.Columns.Add(m.Key, GetType(String))
        Next

        ' ---------- group rows by (RAB + LA_ID) ----------
        Dim groups = filtered.
        GroupBy(Function(r) New With {
            .RAB = SafeStr(r, "RAB"),
            .LA_ID = SafeInt(r, "LA_ID")
        })

        For Each g In groups
            Dim newRow As DataRow = result.NewRow()
            newRow("RAB") = g.Key.RAB

            ' LA display (normalized)
            Dim laText As String =
            g.Select(Function(r) NormalizeLA(r("LA"))).
              FirstOrDefault(Function(s) Not String.IsNullOrWhiteSpace(s))

            newRow("Arbiter") = laText

            ' Latest wins per PivotKey (ColSortDate DESC then StepN DESC)
            Dim ordered = g.
            OrderByDescending(Function(r) If(r.IsNull("ColSortDate"), DateTime.MinValue, Convert.ToDateTime(r("ColSortDate")))).
            ThenByDescending(Function(r) If(r.IsNull("StepN"), 0, Convert.ToInt32(r("StepN"))))

            For Each r In ordered
                Dim key As String = SafeStr(r, "PivotKey")
                If String.IsNullOrWhiteSpace(key) Then Continue For

                Dim val As String = SafeStr(r, "RAFFLED")
                If String.IsNullOrWhiteSpace(val) Then Continue For

                If newRow.IsNull(key) OrElse String.IsNullOrWhiteSpace(newRow(key).ToString()) Then
                    newRow(key) = val
                End If
            Next

            result.Rows.Add(newRow)
        Next

        ' keep metas for ApplyRaffleHeaders()
        result.ExtendedProperties("ColMetas") = metas

        Return result
    End Function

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

        For Each col As DataGridViewColumn In dvgRaffle.Columns
            If col.Name = "RAB" OrElse col.Name = "LA" Then Continue For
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

            ' Merge all other columns: fill blanks only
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

            ' Left-to-right: fix delta cells and fill blanks AFTER value is known
            For colIndex As Integer = 2 To pivot.Columns.Count - 1
                Dim colName As String = pivot.Columns(colIndex).ColumnName
                Dim cellRaw As String = If(row(colName), "").ToString()
                Dim cell As String = cellRaw.Replace(ChrW(160), " ").Trim() ' NBSP-safe

                If String.IsNullOrWhiteSpace(cell) Then
                    If hasEffective Then row(colName) = currentEffective.ToString()
                    Continue For
                End If

                Dim baseFromText As Long, delta As Long

                If TryParseDeltaCell(cell, baseFromText, delta) Then
                    ' Use previous effective as the TRUE base (prevents 55(-1) when it should be 54(-1))
                    Dim baseBefore As Long = If(hasEffective, currentEffective, baseFromText)

                    ' Rewrite the cell to corrected base (+/-)
                    row(colName) = $"{baseBefore} ({If(delta >= 0, "+", "")}{delta})"

                    ' Update running effective
                    currentEffective = baseBefore + delta
                    hasEffective = True

                    If Not firstFound Then
                        firstFound = True
                        firstBase = baseBefore
                        firstColIndex = colIndex
                    End If

                Else
                    ' Plain number: becomes the current effective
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

            ' Fill leading blanks with first BASE (not effective-after-delta)
            If firstFound AndAlso firstColIndex > 2 Then
                For colIndex As Integer = 2 To firstColIndex - 1
                    Dim colName As String = pivot.Columns(colIndex).ColumnName
                    Dim cell As String = If(row(colName), "").ToString().Replace(ChrW(160), " ").Trim()
                    If String.IsNullOrWhiteSpace(cell) Then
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
        Dim dateFrom As DateTime = dtpInternetFROM.Value.Date
        Dim dateToNext As DateTime = dtpInternetTO.Value.Date.AddDays(1)

        Dim office As String = ""
        If cmbInternetRAB IsNot Nothing AndAlso cmbInternetRAB.Items.Count > 0 Then
            Dim t As String = If(cmbInternetRAB.Text, "").Trim()
            If Not String.IsNullOrWhiteSpace(t) Then office = t
        End If

        ' Choose period:
        ' If you have cmbInternetPeriod, use it. Otherwise hardcode "DAILY".
        Dim period As String = "DAILY"
        If cmbInternetPeriod IsNot Nothing Then
            Dim p As String = If(cmbInternetPeriod.Text, "").Trim().ToUpperInvariant()
            If p <> "" Then period = p
        End If

        Dim dt As DataTable = GetInternetUsage(period, dateFrom, dateToNext, office)

        dgvInternet.AutoGenerateColumns = True
        dgvInternet.DataSource = dt
    End Sub

    Private Function GetInternetUsage(period As String, dateFrom As DateTime, dateToNext As DateTime, office As String) As DataTable
        Dim dt As New DataTable()
        Dim sql As String = GetInternetUsageSql(period)

        Using con As New MySqlConnection(ms_connection2)
            Using cmd As New MySqlCommand(sql, con)
                cmd.Parameters.Add("@DateFrom", MySqlDbType.DateTime).Value = dateFrom
                cmd.Parameters.Add("@DateToNext", MySqlDbType.DateTime).Value = dateToNext
                cmd.Parameters.Add("@Office", MySqlDbType.VarChar).Value = If(office, "")

                Using da As New MySqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using
        End Using

        Return dt
    End Function

    Private Function GetInternetUsageSql(period As String) As String
        Select Case period.ToUpperInvariant()

            Case "DAILY"
                Return "
WITH up1 AS (
  SELECT Device, Office, DateRecorded, UpstreamData
  FROM (
    SELECT Device, Office, DateRecorded, UpstreamData,
           ROW_NUMBER() OVER (PARTITION BY UpstreamData ORDER BY DateRecorded DESC, pointer ASC) rn
    FROM main_nlrc_db.Z_Upstream
    WHERE DateRecorded >= @DateFrom
      AND DateRecorded <  @DateToNext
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
      AND DateRecorded <  @DateToNext
      AND (@Office = '' OR Office = @Office)
  ) x
  WHERE rn = 1
),
u AS (
  SELECT Device, Office, DateRecorded, UpstreamData/1000000 AS Up_MB, 0 AS Down_MB FROM up1
  UNION ALL
  SELECT Device, Office, DateRecorded, 0 AS Up_MB, DownstreamData/1000000 AS Down_MB FROM down1
)
SELECT
  Device,
  Office,
  DATE(DateRecorded) AS day,
  CAST(ROUND(SUM(Up_MB), 2) AS DECIMAL(18,2)) AS Up_MB,
  CAST(ROUND(SUM(Down_MB), 2) AS DECIMAL(18,2)) AS Down_MB,
  CAST(ROUND(SUM(Up_MB+Down_MB), 2) AS DECIMAL(18,2)) AS Total_MB,
  CAST(ROUND(SUM(Up_MB+Down_MB)/1000, 3) AS DECIMAL(18,3)) AS Total_GB
FROM u
GROUP BY Device, Office, DATE(DateRecorded)
ORDER BY day, Office, Device;"

            Case "WEEKLY"
                Return "
WITH up1 AS (
  SELECT Device, Office, DateRecorded, UpstreamData
  FROM (
    SELECT Device, Office, DateRecorded, UpstreamData,
           ROW_NUMBER() OVER (PARTITION BY UpstreamData ORDER BY DateRecorded DESC, pointer ASC) rn
    FROM main_nlrc_db.Z_Upstream
    WHERE DateRecorded >= @DateFrom
      AND DateRecorded <  @DateToNext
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
      AND DateRecorded <  @DateToNext
      AND (@Office = '' OR Office = @Office)
  ) x
  WHERE rn = 1
),
u AS (
  SELECT Device, Office, DateRecorded, UpstreamData/1000000 AS Up_MB, 0 AS Down_MB FROM up1
  UNION ALL
  SELECT Device, Office, DateRecorded, 0 AS Up_MB, DownstreamData/1000000 AS Down_MB FROM down1
)
SELECT
  Device,
  Office,
  YEARWEEK(DateRecorded, 3) AS iso_yearweek,
  DATE_SUB(DATE(DateRecorded), INTERVAL WEEKDAY(DateRecorded) DAY) AS week_start,
  DATE_ADD(DATE_SUB(DATE(DateRecorded), INTERVAL WEEKDAY(DateRecorded) DAY), INTERVAL 6 DAY) AS week_end,
  CAST(ROUND(SUM(Up_MB), 2) AS DECIMAL(18,2)) AS Up_MB,
  CAST(ROUND(SUM(Down_MB), 2) AS DECIMAL(18,2)) AS Down_MB,
  CAST(ROUND(SUM(Up_MB+Down_MB), 2) AS DECIMAL(18,2)) AS Total_MB
FROM u
GROUP BY
  Device, Office,
  YEARWEEK(DateRecorded, 3),
  DATE_SUB(DATE(DateRecorded), INTERVAL WEEKDAY(DateRecorded) DAY)
ORDER BY week_start, Office, Device;"

            Case "MONTHLY"
                Return "
WITH up1 AS (
  SELECT Device, Office, DateRecorded, UpstreamData
  FROM (
    SELECT Device, Office, DateRecorded, UpstreamData,
           ROW_NUMBER() OVER (PARTITION BY UpstreamData ORDER BY DateRecorded DESC, pointer ASC) rn
    FROM main_nlrc_db.Z_Upstream
    WHERE DateRecorded >= @DateFrom
      AND DateRecorded <  @DateToNext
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
      AND DateRecorded <  @DateToNext
      AND (@Office = '' OR Office = @Office)
  ) x
  WHERE rn = 1
),
u AS (
  SELECT Device, Office, DateRecorded, UpstreamData/1000000 AS Up_MB, 0 AS Down_MB FROM up1
  UNION ALL
  SELECT Device, Office, DateRecorded, 0 AS Up_MB, DownstreamData/1000000 AS Down_MB FROM down1
)
SELECT
  Device,
  Office,
  DATE_FORMAT(DateRecorded, '%Y-%m') AS month,
  CAST(ROUND(SUM(Up_MB), 2) AS DECIMAL(18,2)) AS Up_MB,
  CAST(ROUND(SUM(Down_MB), 2) AS DECIMAL(18,2)) AS Down_MB,
  CAST(ROUND(SUM(Up_MB+Down_MB), 2) AS DECIMAL(18,2)) AS Total_MB,
  CAST(ROUND(SUM(Up_MB+Down_MB)/1000, 3) AS DECIMAL(18,3)) AS Total_GB
FROM u
GROUP BY Device, Office, DATE_FORMAT(DateRecorded, '%Y-%m')
ORDER BY month, Office, Device;"

            Case "YEAR", "YEARLY"
                Return "
WITH up1 AS (
  SELECT Device, Office, DateRecorded, UpstreamData
  FROM (
    SELECT Device, Office, DateRecorded, UpstreamData,
           ROW_NUMBER() OVER (PARTITION BY UpstreamData ORDER BY DateRecorded DESC, pointer ASC) rn
    FROM main_nlrc_db.Z_Upstream
    WHERE DateRecorded >= @DateFrom
      AND DateRecorded <  @DateToNext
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
      AND DateRecorded <  @DateToNext
      AND (@Office = '' OR Office = @Office)
  ) x
  WHERE rn = 1
),
u AS (
  SELECT Device, Office, DateRecorded, UpstreamData/1000000 AS Up_MB, 0 AS Down_MB FROM up1
  UNION ALL
  SELECT Device, Office, DateRecorded, 0 AS Up_MB, DownstreamData/1000000 AS Down_MB FROM down1
)
SELECT
  Device,
  Office,
  YEAR(DateRecorded) AS year,
  CAST(ROUND(SUM(Up_MB), 2) AS DECIMAL(18,2)) AS Up_MB,
  CAST(ROUND(SUM(Down_MB), 2) AS DECIMAL(18,2)) AS Down_MB,
  CAST(ROUND(SUM(Up_MB+Down_MB), 2) AS DECIMAL(18,2)) AS Total_MB,
  CAST(ROUND(SUM(Up_MB+Down_MB)/1000, 3) AS DECIMAL(18,3)) AS Total_GB
FROM u
GROUP BY Device, Office, YEAR(DateRecorded)
ORDER BY year, Office, Device;"

            Case Else
                Throw New ArgumentException("Invalid period. Use DAILY, WEEKLY, MONTHLY, YEAR.")
        End Select
    End Function


    Private Sub btnLoadRaffle_Click(sender As Object, e As EventArgs) Handles btnSelect.Click
        ClearGrid(dvgRaffle)
        LoadRaffle()
    End Sub

    Private Sub btnRaffleChange_Click(sender As Object, e As EventArgs) Handles btnRaffleChange.Click
        Dim dateFrom As DateTime = GetMonthYearStart(cmbRaffleMonth3.Text, cmbRaffleYear3.Text)
        Dim dateToExclusive As DateTime = GetMonthYearEndExclusive(cmbRaffleMonth4.Text, cmbRaffleYear4.Text)

        Dim dt As DataTable = GetRaffleChangeHistory(dateFrom, dateToExclusive)

        dvgRaffleChange.AutoGenerateColumns = True
        dvgRaffleChange.DataSource = dt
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

    Private Sub LoadIndustryClassifications()
        Dim dt As New DataTable()
        Dim sql As String = "SELECT industry_classification_name FROM ects.param_industry_classifications ORDER BY industry_classification_name;"

        Using con As New MySqlConnection(ms_connection2)
            Using cmd As New MySqlCommand(sql, con)
                Using da As New MySqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using
        End Using

        cmbIndustryClass.DisplayMember = "industry_classification_name"
        cmbIndustryClass.ValueMember = "industry_classification_name"
        cmbIndustryClass.DataSource = dt

        cmbIndustryClass.SelectedIndex = -1 ' no default selection
    End Sub

    Private Sub btnRABMailingCount_Click(sender As Object, e As EventArgs) Handles btnRABMailingCount.Click

        'ClearGrid(dvgMailingCount) 'optional if you have this helper

        ' --- Validate required date fields ---
        If String.IsNullOrWhiteSpace(cmbMailingMonth1.Text) OrElse
       String.IsNullOrWhiteSpace(cmbMailingYear1.Text) OrElse
       String.IsNullOrWhiteSpace(cmbMailingYear2.Text) Then

            MessageBox.Show("Please select FROM and TO month/year.",
                        "Missing Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Parse month/year ---
        Dim monthFrom As Integer, yearFrom As Integer, monthTo As Integer, yearTo As Integer

        If Not Integer.TryParse(cmbMailingMonth1.Text, monthFrom) OrElse
       Not Integer.TryParse(cmbMailingYear1.Text, yearFrom) OrElse
       Not Integer.TryParse(cmbMailingMonth1.Text, monthTo) OrElse   ' as requested earlier
       Not Integer.TryParse(cmbMailingYear2.Text, yearTo) Then

            MessageBox.Show("Invalid month/year values.",
                        "Invalid Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        If monthFrom < 1 OrElse monthFrom > 12 OrElse monthTo < 1 OrElse monthTo > 12 Then
            MessageBox.Show("Month must be between 1 and 12.",
                        "Invalid Month",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Validate range ---
        If (yearTo < yearFrom) OrElse (yearTo = yearFrom AndAlso monthTo < monthFrom) Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' Build date range: [DateFrom, DateToExclusive)
        Dim dateFrom As Date = New Date(yearFrom, monthFrom, 1)
        Dim dateToExclusive As Date = New Date(yearTo, monthTo, 1).AddMonths(1)

        ' --- Status filter ---
        Dim status As String = If(cmbMailingStatus.Text, "").Trim()
        If status = "" Then
            MessageBox.Show("Please select a Mailing Status.",
                        "Missing Status",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim sql As String =
"SELECT
    d.org_code AS `RAB`,
    COUNT(DISTINCT c.docket_id) AS `Total`
FROM ects.cases c
LEFT JOIN main_nlrc_db.decision_mailing m
    ON m.docket_id = c.docket_id
LEFT JOIN ects.docket_disposition dd
    ON dd.docket_id = c.docket_id
LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id
LEFT JOIN ects.dockets d
    ON d.docket_id = c.docket_id
WHERE
    pdt.disposition_type = @Status
    AND m.recorded_date >= @DateFrom
    AND m.recorded_date < @DateToExclusive
GROUP BY
    d.org_code
ORDER BY
    `Total` DESC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@DateFrom", dateFrom)
                cmd.Parameters.AddWithValue("@DateToExclusive", dateToExclusive)
                cmd.Parameters.AddWithValue("@Status", status)

                Dim da As New MySqlDataAdapter(cmd)
                Dim dt As New DataTable()

                conn.Open()
                da.Fill(dt)

                dvgMailing.DataSource = dt
                dvgMailing.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgMailing.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading mailing count: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try

    End Sub

    Private Sub dvgMailingCount_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dvgMailing.CellClick
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        ' Only react if clicked column is "Total"
        Dim colName As String = dvgMailing.Columns(e.ColumnIndex).Name
        If colName <> "Total" Then Exit Sub

        ' Get org_code from the clicked row
        Dim orgCode As String = dvgMailing.Rows(e.RowIndex).Cells("RAB").Value.ToString()

        ' Use same filters as your btnRABMailingCount:
        Dim dateFrom As Date = New Date(CInt(cmbMailingYear1.Text), CInt(cmbMailingMonth1.Text), 1)
        Dim dateToExclusive As Date = New Date(CInt(cmbMailingYear2.Text), CInt(cmbMailingMonth1.Text), 1).AddMonths(1) ' adjust if you have Month2
        Dim status As String = cmbMailingStatus.Text.Trim()
        Dim dtDetails = GetMailingDetailsByOrg(orgCode, dateFrom, dateToExclusive, status)
        ShowDataGridPopup(dtDetails, $"Mailing Details - {orgCode} - {status}")
    End Sub

    Private Function GetMailingDetailsByOrg(orgCode As String,
                                       dateFrom As Date,
                                       dateToExclusive As Date,
                                       dispositionStatus As String) As DataTable

        Dim sql As String =
"SELECT
    e.docket_number AS `Docket Number`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IF(u.mname IS NULL OR u.mname = '', '', u.mname))) AS `Labor Arbiter`,
    m.recorded_date AS `Mailing Date`,
    m.service_type AS `Service Type`,
    m.received_date AS `Received Date`,
    m.service_typeR AS `Service Type Respondent`,
    m.received_dateR AS `Received Date Respondent`,
    epdt.disposition_type AS `Status`
FROM main_nlrc_db.decision_mailing AS m
LEFT JOIN ects.cases AS e
    ON m.docket_id = e.docket_id
LEFT JOIN ects.dockets AS d
    ON d.docket_id = e.docket_id

-- Arbiter (process_by)
LEFT JOIN ects_core.users u
    ON u.user_id = e.process_by

-- latest disposition per docket (prevents duplicates)
LEFT JOIN (
    SELECT bb.*
    FROM ects.docket_disposition bb
    INNER JOIN (
        SELECT docket_id, MIN(disposition_id) AS MaxDate
        FROM ects.docket_disposition
        GROUP BY docket_id
    ) xm ON bb.docket_id = xm.docket_id
       AND bb.disposition_id = xm.MaxDate
) AS edd
    ON edd.docket_id = e.docket_id

LEFT JOIN ects.param_disposition_types AS epdt
    ON edd.disposition_type_id = epdt.disposition_type_id

WHERE
    d.org_code = @OrgCode
    AND m.recorded_date >= @DateFrom
    AND m.recorded_date < @DateToExclusive
    AND epdt.disposition_type = @Status
ORDER BY
    m.recorded_date ASC;"

        Dim dt As New DataTable()

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@OrgCode", orgCode)
                cmd.Parameters.AddWithValue("@DateFrom", dateFrom)
                cmd.Parameters.AddWithValue("@DateToExclusive", dateToExclusive)
                cmd.Parameters.AddWithValue("@Status", dispositionStatus)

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

    Private Sub btnArbiterMailingCount_Click(sender As Object, e As EventArgs) Handles btnArbiterMailingCount.Click

        ' --- Validate required inputs ---
        If String.IsNullOrWhiteSpace(cmbMailingMonth1.Text) OrElse
       String.IsNullOrWhiteSpace(cmbMailingYear1.Text) OrElse
       String.IsNullOrWhiteSpace(cmbMailingMonth2.Text) OrElse
       String.IsNullOrWhiteSpace(cmbMailingYear2.Text) OrElse
       String.IsNullOrWhiteSpace(cmbMailingStatus.Text) Then

            MessageBox.Show("Please select FROM/TO month/year and Status.",
                        "Missing Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim monthFrom As Integer, yearFrom As Integer, monthTo As Integer, yearTo As Integer

        If Not Integer.TryParse(cmbMailingMonth1.Text, monthFrom) OrElse
       Not Integer.TryParse(cmbMailingYear1.Text, yearFrom) OrElse
       Not Integer.TryParse(cmbMailingMonth2.Text, monthTo) OrElse
       Not Integer.TryParse(cmbMailingYear2.Text, yearTo) Then

            MessageBox.Show("Invalid month/year values.",
                        "Invalid Date Values",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        ' --- Validate range ---
        If (yearTo < yearFrom) OrElse (yearTo = yearFrom AndAlso monthTo < monthFrom) Then
            MessageBox.Show("The 'TO' date cannot be earlier than the 'FROM' date.",
                        "Invalid Date Range",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim dateFrom As Date = New Date(yearFrom, monthFrom, 1)
        Dim dateToExclusive As Date = New Date(yearTo, monthTo, 1).AddMonths(1)

        Dim status As String = cmbMailingStatus.Text.Trim()

        ' Optional RAB filter (blank = all)
        Dim orgCode As String = If(cmbMailingRAB.Text, "").Trim()

        Dim sql As String =
"SELECT
    d.org_code AS `RAB`,
    u.user_id AS `ArbiterId`,
    UPPER(CONCAT(u.lname, ', ', u.fname, ' ', IF(u.mname IS NULL OR u.mname = '', '', u.mname))) AS `Arbiter`,
    COUNT(DISTINCT c.docket_id) AS `Arbiter Total`
FROM ects.cases c
JOIN ects.dockets d
    ON d.docket_id = c.docket_id
LEFT JOIN main_nlrc_db.decision_mailing m
    ON m.docket_id = c.docket_id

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
    ON dd.docket_id = c.docket_id

LEFT JOIN ects.param_disposition_types pdt
    ON pdt.disposition_type_id = dd.disposition_type_id

LEFT JOIN ects_core.users u
    ON u.user_id = c.process_by
LEFT JOIN ects_core.user_roles ur
    ON ur.user_id = u.user_id

WHERE
    m.recorded_date >= @DateFrom
    AND m.recorded_date < @DateToExclusive
    AND pdt.disposition_type = @Status
    AND (@OrgCode = '' OR d.org_code = @OrgCode)
    AND c.process_by IS NOT NULL
    AND ur.role_code = 'LABOR_ARBITER'
    AND u.status = 'STATUS_ACTIVE'

GROUP BY
    d.org_code,
    u.user_id, u.lname, u.fname, u.mname

ORDER BY
    d.org_code,
    `Arbiter Total` DESC;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@DateFrom", dateFrom)
                cmd.Parameters.AddWithValue("@DateToExclusive", dateToExclusive)
                cmd.Parameters.AddWithValue("@Status", status)
                cmd.Parameters.AddWithValue("@OrgCode", orgCode)

                Dim dt As New DataTable()
                Using da As New MySqlDataAdapter(cmd)
                    conn.Open()
                    da.Fill(dt)
                End Using

                dvgMailing.DataSource = dt
                dvgMailing.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
                dvgMailing.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading arbiter mailing count: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try

    End Sub

    Private Sub dvgMailing_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dvgMailing.CellClick
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub

        If dvgMailing.Columns(e.ColumnIndex).Name <> "Arbiter Total" Then Exit Sub

        Dim rab As String = dvgMailing.Rows(e.RowIndex).Cells("RAB").Value.ToString()
        Dim arbiterId As Integer = CInt(dvgMailing.Rows(e.RowIndex).Cells("ArbiterId").Value)

        ' reuse the same date range + status as your button
        Dim monthFrom As Integer = CInt(cmbMailingMonth1.Text)
        Dim yearFrom As Integer = CInt(cmbMailingYear1.Text)
        Dim monthTo As Integer = CInt(cmbMailingMonth2.Text)
        Dim yearTo As Integer = CInt(cmbMailingYear2.Text)

        Dim dateFrom As Date = New Date(yearFrom, monthFrom, 1)
        Dim dateToExclusive As Date = New Date(yearTo, monthTo, 1).AddMonths(1)

        Dim status As String = cmbMailingStatus.Text.Trim()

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
    m.received_dateR AS `Received Date Respondent`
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
    AND m.recorded_date < @DateToExclusive
    AND pdt.disposition_type = @Status

ORDER BY
    m.recorded_date ASC;"

        Dim dt As New DataTable()

        Using conn As New MySqlConnection(ms_connection2),
          cmd As New MySqlCommand(sql, conn)

            cmd.Parameters.AddWithValue("@RAB", rab)
            cmd.Parameters.AddWithValue("@ArbiterId", arbiterId)
            cmd.Parameters.AddWithValue("@DateFrom", dateFrom)
            cmd.Parameters.AddWithValue("@DateToExclusive", dateToExclusive)
            cmd.Parameters.AddWithValue("@Status", dispositionStatus)

            Using da As New MySqlDataAdapter(cmd)
                conn.Open()
                da.Fill(dt)
            End Using
        End Using

        Return dt
    End Function

    Private Sub btnDashboard_Click(sender As Object, e As EventArgs) Handles btnLoC.Click
        aTabControl1.SelectedTab = atpLoC
    End Sub
    Private Sub btnSeafarers_Click(sender As Object, e As EventArgs) Handles btnSeafarer.Click
        aTabControl1.SelectedTab = atpSeabasedLandbased
    End Sub
    Private Sub btnSPM_Click(sender As Object, e As EventArgs) Handles btnSPM.Click
        aTabControl1.SelectedTab = atpSalaryPaymentMode
    End Sub
    Private Sub btnConstruction_Click(sender As Object, e As EventArgs) Handles btnConstruction.Click
        aTabControl1.SelectedTab = tpIndustryClass
    End Sub
    Private Sub btnCompany_Click(sender As Object, e As EventArgs) Handles btnRespondentSearch.Click
        aTabControl1.SelectedTab = atpRespondent
    End Sub
    Private Sub btnRABSummary_Click(sender As Object, e As EventArgs) Handles btnRABSummary.Click
        aTabControl1.SelectedTab = atpViwerUsage
    End Sub
    Private Sub btnCaseBreakdown_Click(sender As Object, e As EventArgs) Handles btnCaseBreakdown.Click
        aTabControl1.SelectedTab = atpCaseBreakdown
    End Sub
    Private Sub btnCAA_Click(sender As Object, e As EventArgs) Handles btnCAA.Click
        aTabControl1.SelectedTab = atpDisposition
    End Sub
    Private Sub Button8_Click(sender As Object, e As EventArgs) Handles Button8.Click
        aTabControl1.SelectedTab = atpArbiterRaffleChanges
    End Sub
    Private Sub Button9_Click(sender As Object, e As EventArgs) Handles Button9.Click
        aTabControl1.SelectedTab = atpArbiterRaffleAndTransfer
    End Sub
    Private Sub Button10_Click(sender As Object, e As EventArgs) Handles Button10.Click
        aTabControl1.SelectedTab = atpCaseFilingforRAB
    End Sub
    Private Sub Button11_Click(sender As Object, e As EventArgs) Handles Button11.Click
        aTabControl1.SelectedTab = atpEditsDisposition
    End Sub
    Private Sub Button4_Click(sender As Object, e As EventArgs) Handles btnComplainantSearch.Click
        aTabControl1.SelectedTab = atpComplainant
    End Sub
    Private Sub Button6_Click(sender As Object, e As EventArgs) Handles Button6.Click
        aTabControl1.SelectedTab = atpInternetUsage
    End Sub
    Private Sub Button7_Click(sender As Object, e As EventArgs) Handles Button7.Click
        aTabControl1.SelectedTab = atpLoginDuration
    End Sub
    Private Sub Button4_Click_1(sender As Object, e As EventArgs) Handles Button4.Click
        aTabControl1.SelectedTab = atpWithMailing
    End Sub
    Private Sub Button12_Click(sender As Object, e As EventArgs) Handles Button12.Click
        aTabControl1.SelectedTab = atpCertificateOfFinality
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

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        ' If Panel2 is currently hidden, we are about to show it:
        If Not Panel2.Visible Then
            ' Hide other panels first (keep Panel2)
            HideAllPanelsExcept(Panel2)
            Panel2.Visible = True
        Else
            ' If Panel2 is already visible, clicking again hides it
            Panel2.Visible = False
        End If
    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
        ' If Panel2 is currently hidden, we are about to show it:
        If Not Panel24.Visible Then
            ' Hide other panels first (keep Panel2)
            HideAllPanelsExcept(Panel24)
            Panel24.Visible = True
        Else
            ' If Panel2 is already visible, clicking again hides it
            Panel24.Visible = False
        End If
    End Sub

    Private Sub Button3_Click(sender As Object, e As EventArgs) Handles Button3.Click
        If Not Panel25.Visible Then
            ' Hide other panels first (keep Panel2)
            HideAllPanelsExcept(Panel25)
            Panel25.Visible = True
        Else
            ' If Panel2 is already visible, clicking again hides it
            Panel25.Visible = False
        End If
    End Sub

    Private Sub Button5_Click(sender As Object, e As EventArgs) Handles Button5.Click
        If Not Panel26.Visible Then
            ' Hide other panels first (keep Panel2)
            HideAllPanelsExcept(Panel26)
            Panel26.Visible = True
        Else
            ' If Panel2 is already visible, clicking again hides it
            Panel26.Visible = False
        End If
    End Sub

    Private Class ColMeta
        Public Property Key As String                 ' PivotKey (unique)
        Public Property Display As String             ' Docket Number
        Public Property SortDate As DateTime          ' ColSortDate
        Public Property IsTransfer As Boolean
        Public Property TransferDate As DateTime?
    End Class

End Class
