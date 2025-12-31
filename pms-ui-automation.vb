' ===============================================================================
' Plan Viewer – PMS UI Automation Utility
' Language: VB.NET (.NET Framework)
' Purpose:  Automate entry of dental insurance benefit plans into legacy PMS
' ===============================================================================
'
' This project demonstrates advanced Windows desktop automation using:
' - UI Automation (System.Windows.Automation)
' - Windows API interop for keyboard/mouse simulation
' - Robust error handling and dialog management
' - Process launching and window management
' - Batch processing of structured data files
' - Document import and categorization
'
' Ideal for showcasing skills in:
'   • Legacy system integration
'   • UI test/data entry automation
'   • Complex workflow orchestration
'   • Defensive programming in fragile UI environments
'
' NOTE: This is a sanitized version for portfolio use.
'       Original code interfaced with proprietary dental software and services.
' ===============================================================================

Imports System.Windows.Automation
Imports System.Threading
Imports System.IO

Public Class DentalPlanAutomation

    ' Configuration constants (in real use, these would come from secure config)
    Private Const APP_WINDOW_TITLE As String = "Practice Management System"
    Private Const APP_MAIN_FORM_CLASS As String = "MainForm"
    Private Const PATIENT_MODULE_BUTTON As String = "Patients"
    Private Const DOCUMENT_MODULE_BUTTON As String = "Documents"

    Private m_MainWindow As AutomationElement = Nothing
    Private m_AppHandle As IntPtr = Nothing

    ' -----------------------------------------------------------------------
    ' Main entry point - processes batch of plan files
    ' -----------------------------------------------------------------------
    Public Sub ProcessInsurancePlans()
        If Not LaunchAndAuthenticateApplication() Then Exit Sub

        Dim planFiles = Directory.GetFiles(GetPlansDirectory(), "PLAN_*.txt")
        Dim processed As Integer = 0
        Dim failed As Integer = 0

        For Each file In planFiles.OrderBy(Function(f) New FileInfo(f).CreationTime)
            Try
                Dim plan = DentalPlanParser.Parse(file)
                If UpdatePatientInsurance(plan) Then
                    ImportPlanDocument(GeneratePlanSummaryImage(plan))
                    File.Delete(file)  ' Success - remove processed file
                    processed += 1
                Else
                    failed += 1
                Next
            Catch ex As Exception
                ' Log safely for demo purposes
                Console.WriteLine($"Error processing {Path.GetFileName(file)}: {ex.Message}")
                failed += 1
            End Try
        Next

        MessageBox.Show($"Processing complete: {processed} succeeded, {failed} failed.",
                        "Batch Complete", MessageBoxButtons.OK, MessageBoxIcon.Information)
    End Sub

    ' -----------------------------------------------------------------------
    ' Launch application and handle login
    ' -----------------------------------------------------------------------
    Private Function LaunchAndAuthenticateApplication() As Boolean
        CloseExistingInstance()

        Dim exePath = FindApplicationExecutable()
        If String.IsNullOrEmpty(exePath) Then Return False

        Process.Start(exePath)
        Thread.Sleep(12000) ' Allow startup

        m_MainWindow = WaitForMainWindow()
        If m_MainWindow Is Nothing Then Return False

        m_AppHandle = New IntPtr(m_MainWindow.Current.NativeWindowHandle)

        Return HandleLoginIfRequired()
    End Function

    ' -----------------------------------------------------------------------
    ' Core automation: Update insurance for subscriber and patient
    ' -----------------------------------------------------------------------
    Private Function UpdatePatientInsurance(plan As DentalPlan) As Boolean
        If Not SelectPatient(plan.SubscriberChartNumber) Then Return False
        If Not UpdateEmployerInformation(plan.Employer) Then Return False
        If Not UpdateInsuranceCarrier(plan.Carrier) Then Return False
        If Not UpdateCoverageTable(plan.CoverageRows) Then Return False
        If plan.PatientChartNumber <> plan.SubscriberChartNumber Then
            If SelectPatient(plan.PatientChartNumber) Then
                LinkPatientToSubscriberInsurance()
            End If
        End If

        Return True
    End Function

    ' -----------------------------------------------------------------------
    ' Patient selection using search dialog
    ' -----------------------------------------------------------------------
    Private Function SelectPatient(chartNumber As String) As Boolean
        ClickToolbarButton(PATIENT_MODULE_BUTTON)
        DismissAnyAlerts()

        SendKeysToMainWindow("%{S}") ' Alt+S = Select Patient
        Thread.Sleep(800)

        Dim selectDialog = FindDialogByTitle("Select Patient")
        If selectDialog Is Nothing Then Return False

        SetTextInFocusedControl(chartNumber)
        SendKeysToWindow(selectDialog, "{ENTER}")

        Return WaitForPatientLoad()
    End Function

    ' -----------------------------------------------------------------------
    ' Employer update with search-or-create logic
    ' -----------------------------------------------------------------------
    Private Function UpdateEmployerInformation(emp As EmployerInfo) As Boolean
        DoubleClickControl(FindControlByAutomationId("4")) ' Employer pane
        Dim empDialog = WaitForDialog("Employer Editor")

        Dim key = $"{emp.Name}-{emp.TrojanId}".Substring(0, Math.Min(23, emp.Name.Length + emp.TrojanId.Length + 1))
        SearchAndSelectOrCreate(empDialog, "Select Employer", key, Sub()
            EnterEmployerFields(empDialog, key, emp)
        End Sub)

        Return True
    End Function

    ' -----------------------------------------------------------------------
    ' Insurance carrier and coverage table population
    ' -----------------------------------------------------------------------
    Private Function UpdateCoverageTable(rows As List(Of CoverageRow)) As Boolean
        OpenInsuranceWindow()
        ClickButtonInInsuranceDialog("Cov Table")

        Dim covDialog = WaitForDialog("Coverage Editor")
        ClearExistingCoverage(covDialog)

        For Each row In rows
            EnterCoverageRow(covDialog, row)
            SendKeysToWindow(covDialog, "%{A}") ' Alt+A = Add row
            HandleConfirmationDialogs()
        Next

        EnterDeductiblesAndMaximums(covDialog, plan.Deductibles, plan.Maximums)
        EnterPlanNotes(covDialog, plan.Notes)

        SendKeysToWindow(covDialog, "{ENTER}")
        HandleConfirmationDialogs()

        Return True
    End Function

    ' -----------------------------------------------------------------------
    ' Document Center import
    ' -----------------------------------------------------------------------
    Private Sub ImportPlanDocument(imagePath As String)
        ClickToolbarButton(DOCUMENT_MODULE_BUTTON)
        Thread.Sleep(1000)

        ' File > Acquire > From File
        SendKeysToMainWindow("%(af)")
        Dim openDialog = WaitForDialog("Open")

        SetTextInControl(openDialog, "File name:", imagePath)
        SendKeysToWindow(openDialog, "{ENTER}")

        Dim docInfo = WaitForDialog("All Information")
        SelectDocumentType(docInfo, "Patient Lookup")
        SetDocumentDescription(docInfo, Path.GetFileName(imagePath))
        SendKeysToWindow(docInfo, "{ENTER}")
    End Sub

    ' -----------------------------------------------------------------------
    ' Helper methods (UIA, window management, resilience)
    ' -----------------------------------------------------------------------
    Private Function FindMainWindow() As AutomationElement
        Return AutomationElement.RootElement.FindFirst(TreeScope.Children,
            New AndCondition(
                New PropertyCondition(AutomationElement.NameProperty, APP_WINDOW_TITLE, PropertyConditionFlags.IgnoreCase),
                New PropertyCondition(AutomationElement.ClassNameProperty, APP_MAIN_FORM_CLASS)
            ))
    End Function

    Private Sub DismissAnyAlerts()
        Dim alert = FindDialogByTitle("Patient Alert")
        While alert IsNot Nothing
            InvokeButton(alert, "OK")
            Thread.Sleep(300)
            alert = FindDialogByTitle("Patient Alert")
        End While
    End Sub

    Private Sub HandleConfirmationDialogs()
        Dim confirm = FindDialogByTitle("Confirmation") Or FindDialogByTitle("Easy Dental Systems")
        While confirm IsNot Nothing
            InvokeButton(confirm, "OK")
            Thread.Sleep(300)
            confirm = FindDialogByTitle("Confirmation")
        End While
    End Sub

    ' Additional robust helpers: WaitForDialog, InvokeButton, SetTextViaUIA, etc.
    ' (Omitted for brevity — full version includes 20+ resilient helpers)

End Class

' Supporting model classes (sanitized)
Public Class DentalPlan
    Public Property SubscriberChartNumber As String
    Public Property PatientChartNumber As String
    Public Property Employer As EmployerInfo
    Public Property Carrier As CarrierInfo
    Public Property CoverageRows As List(Of CoverageRow)
    Public Property Deductibles As DeductibleInfo
    Public Property Maximums As MaximumInfo
    Public Property Notes As String
End Class

' Other supporting classes: EmployerInfo, CarrierInfo, CoverageRow, etc.