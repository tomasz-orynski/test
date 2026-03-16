VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsProcesWsadowy"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Option Base 1

Public Event CzyMoznaUruchomic(ByRef aZezwolenie As Boolean)
Public Event Uruchomienie()
Public Event ZakonczenieWeryfikacja(ByRef aWynikWeryfikacji As Boolean)
Public Event ZakonczeniePoprawne()
Public Event ZakonczenieBledne(ByVal aKodWyjscia As Long, ByRef aAutomatycznaRejestracjaBledu As Boolean)

Private Const STILL_ACTIVE = &H103
Private Const PROCESS_QUERY_INFORMATION = &H400
Private Const PROCESS_TERMINATE = &H1

Private Type STARTUPINFO
   cb As Long
   lpReserved As String
   lpDesktop As String
   lpTitle As String
   dwX As Long
   dwY As Long
   dwXSize As Long
   dwYSize As Long
   dwXCountChars As Long
   dwYCountChars As Long
   dwFillAttribute As Long
   dwFlags As Long
   wShowWindow As Integer
   cbReserved2 As Integer
   lpReserved2 As Long
   hStdInput As Long
   hStdOutput As Long
   hStdError As Long
End Type

Private Type PROCESS_INFORMATION
   hProcess As Long
   hThread As Long
   dwProcessID As Long
   dwThreadID As Long
End Type

Private Declare Function CreateProcessA Lib "kernel32" ( _
         ByVal lpApplicationName As Long, ByVal lpCommandLine As String, ByVal _
         lpProcessAttributes As Long, ByVal lpThreadAttributes As Long, _
         ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, _
         ByVal lpEnvironment As Long, ByVal lpCurrentDirectory As String, _
         lpStartupInfo As STARTUPINFO, lpProcessInformation As _
         PROCESS_INFORMATION) As Long

Private mProcesInfo As PROCESS_INFORMATION
Private mElementPostepu As Long
Private mProgram As String
Private mParametry As String


Private Sub Class_Initialize()
DEBUG_CALLOBJMETHOD objName, "Class_Initialize"

    WSPIntrEx.kernel32.RtlZeroMemory mProcesInfo, Len(mProcesInfo)
    Set mKolekcjaDanych = New Scripting.Dictionary
End Sub

Private Sub Class_Terminate()
DEBUG_CALLOBJMETHOD objName, "Class_Terminate"

    Set mKolekcjaDanych = Nothing
    With mProcesInfo
        If .hProcess <> 0 Then
            If WSPIntrEx.kernel32.WaitForSingleObject(.hProcess, 0) <> 0 Then
                WSPIntrEx.kernel32.TerminateProcess .hProcess, 0
            End If
        End If
    
        If .hThread <> 0 Then WSPIntrEx.kernel32.CloseHandle .hThread
        If .hProcess <> 0 Then WSPIntrEx.kernel32.CloseHandle .hProcess
    End With
End Sub


Friend Property Get Uchwyt() As Long
    Uchwyt = mProcesInfo.hProcess
End Property

Public Property Get KodWyjscia() As Long
Dim pExitCode As Long

    WSPIntrEx.kernel32.GetExitCodeProcess mProcesInfo.hProcess, pExitCode
    KodWyjscia = pExitCode
End Property

Public Property Get CzyAktywny() As Boolean
    CzyAktywny = KodWyjscia = STILL_ACTIVE
End Property

Friend Property Get CzyBledny() As Boolean
Dim pKodWyjscia As Long

    CzyBledny = False
    Select Case mProcesInfo.dwProcessID
    Case 0 'Nie uruchomiony jeszcze
    Case -1 'Nie powiod³o siê uruchomienie
        CzyBledny = True
    Case Else
        pKodWyjscia = KodWyjscia
        CzyBledny = (pKodWyjscia <> STILL_ACTIVE) And pKodWyjscia > 0
    End Select
End Property

Friend Property Get CzyZakonczony() As Boolean
    CzyZakonczony = False
    If mProcesInfo.dwProcessID > 0 Then
        CzyZakonczony = Not CzyAktywny
    End If
End Property

Public Sub CzekajNaZakonczenie(Optional ByRef aZadaniePrzerwania As Boolean = False)
DEBUG_CALLOBJMETHOD objName, "CzekajNaZakonczenie"
On Error GoTo obslugaBledu
    
    Do While CzyAktywny
        If aZadaniePrzerwania Then Exit Sub
        DoEvents
        WSPIntrEx.kernel32.Sleep 100
    Loop
    Exit Sub
    
obslugaBledu:
    modObslugaBledu.ObsluzBlad objName & ".CzekajNaZakonczenie", Err
End Sub

Friend Sub Wykonaj(ByRef aFormatkaPostepu As clsFormatkaPostepu)
'DEBUG_CALLOBJMETHOD objName, "Wykonaj"
On Error GoTo obslugaBledu

    If mProcesInfo.dwProcessID = 0 Then
        Uruchom aFormatkaPostepu
    Else
        If mProcesInfo.dwProcessID <= 0 Then Exit Sub
        If mElementPostepu = 0 Then Exit Sub
        
        Sledz aFormatkaPostepu
    End If
    Exit Sub
    
obslugaBledu:
    aFormatkaPostepu.ObsluzBladSystemowy Err
End Sub


Private Sub UruchomProces(ByRef aProg As String)
DEBUG_CALLOBJMETHOD objName, "UruchomProces", aProg
On Error GoTo obslugaBledu
Dim pStartupInfo As STARTUPINFO
Dim pBlad As Long
Dim pKatalog As String

    pStartupInfo.cb = Len(pStartupInfo)
    pStartupInfo.dwFlags = 1
    pStartupInfo.wShowWindow = 0
    
    pKatalog = vbNullString
    If mKolekcjaDanych.Exists("TEMPDIR") Then
        pKatalog = mKolekcjaDanych.Item("TEMPDIR").Sciezka
    End If
    
    If CreateProcessA( _
        0, _
        aProg, _
        0, 0, 0, 0, 0, _
        pKatalog, _
        pStartupInfo, mProcesInfo) _
    Then
        DEBUG_MSG "### UruchomProces #(" & mProcesInfo.dwProcessID & "," & mProcesInfo.dwThreadID & ")"
    Else
        pBlad = WSPIntrEx.kernel32.GetLastError
        modObslugaBledu.ZglosBlad objName & ".UruchomProces", "Nie powiod³o siê uruchomienie procesu <" & aProg & ">. Wyst¹pi³ b³¹d systemowy <#" & pBlad & ">."
    End If
    Exit Sub
    
obslugaBledu:
    modObslugaBledu.ObsluzBlad objName & ".UruchomProces", Err
End Sub

Private Sub Sledz(ByRef aFormatkaPostepu As clsFormatkaPostepu)
DEBUG_CALLOBJMETHOD objName, "Sledz"
On Error GoTo obslugaBledu
Dim pKodWyjscia As Long
Dim pAutomatycznaRejestracjaBledu As Boolean
Dim pBlad As String
Dim pKatalog As clsKatalogTymczasowy
Dim pWynikWeryfikacji As Boolean

    pKodWyjscia = KodWyjscia
    Select Case pKodWyjscia
    Case STILL_ACTIVE
    Case 0
        pWynikWeryfikacji = True
        RaiseEvent ZakonczenieWeryfikacja(pWynikWeryfikacji)
        If pWynikWeryfikacji Then
            RaiseEvent ZakonczeniePoprawne
            aFormatkaPostepu.ZakonczWykonywanieElementu mElementPostepu
        Else
            RaiseEvent ZakonczenieBledne(0, False)
            aFormatkaPostepu.PrzerwijWykonywanieElementu mElementPostepu
        End If
        mElementPostepu = 0
    Case Else
        pAutomatycznaRejestracjaBledu = True
        RaiseEvent ZakonczenieBledne(pKodWyjscia, pAutomatycznaRejestracjaBledu)
        aFormatkaPostepu.PrzerwijWykonywanieElementu mElementPostepu
        If pAutomatycznaRejestracjaBledu Then
            pBlad = "Proces """ & mProgram & """ zakoñczy³ siê z b³êdem <#" & pKodWyjscia & ">."
            If mKolekcjaDanych.Exists("TEMPDIR") Then
                Set pKatalog = mKolekcjaDanych.Item("TEMPDIR")
                pBlad = pBlad & vbCrLf & "Œcie¿ka do katalogu roboczego procesu to """ & pKatalog.Sciezka & """."
            End If
            aFormatkaPostepu.DodajKomunikat WSPKomp.TypKomunikatu.Blad, "B³¹d systemowy.", pBlad
        End If
        mElementPostepu = 0
    End Select
    Exit Sub
    
obslugaBledu:
    modObslugaBledu.ObsluzBlad objName & ".Sledz", Err
End Sub
