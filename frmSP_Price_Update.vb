'€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€
' Guanzon Software Engineering Group

' Guanzon Group of Companies


' Perez Blvd., Dagupan City
'
'    SP Price Update Utility
'
' Copyright 2013 and Beyond
' All Rights Reserved
' ºººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººº
' €  All  rights reserved. No part of this  software  €€  This Software is Owned by        €
' €  may be reproduced or transmitted in any form or  €€                                   €
' €  by   any   means,  electronic   or  mechanical,  €€    GUANZON MERCHANDISING CORP.    €
' €  including recording, or by information  storage  €€     Guanzon Bldg. Perez Blvd.     €
' €  and  retrieval  systems, without  prior written  €€           Dagupan City            €
' €  from the author.                                 €€  Tel No. 522-1085 ; 522-9275      €
' ºººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººººº
'
' ==========================================================================================
'  Mac [ 08/22/2013 09:05 am ]
'      Start this object
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'   How to use:
'       - place the file on D:\SP Price Update (e.g. D:\SP Price Update\sample.xlsx)
'       - Important columns: Part_Number; Purchase_Price; New_SRP
'       - Column conversions:
'           Part_Number - sBarrCode
'           Purchase_Price - nPurPrice; honda=0.69 
'           New_SRP - nSelPrice
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'   Utility functions:
'       - Update the Spareparts table
'       - Create price update history on SP_Price_History
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'  Mac [ 09/26/2013 09:45 am ]
'      Added condition: 
'       - not to update the part's price if it remains unchanged  on the given price update.
'       - if no record, add the part in our database.
'€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€€


Option Explicit On

Imports ggcAppDriver
Imports Microsoft.Office.Interop
Imports Microsoft.Office.Interop.Excel
Imports System.IO

Public Class frmSP_Price_Update
    Const pxeModuleName As String = "frmSP_Price_Update"
    Const pxeSource As String = "D:\SP Price Update"

    Private p_sFile As String = ""
    Private p_dUpdt As Date = "#1900-01-01#"
    Private p_bOnProcess As Boolean = False

    Public p_oApp As New GRider("spWIMS")
    Private p_oDT As System.Data.DataTable
    Private p_oExcel As Object = Nothing
    Private p_oBook As Object = Nothing
    Private p_oSheet As Object = Nothing

    Private Function OpenWorkBook() As Boolean
        If p_sFile = "" Then
            MsgBox("Invalid filename detected.", vbCritical, "Warning")
            Return False
        End If

        If Not File.Exists(p_sFile) Then
            MsgBox("File does not exist.", vbCritical, "Warning")
            Return False
        End If

        Try
            p_oExcel = CreateObject("Excel.Application")
            p_oBook = p_oExcel.Workbooks.Open(p_sFile)
            p_oSheet = p_oBook.Worksheets(1)
            Debug.Print("Excel File Opened.")

            Dim loRange As Excel.Range = p_oSheet.UsedRange
            Dim Obj As Object

            p_oDT = New System.Data.DataTable

            With p_oDT
                For cCnt = 1 To loRange.Columns.Count
                    Obj = CType(loRange.Cells(1, cCnt), Excel.Range)
                    Debug.Print(Obj.value)
                    .Columns.Add(Obj.value, GetType(String))
                Next
            End With

            Dim loDR As System.Data.DataRow

            For rCnt = 2 To loRange.Rows.Count
                loDR = p_oDT.NewRow

                For cCnt = 1 To loRange.Columns.Count
                    Obj = CType(loRange.Cells(rCnt, cCnt), Excel.Range)
                    Debug.Print(Obj.value)
                    loDR(cCnt - 1) = Obj.value
                Next
                Debug.Print(rCnt)
                p_oDT.Rows.Add(loDR)
            Next

            p_oBook.Close()
            p_oExcel.Quit()

            releaseObject(p_oExcel)
            releaseObject(p_oBook)
            releaseObject(p_oExcel)
        Catch ex As Exception
            MsgBox(ex.Message, vbCritical, pxeModuleName)
            releaseObject(p_oExcel)
            releaseObject(p_oBook)
            releaseObject(p_oExcel)

            Return False
        End Try

        Return True
    End Function

    Private Sub releaseObject(ByVal obj As Object)
        Try
            System.Runtime.InteropServices.Marshal.ReleaseComObject(obj)
            obj = Nothing
        Catch ex As Exception
            obj = Nothing
        Finally
            GC.Collect()
        End Try
    End Sub

    Private Sub TextBox1_Validated(ByVal sender As Object, ByVal e As System.EventArgs) Handles TextBox1.Validated
        p_sFile = Path.Combine(pxeSource, Trim(TextBox1.Text))
    End Sub

    Private Sub Button1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button1.Click
        If p_bOnProcess Then Exit Sub

        p_bOnProcess = True
        If Not OpenWorkBook() Then
            MsgBox("Unable to open file.", vbCritical, "Warning")
        Else
            tssUpdate.Text = "0 of " & p_oDT.Rows.Count
            MsgBox("Data retrieve successful.")
        End If

        p_bOnProcess = False
    End Sub

    Private Sub Button2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button2.Click
        If p_bOnProcess Then Exit Sub

        p_bOnProcess = True
        If IsNothing(p_oDT) Then
            MsgBox("Data not retrieved.", MsgBoxStyle.Critical, "Warning")
            p_bOnProcess = False
            Exit Sub
        End If

        If p_dUpdt = "#1900-01-01#" Then
            MsgBox("Invalid date detected.", MsgBoxStyle.Critical, "Warning")
            Exit Sub
        End If

        Dim lsPartNo As String = ""
        Dim lnPPrice As Double = 0.0
        Dim lnNewSRP As Double = 0.0

        With p_oDT
            For lnCtr As Integer = 0 To .Rows.Count - 1
                'begin transaction
                p_oApp.BeginTransaction()

                lsPartNo = .Rows(lnCtr)("Part_Number")
                lnPPrice = Math.Round(CDbl(IFNull(.Rows(lnCtr)("Purchase_Price"), 0)), 2) '* 0.69
                lnNewSRP = Math.Round(CDbl(IFNull(.Rows(lnCtr)("Selling_Price"), 0)), 2)

                Debug.Print(lsPartNo & ", " & lnPPrice & ", " & lnNewSRP)
                TextBox3.Text = lsPartNo
                TextBox4.Text = lnPPrice
                TextBox5.Text = lnNewSRP

                tssUpdate.Text = lnCtr + 1 & " of " & .Rows.Count
                If Not doUpdate(lsPartNo, lnPPrice, lnNewSRP) Then
                    LogData(lsPartNo & " - Price Not Changed",
                        Path.GetDirectoryName(p_sFile),
                        Path.GetFileNameWithoutExtension(p_sFile) & ".txt", True)

                    MsgBox("Unable to update " & lsPartNo, vbCritical, "Warning")
                End If

                'no error so commit transaction
                p_oApp.CommitTransaction()
            Next
        End With

        p_oDT = Nothing

        MsgBox("Update Done.", vbInformation, "Success")
        p_bOnProcess = False
    End Sub

    Private Function doUpdate(ByVal lsPartNo As String, _
                              ByVal lnPPrice As Double, _
                              ByVal lnNewSRP As Double, _
                              Optional ByVal lsDscrpt As String = "") As Boolean

        Dim lsSQL As String
        lsSQL = "SELECT" &
                    "  sPartsIDx" &
                    ", sBarrcode" &
                    ", nPurPrice" &
                    ", nSelPrice" &
                    ", dCostDate" &
                " FROM Spareparts" &
                " WHERE sBarrcode LIKE " & strParm(lsPartNo) &
                    " AND sBrandIDx = 'M0W1002'"

        Dim loDT As System.Data.DataTable
        loDT = New System.Data.DataTable
        loDT = p_oApp.ExecuteQuery(lsSQL)

        With loDT
            If .Rows.Count <> 1 Then
                If .Rows.Count = 0 Then
                    LogData(lsPartNo & "(" & .Rows.Count & ")" & " - No Record Found",
                            Path.GetDirectoryName(p_sFile),
                            Path.GetFileNameWithoutExtension(p_sFile) & ".txt", True)
                Else
                    LogData(lsPartNo & "(" & .Rows.Count & ")" & " - Multiple Records Found",
                            Path.GetDirectoryName(p_sFile),
                            Path.GetFileNameWithoutExtension(p_sFile) & ".txt", True)
                End If
            Else
                'mac 20251218 0407pm
                '   uncomment this by default
                ''09.26.2013
                If .Rows(0)("nSelPrice") = lnNewSRP And .Rows(0)("nPurPrice") = lnPPrice Then
                    'selling price is unchanged. do not update.
                    LogData(lsPartNo & "(" & .Rows.Count & ")" & " - Selling price was current",
                        Path.GetDirectoryName(p_sFile),
                        Path.GetFileNameWithoutExtension(p_sFile) & ".txt", True)

                    GoTo endProc
                End If

                Dim lnRow As Integer

                'check if exist in SP_Price_History
                lsSQL = "SELECT * FROM SP_Price_History" &
                            " WHERE sPartsIDx = " & strParm(.Rows(0)("sPartsIDx")) &
                                " AND dPricexxx = " & dateParm(IFNull(.Rows(0)("dCostDate"), "#1900-01-01#"))

                Dim loDT2 As System.Data.DataTable
                loDT2 = New System.Data.DataTable
                loDT2 = p_oApp.ExecuteQuery(lsSQL)

                Debug.Print(lsSQL)
                If loDT2.Rows.Count = 0 Then
                    lsSQL = "INSERT INTO SP_Price_History" &
                        " SET sPartsIDx = " & strParm(.Rows(0)("sPartsIDx")) &
                            ", dPricexxx = " & dateParm(IFNull(.Rows(0)("dCostDate"), "#1900-01-01#")) &
                            ", nPurPrice = " & .Rows(0)("nPurPrice") &
                            ", nSelPrice = " & .Rows(0)("nSelPrice") &
                            ", sModified = " & strParm(p_oApp.UserID) &
                            ", dModified = " & datetimeParm(p_oApp.SysDate)
                Else
                    lsSQL = "UPDATE  SP_Price_History" &
                                " SET sPartsIDx = " & strParm(.Rows(0)("sPartsIDx")) &
                                ", dPricexxx = " & dateParm(IFNull(.Rows(0)("dCostDate"), "#1900-01-01#")) &
                                ", nPurPrice = " & .Rows(0)("nPurPrice") &
                                ", nSelPrice = " & .Rows(0)("nSelPrice") &
                                ", sModified = " & strParm(p_oApp.UserID) &
                                ", dModified = " & datetimeParm(p_oApp.SysDate) &
                            " WHERE sPartsIDx = " & strParm(.Rows(0)("sPartsIDx")) &
                                " AND dPricexxx = " & dateParm(IFNull(.Rows(0)("dCostDate"), "#1900-01-01#"))
                End If
                loDT2 = Nothing
                Debug.Print(lsSQL)
                lnRow = p_oApp.Execute(lsSQL, "SP_Price_History")
                If lnRow <> 1 Then GoTo endWithRoll

                lsSQL = "UPDATE Spareparts" &
                            " SET nPurPrice = " & lnPPrice &
                                ", dCostDate =  " & dateParm(p_dUpdt) &
                                ", nSelPrice = " & lnNewSRP &
                                ", sModified =" & strParm(p_oApp.UserID) &
                                ", dModified = " & datetimeParm(p_oApp.SysDate) &
                        " WHERE sPartsIDx = " & strParm(.Rows(0)("sPartsIDx"))

                'lsSQL = "UPDATE Spareparts" & _
                '            " SET nSelPrice = " & lnNewSRP & _
                '                ", sModified =" & strParm(p_oApp.UserID) & _
                '                ", dModified = " & datetimeParm(p_oApp.SysDate) & _
                '        " WHERE sPartsIDx = " & strParm(.Rows(0)("sPartsIDx"))

                Debug.Print(lsSQL)
                lnRow = p_oApp.Execute(lsSQL, "Spareparts")
                If lnRow <> 1 Then GoTo endWithRoll

                LogData(lsPartNo & "(" & .Rows.Count & ")" & " - Price Changed",
                        Path.GetDirectoryName(p_sFile),
                        Path.GetFileNameWithoutExtension(p_sFile) & ".txt", True)
            End If
        End With

endProc:
        loDT = Nothing
        Return True
endWithRoll:
        loDT = Nothing
        p_oApp.RollBackTransaction()
        Return False
    End Function

    Private Function isExisting(ByVal lsPartNo As String, ByVal lsModelNme As String, ByRef lsModelID As String) As Boolean
        Dim lsSQL As String
        lsSQL = "SELECT" &
                    "  sPartsIDx" &
                    ", sBarrcode" &
                    ", nPurPrice" &
                    ", nSelPrice" &
                    ", dCostDate" &
                " FROM Spareparts" &
                " WHERE sBarrcode = " & strParm(lsPartNo)

        Dim loDT As System.Data.DataTable
        loDT = New System.Data.DataTable
        loDT = p_oApp.ExecuteQuery(lsSQL)

        If loDT.Rows.Count = 0 Then
            lsSQL = "SELECT sModelIDx FROM SP_Model WHERE sModelNme = " & strParm(Trim(lsModelNme))
            loDT = p_oApp.ExecuteQuery(lsSQL)

            If loDT.Rows.Count = 1 Then
                lsModelID = loDT.Rows(0)(0)
            Else
                lsModelID = ""
            End If

            Return False
        End If

        Return True
    End Function

    Private Function isExisting(ByVal lsPartNo As String) As Boolean
        Dim lsSQL As String
        lsSQL = "SELECT" &
                    "  sPartsIDx" &
                    ", sBarrcode" &
                    ", nPurPrice" &
                    ", nSelPrice" &
                    ", dCostDate" &
                " FROM Spareparts" &
                " WHERE sBarrcode = " & strParm(lsPartNo)

        Dim loDT As System.Data.DataTable
        loDT = New System.Data.DataTable
        loDT = p_oApp.ExecuteQuery(lsSQL)

        If loDT.Rows.Count = 0 Then
            Return False
        End If

        Return True
    End Function

    Private Function isExistingDash(ByVal lsPartNo As String) As Boolean
        Dim lsSQL As String
        lsSQL = "SELECT" &
                    "  sPartsIDx" &
                    ", sBarrcode" &
                    ", nPurPrice" &
                    ", nSelPrice" &
                    ", dCostDate" &
                " FROM Spareparts" &
                " WHERE sBarrcode = " & strParm(Replace(lsPartNo, "-", "")) &
                    " AND sBrandIDx = 'M0W1002'"

        Dim loDT As System.Data.DataTable
        loDT = New System.Data.DataTable
        loDT = p_oApp.ExecuteQuery(lsSQL)

        If loDT.Rows.Count = 0 Then
            LogData(lsPartNo & vbTab & "Dont Exist.",
        Path.GetDirectoryName(p_sFile),
        Path.GetFileNameWithoutExtension(p_sFile) & ".txt", True)
            Return False
        End If

        LogData(lsPartNo & vbTab & "Exists" & vbTab & loDT.Rows.Count,
        Path.GetDirectoryName(p_sFile),
        Path.GetFileNameWithoutExtension(p_sFile) & ".txt", True)

        If loDT.Rows.Count = 1 Then
            'If loDT.Rows(0)("sBarrCode") <> lsPartNo Then
            '    lsSQL = "UPDATE IGNORE Spareparts" & _
            '            " SET sBarrCode = " & strParm(lsPartNo) & _
            '                ", sPartNoxx = " & strParm(lsPartNo) & _
            '                ", sModified = " & strParm(p_oApp.UserID) & _
            '                ", dModified = " & dateParm(p_oApp.SysDate) & _
            '            " WHERE sBarrcode = " & strParm(loDT.Rows(0)("sBarrcode")) & _
            '                " AND sBrandIDx = 'M0W1002'"

            '    p_oApp.BeginTransaction()
            '    p_oApp.Execute(lsSQL, "Spareparts")
            '    p_oApp.CommitTransaction()
            'End If

            'LogData(lsPartNo & vbTab & "Updated", _
            'Path.GetDirectoryName(p_sFile), _
            'Path.GetFileNameWithoutExtension(p_sFile) & ".txt", True)
            'Return True
        End If
        Return False
    End Function

    Private Function getCategory(ByVal lsCategrNm As String) As String
        Dim lsSQL As String
        lsSQL = "SELECT" &
                    "  sCategrID" &
                    ", sCategrNm" &
                " FROM Category" &
                " WHERE cRecdStat = '1'" &
                " AND sCategrNm LIKE " & strParm(lsCategrNm & "%")

        Dim loDT As System.Data.DataTable
        loDT = New System.Data.DataTable
        loDT = p_oApp.ExecuteQuery(lsSQL)

        If loDT.Rows.Count <> 1 Then
            Return ""
        End If

        Return loDT(0)("sCategrID")
    End Function

    Private Function getForm(ByVal lsFormName As String) As String
        Dim lsSQL As String
        lsSQL = "SELECT" &
                    "  sFormIDxx" &
                    ", sFormName" &
                " FROM Form" &
                " WHERE cRecdStat = '1'" &
                " AND sFormName LIKE " & strParm(lsFormName & "%")

        Dim loDT As System.Data.DataTable
        loDT = New System.Data.DataTable
        loDT = p_oApp.ExecuteQuery(lsSQL)

        If loDT.Rows.Count <> 1 Then
            Return ""
        End If

        Return loDT(0)("sFormIDxx")
    End Function

    Private Function getMeasure(ByVal lsMeasurNm As String) As String
        Dim lsSQL As String
        lsSQL = "SELECT" &
                    "  sMeasurID" &
                    ", sMeasurNm" &
                " FROM Measure" &
                " WHERE cRecdStat = '1'" &
                " AND sMeasurNm LIKE " & strParm(lsMeasurNm & "%")

        Dim loDT As System.Data.DataTable
        loDT = New System.Data.DataTable
        loDT = p_oApp.ExecuteQuery(lsSQL)

        If loDT.Rows.Count <> 1 Then
            Return ""
        End If

        Return loDT(0)("sMeasurID")
    End Function

    Private Function getWarehouse(ByVal lsWHouseNm As String) As String
        Dim lsSQL As String
        lsSQL = "SELECT" &
                    "  sWHouseID" &
                    ", sWHouseNm" &
                " FROM Warehouse" &
                " WHERE cRecdStat = '1'" &
                " AND sWHouseNm LIKE " & strParm(lsWHouseNm & "%")

        Dim loDT As System.Data.DataTable
        loDT = New System.Data.DataTable
        loDT = p_oApp.ExecuteQuery(lsSQL)

        If loDT.Rows.Count <> 1 Then
            Return ""
        End If

        Return loDT(0)("sWHouseID")
    End Function

    Private Function getSection(ByVal lsSectnNme As String) As String
        Dim lsSQL As String
        lsSQL = "SELECT" &
                    "  sSectnIDx" &
                    ", sSectnNme" &
                " FROM Section" &
                " WHERE cRecdStat = '1'" &
                " AND sSectnNme = " & strParm(lsSectnNme)

        Dim loDT As System.Data.DataTable
        loDT = New System.Data.DataTable
        loDT = p_oApp.ExecuteQuery(lsSQL)

        If loDT.Rows.Count <> 1 Then
            Return ""
        End If

        Return loDT(0)("sSectnIDx")
    End Function

    Private Sub frmSP_Price_Update_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        If Not p_oApp.LoadEnv() Then
            MsgBox("Unable to load configuration file!")
            Me.Close()
        End If

        If Not p_oApp.LogUser("M001230011") Then
            MsgBox("User unable to log!")
            Me.Close()
        End If
    End Sub

    Private Sub LogData(ByVal strData As String, ByVal dir As String, ByVal path As String, ByVal append As Boolean)
        'Check directory first
        If Not (System.IO.Directory.Exists(dir)) Then
            System.IO.Directory.CreateDirectory(dir)
        End If

        Dim objReader As System.IO.StreamWriter
        Try
            objReader = New System.IO.StreamWriter(System.IO.Path.Combine(dir, path), append)
            objReader.Write("Time: " & Now() & " Part Number: " & vbTab & strData & vbCrLf)
            'objReader.WriteLine(vbCrLf) 'uncomment for blank line between entries
            objReader.Close()
        Catch Ex As Exception
            Throw New Exception(Ex.Message)
        End Try
    End Sub

    Private Sub TextBox2_Validated(ByVal sender As Object, ByVal e As System.EventArgs) Handles TextBox2.Validated
        If IsDate(TextBox2.Text) Then
            p_dUpdt = CDate(TextBox2.Text)
            MsgBox(Format(p_dUpdt, "yyyy-MM-dd"))
            TextBox2.Text = p_dUpdt
        End If
    End Sub

    Private Sub Button3_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button3.Click
        If p_bOnProcess Then Exit Sub

        p_bOnProcess = True
        If IsNothing(p_oDT) Then
            MsgBox("Data not retrieved.", MsgBoxStyle.Critical, "Warning")
            p_bOnProcess = False
            Exit Sub
        End If

        With p_oDT
            Dim lsSQL As String
            Dim lsModel As String
            Dim lnRow As Integer


            For lnCtr As Integer = 0 To .Rows.Count - 1
                'If Not isExistingDash(.Rows(lnCtr)("Part_Number")) Then
                'End If

                If IFNull(.Rows(lnCtr)("SS_Part_Number")) <> "" Then
                    Call supercede(.Rows(lnCtr)("Part_Number"), .Rows(lnCtr)("SS_Part_Number"))
                End If

                If Not isExisting(.Rows(lnCtr)("Part_Number")) Then
                    LogData(.Rows(lnCtr)("Part_Number") & " - No Record Found",
                    Path.GetDirectoryName(p_sFile),
                    Path.GetFileNameWithoutExtension(p_sFile) & ".txt", True)

                    'If lsModel = "" Then GoTo nextrec
                    lsSQL = .Rows(lnCtr)("Part_Number")
                    If Len(lsSQL) > 16 Then lsSQL = Replace(lsSQL, "-", "")

                    lsSQL = "INSERT INTO Spareparts" &
                                " SET sPartsIDx = " & strParm(GetNextCode("Spareparts", "sPartsIDx", True, p_oApp.Connection, True, p_oApp.BranchCode)) &
                                      ", sBarrcode = " & strParm(.Rows(lnCtr)("Part_Number")) &
                                      ", sDescript = " & strParm(Strings.Left(Trim(.Rows(lnCtr)("Description")), 50)) &
                                      ", sBriefDsc = " & strParm(Strings.Left(Trim(.Rows(lnCtr)("Description")), 20)) &
                                      ", sSupplier = ''" &
                                      ", sBrandIDx = 'M0W1002'" &
                                      ", sModelIDx = ''" &
                                      ", sMadeIDxx = ''" &
                                      ", sColorIDx = ''" &
                                      ", sCategIDx = ''" &
                                      ", sFormIDxx = ''" &
                                      ", sSizeIDxx = ''" &
                                      ", sMeasurID = ''" &
                                      ", sPartNoxx = " & strParm(lsSQL) &
                                      ", cPartType = '1'" &
                                      ", nPurPrice = " & CDbl(.Rows(lnCtr)("Purchase_Price")) &
                                      ", nSelPrice = " & CDbl(.Rows(lnCtr)("Selling_Price")) &
                                      ", nSMaxDisc = 0" &
                                      ", nMMaxDisc = 0" &
                                      ", nDelrDisc = 0" &
                                      ", nLastPurc = 0" & CDbl(.Rows(lnCtr)("Purchase_Price")) &
                                      ", dCostDate = " & dateParm(p_dUpdt) &
                                      ", nAvePurcx = 0" &
                                      ", cReplacex = NULL" &
                                      ", sReplacID = ''" &
                                      ", sModified = " & strParm(p_oApp.UserID) +
                                      ", dModified = " & dateParm(p_oApp.getSysDate)


                    'lsSQL = "INSERT INTO Spareparts" & _
                    '            " SET sPartsIDx = " & strParm(GetNextCode("Spareparts", "sPartsIDx", True, p_oApp.Connection, True, p_oApp.BranchCode)) & _
                    '                  ", sBarrcode = " & strParm(.Rows(lnCtr)("Part_Number")) & _
                    '                  ", sDescript = " & strParm(Trim(.Rows(lnCtr)("Description"))) & _
                    '                  ", sBriefDsc = " & strParm(Strings.Left(Trim(.Rows(lnCtr)("Description")), 25)) & _
                    '                  ", sSupplier = ''" & _
                    '                  ", sBrandIDx = 'M0W1002'" & _
                    '                  ", sModelIDx = ''" & _
                    '                  ", sMadeIDxx = ''" & _
                    '                  ", sColorIDx = ''" & _
                    '                  ", sCategIDx = ''" & _
                    '                  ", sFormIDxx = ''" & _
                    '                  ", sSizeIDxx = ''" & _
                    '                  ", sMeasurID = ''" & _
                    '                  ", sPartNoxx = " & strParm(lsSQL) & _
                    '                  ", cPartType = '1'" & _
                    '                  ", nSelPrice = " & CDbl(.Rows(lnCtr)("Selling_Price")) & _
                    '                  ", nSMaxDisc = 0" & _
                    '                  ", nMMaxDisc = 0" & _
                    '                  ", nDelrDisc = 0" & _
                    '                  ", dCostDate = " & dateParm(p_dUpdt) & _
                    '                  ", nAvePurcx = 0" & _
                    '                  ", cReplacex = NULL" & _
                    '                  ", sReplacID = ''"

                    Debug.Print(lsSQL)
                    p_oApp.BeginTransaction()
                    lnRow = p_oApp.Execute(lsSQL, "Spareparts")
                    If lnRow <> 1 Then GoTo endWithRoll
                    p_oApp.CommitTransaction()

                    LogData(.Rows(lnCtr)("Part_Number") & " - Enrty was created.", _
                    Path.GetDirectoryName(p_sFile), _
                    Path.GetFileNameWithoutExtension(p_sFile) & ".txt", True)
nextrec:
                End If
            Next
        End With

        p_oDT = Nothing

        MsgBox("Checking Done.", vbInformation, "Success")
        p_bOnProcess = False

endProc:
        Exit Sub
endWithRoll:
        p_oApp.RollBackTransaction()
    End Sub

    Private Sub supercede(ByVal lsPartNoxx As String, _
                                ByVal lsSSPartNo As String)

        'If p_bOnProcess Then Exit Sub

        p_bOnProcess = True
        If IsNothing(p_oDT) Then
            MsgBox("Data not retrieved.", MsgBoxStyle.Critical, "Warning")
            p_bOnProcess = False
            Exit Sub
        End If

        Dim lsSQL As String
        'check if part exists
        lsSQL = "SELECT * FROM Spareparts" & _
                " WHERE sBarrCode = " & strParm(lsPartNoxx) & _
                    " AND sReplacID = ''"


        Dim loDT As System.Data.DataTable
        loDT = New System.Data.DataTable
        loDT = p_oApp.ExecuteQuery(lsSQL)

        Dim lnRow As Integer
        If loDT.Rows.Count = 1 Then
            'check if the superceded part exists
            lsSQL = "SELECT * FROM Spareparts" & _
                    " WHERE sBarrCode = " & strParm(lsSSPartNo)

            loDT = New System.Data.DataTable
            loDT = p_oApp.ExecuteQuery(lsSQL)

            If loDT.Rows.Count <> 0 Then
                lsSQL = "UPDATE Spareparts" & _
                        " SET sReplacID = " & strParm(lsSSPartNo) & _
                    " WHERE sBarrCode = " & strParm(lsPartNoxx)

                p_oApp.BeginTransaction()
                Debug.Print(lsSQL)
                lnRow = p_oApp.Execute(lsSQL, "Spareparts")
                If lnRow <> 1 Then GoTo endwithroll
                p_oApp.CommitTransaction()

                LogData(lsPartNoxx & " supercedes " & lsSSPartNo & "; Record Updated", _
                Path.GetDirectoryName(p_sFile), _
                Path.GetFileNameWithoutExtension(p_sFile) & ".txt", True)
            ElseIf loDT.Rows.Count = 0 Then
                LogData("No Record Found for SS Part Number " & lsSSPartNo,
                Path.GetDirectoryName(p_sFile), _
                Path.GetFileNameWithoutExtension(p_sFile) & ".txt", True)
            Else
                LogData("Multiple Record Found for SS Part Number " & lsSSPartNo,
                Path.GetDirectoryName(p_sFile), _
                Path.GetFileNameWithoutExtension(p_sFile) & ".txt", True)
            End If
        ElseIf loDT.Rows.Count = 0 Then
            LogData("No Record Found for Part Number " & lsPartNoxx,
            Path.GetDirectoryName(p_sFile), _
            Path.GetFileNameWithoutExtension(p_sFile) & ".txt", True)
        Else
            LogData("Multiple Record Found for Part Number " & lsPartNoxx,
            Path.GetDirectoryName(p_sFile), _
            Path.GetFileNameWithoutExtension(p_sFile) & ".txt", True)
        End If

endProc:
        Exit Sub
endwithroll:
        LogData(lsPartNoxx & " supercedes " & lsSSPartNo & "; Error on Update", _
        Path.GetDirectoryName(p_sFile), _
        Path.GetFileNameWithoutExtension(p_sFile) & ".txt", True)

        p_oApp.RollBackTransaction()
    End Sub
End Class
