run_locally = TRUE

'LOADING FUNCTIONS LIBRARY FROM GITHUB REPOSITORY===========================================================================
IF IsEmpty(FuncLib_URL) = TRUE THEN	'Shouldn't load FuncLib if it already loaded once
	IF run_locally = FALSE or run_locally = "" THEN	   'If the scripts are set to run locally, it skips this and uses an FSO below.
		IF use_master_branch = TRUE THEN			   'If the default_directory is C:\DHS-MAXIS-Scripts\Script Files, you're probably a scriptwriter and should use the master branch.
			FuncLib_URL = "https://raw.githubusercontent.com/Hennepin-County/MAXIS-scripts/master/MASTER%20FUNCTIONS%20LIBRARY.vbs"
		Else											'Everyone else should use the release branch.
			FuncLib_URL = "https://raw.githubusercontent.com/Hennepin-County/MAXIS-scripts/master/MASTER%20FUNCTIONS%20LIBRARY.vbs"
		End if
		SET req = CreateObject("Msxml2.XMLHttp.6.0")				'Creates an object to get a FuncLib_URL
		req.open "GET", FuncLib_URL, FALSE							'Attempts to open the FuncLib_URL
		req.send													'Sends request
		IF req.Status = 200 THEN									'200 means great success
			Set fso = CreateObject("Scripting.FileSystemObject")	'Creates an FSO
			Execute req.responseText								'Executes the script code
		ELSE														'Error message
			critical_error_msgbox = MsgBox ("Something has gone wrong. The Functions Library code stored on GitHub was not able to be reached." & vbNewLine & vbNewLine &_
                                            "FuncLib URL: " & FuncLib_URL & vbNewLine & vbNewLine &_
                                            "The script has stopped. Please check your Internet connection. Consult a scripts administrator with any questions.", _
                                            vbOKonly + vbCritical, "BlueZone Scripts Critical Error")
            StopScript
		END IF
	ELSE
		FuncLib_URL = "C:\MAXIS-scripts\MASTER FUNCTIONS LIBRARY.vbs"
		Set run_another_script_fso = CreateObject("Scripting.FileSystemObject")
		Set fso_command = run_another_script_fso.OpenTextFile(FuncLib_URL)
		text_from_the_other_script = fso_command.ReadAll
		fso_command.Close
        MsgBox "we got it"
		Execute "MsgBox ""Test"""
        Execute text_from_the_other_script
        MsgBox "we also got it"
	END IF
END IF
'END FUNCTIONS LIBRARY BLOCK================================================================================================

EMConnect ""

CM_mo = "12"
CM_yr = "26"
CM_plus_1_mo = "01"
CM_plus_1_yr = "27"

Dim dail_msg, dail_type, dail_month
Dim row_dail, dail_row
Dim this_month, next_month

row_dail = 6
dail_msg = "X"

Do Until Trim(dail_msg) = ""
    dail_row = row_dail

EMReadScreen dail_msg, 61, dail_row, 20
dail_msg = Trim(dail_msg)

    EMReadScreen dail_type, 4, dail_row, 6
    EMReadScreen dail_month, 8, dail_row, 11
    dail_month = Trim(dail_month)

    If dail_msg <> "" Then
        this_month = CM_mo & " " & CM_yr
        next_month = CM_plus_1_mo & " " & CM_plus_1_yr


Call non_actionable_dails(actionable_DAIL)


        MsgBox "Message: " & dail_msg & vbCrLf & _
               "DAIL month: [" & dail_month & "]" & vbCrLf & _
               "Current month: [" & this_month & "]" & vbCrLf & _
               "Next month: [" & next_month & "]" & vbCrLf & _
               "Actionable: " & actionable_DAIL
    End If

    row_dail = row_dail + 1
Loop