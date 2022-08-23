Imports System.Data.SqlClient
Imports Microsoft.Exchange.WebServices
Imports Microsoft.Exchange.WebServices.Data
Imports System.Net
Imports System.Text.RegularExpressions

Module Module1
    Public Property IsRead As Boolean

    Dim appPath = System.AppDomain.CurrentDomain.BaseDirectory()
    Dim configFile = appPath & "config.ini"
    Dim logFile = appPath & "bounce_log.txt"
    Dim statusFile = appPath & "status.txt"
    Dim BadEmailDir = appPath & "BadEmails\"

    Dim SQLServer As String
    Dim SQLUser As String
    Dim SQLPass As String
    Dim SQLCatalog As String

    Dim eUser As String
    Dim ePass As String
    Dim eDomain As String
    Dim eAddress As String

    Dim eServUrl As String

    Sub Main()
        Console.WriteLine("Checking for FoodSafe Bounced Emails")

        LoadConfig()

        Check_EMail()

        updateStatusLog()

        Console.WriteLine(vbCrLf & "Done!!!")
        'Console.ReadLine()

    End Sub

    Sub LoadConfig()
        Dim fileContents As String
        fileContents = My.Computer.FileSystem.ReadAllText(configFile)

        SQLServer = RegexCapture(fileContents, "SQLServer=""(.*?)""")
        SQLUser = RegexCapture(fileContents, "SQLUser=""(.*?)""")
        SQLPass = RegexCapture(fileContents, "SQLPass=""(.*?)""")
        SQLCatalog = RegexCapture(fileContents, "SQLCatalog=""(.*?)""")

        eUser = RegexCapture(fileContents, "eUser=""(.*?)""")
        ePass = RegexCapture(fileContents, "ePass=""(.*?)""")
        eDomain = RegexCapture(fileContents, "eDomain=""(.*?)""")
        eAddress = RegexCapture(fileContents, "eAddress=""(.*?)""")

        eServUrl = RegexCapture(fileContents, "eServUrl=""(.*?)""")

    End Sub

    Function Check_EMail()
        Dim service As New ExchangeService(ExchangeVersion.Exchange2010)
        Dim fromAddress As New EmailAddress

        'Dim destinationFolderName As WellKnownFolderName

        Dim itempropertyset As New PropertySet(BasePropertySet.FirstClassProperties)
        itempropertyset.RequestedBodyType = BodyType.Text

        service.Credentials = New NetworkCredential(eUser, ePass, eDomain)

        'service.Credentials = New NetworkCredential("<SET_EUSER>", "<SET_USER_PASS>")

        'service.AutodiscoverUrl(eAddress)
        'service.Url = New Uri("https://qpmailserv.qp.gov.bc.ca/EWS/Exchange.asmx")
        service.Url = New Uri(eServUrl)

        Dim findResults As FindItemsResults(Of Item) = service.FindItems(WellKnownFolderName.Inbox, New ItemView(10))

        For Each item As Item In findResults.Items

            eMessage = EmailMessage.Bind(service, item.Id)
            readFlag = eMessage.isRead

            If Not readFlag Then
                Console.WriteLine(item.Subject)

                item.Load(itempropertyset)

                refNum = Split(RegexCapture(item.Subject, "number:\s(.*)\)"), "~")

                HA_CODE = refNum(0)

                Try
                    CLI_PEOPLE_ID = refNum(2)
                    SEM_LEVEL = refNum(1)

                    rcptEmail = RegexCapture(item.Body.Text, "To:\s\<(.*?)\>")
                    sentDate = SQLDate(CDate(Trim(RegexCapture(item.Body.Text, "Date:\s(.*?)$"))), 0)
                    updateFOODSAFE(CLI_PEOPLE_ID, sentDate, rcptEmail, SEM_LEVEL, HA_CODE)
                Catch ex As Exception
                    tolog(Now() & " - ERRROR: (" & Left(item.Subject, InStr(item.Subject, ":")) & ") " & Left(ex.Message, 600) & "...")
                    filename = Left(item.Subject, InStr(item.Subject, ":")) & " (" & Now().ToString.Replace("/", "-") & ").txt"
                    filename = filename.ToString.Replace(":", "-")
                    My.Computer.FileSystem.WriteAllText(BadEmailDir & filename, item.Body.Text, False)
                End Try

                eMessage.isread = True
                eMessage.Update(ConflictResolutionMode.AutoResolve)
            End If

        Next

        Return True
    End Function

    Function RegexCapture(ByVal origText, ByVal strToFind)
        Dim options As RegexOptions = RegexOptions.Multiline
        Dim regex As Regex = New Regex(strToFind, options)
        Dim input As String = origText

        Dim match As Match = regex.Match(input)

        Return match.Groups(1).ToString
    End Function

    Function updateFOODSAFE(ByVal CLI_PEOPLE_ID, ByVal sentDate, ByVal EMAILADDRESS, ByVal SEM_LEVEL, ByVal HA_CODE)

        Dim foodsafeDB As New SqlConnection()
        Dim result As SqlDataReader

        dbFoodSafe = CreateCon(SQLCatalog)

        queryStr = "INSERT INTO FS_BOUNCE_EMAILS (SENTDATE, CLI_PEOPLE_ID, EMAILADDRESS, SEM_LEVEL, HA_CODE) " & "VALUES (" & sentDate & ",'" & CLI_PEOPLE_ID & "','" & EMAILADDRESS & "','" & SEM_LEVEL & "','" & HA_CODE & "')"

        result = SQLQuery(dbFoodSafe, queryStr)
        result.Close()

        tolog(Now() & " - Added: " & queryStr)

        Return True
    End Function

    ' CreateCon:
    ' Returns a ADO Connection object
    Function CreateCon(ByVal SQLDBase)
        ''============ SQL SETTINGS ==============
        'SQLServer = "Serv-Test-DB"  ' Server name (don't put the leading \\)
        'SQLUser = "foodsafe"           ' Account to log into the SQL server with
        'SQLPass = "<SET_SQL_PASSWORD>"       ' Password for account

        Dim cnnDB As New SqlConnection()

        'cnnDB.ConnectionString = "Data Source=" & SQLServer & ";Initial Catalog=" & SQLCatalog & ";Integrated Security=True"
        cnnDB.ConnectionString = "Data Source=" & SQLServer & ";Initial Catalog=" & SQLCatalog & ";User ID=" & SQLUser & ";Password=" & SQLPass

        cnnDB.Open()

        CreateCon = cnnDB

    End Function

    Function SQLDate(ByVal dtDate, ByVal intUseDelim)
        If Len(Trim(dtDate)) > 0 Then
            dtDate = CDate(dtDate)
            SQLDate = Year(dtDate) & "-" & CDate(dtDate).Month & "-" & Day(dtDate)
            SQLDate = SQLDate & " " & Hour(dtDate) & ":" & Minute(dtDate) & ":" & Second(dtDate)
            Dim strDeLim
            strDeLim = "'"

            SQLDate = strDeLim & SQLDate & strDeLim
        Else
            SQLDate = ""
        End If
    End Function

    Function SQLQuery(ByVal cnnDB, ByVal queryStr)

        Debugflag = False

        If Debugflag Then
            If InStr(LCase(queryStr), "config") = 0 Then
                Console.WriteLine("SQL Query: " & queryStr)
            End If
        Else
            'On Error Resume Next
        End If

        'Dim adoRec
        'adoRec = Server.CreateObject("ADODB.Recordset")
        Dim adoSQL As New SqlCommand(queryStr, cnnDB)
        Dim RS As SqlDataReader

        Try
            RS = adoSQL.ExecuteReader()
            SQLQuery = RS
        Catch ex As Exception
            Console.WriteLine("SQL Error: " & ex.Message)
            Return False
        End Try

    End Function

    Function tolog(ByVal textline)
        textline = Now() & vbTab & textline & vbCrLf
        My.Computer.FileSystem.WriteAllText(logFile, textline, True)
        tolog = True
    End Function

    Function updateStatusLog()
        textline = "DO NOT REMOVE or RENAME this File" & vbCrLf
        textline = textline & "HOSTMONITOR uses it to Verify that this App is running!" & vbCrLf & vbCrLf
        textline = textline & "Last run: " & Now() & vbCrLf

        My.Computer.FileSystem.WriteAllText(statusFile, textline, False)

        updateStatusLog = True
    End Function


End Module
