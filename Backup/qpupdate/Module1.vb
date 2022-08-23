Imports QMailClient
Imports QMailClient.MailAttachment
Imports System.Data.SqlClient
Imports System.Net.Mail

Module Module1
    Dim statuslocation = "E:\Applications\Budget_Subscription\"
    Dim appPath = System.AppDomain.CurrentDomain.BaseDirectory()

    Sub Main()
        Dim arrMail As New ArrayList

        Console.WriteLine("Starting Budget Subscription Application")

        arrMail = CheckForMail()

        If arrMail.Count > 0 Then
            Console.WriteLine("Adding Emails to Subscription Database")
            For index = 0 To arrMail.Count - 1
                ToSubscriptionDB(arrMail(index))
            Next
        End If

        updateStatusLog()

        Console.WriteLine(vbCrLf & "Done!!!")
        'Console.ReadLine()

    End Sub

    Function ToSubscriptionDB(ByVal mail As QMailClient.EMail)
        On Error Resume Next

        Dim dbHelpdesk As New SqlConnection()
        Dim result As SqlDataReader
        Dim sendlist As SqlDataReader

        dbHelpdesk = CreateCon("QP_Budget_Email")

        tempFrom = mail.From.Split("<")

        id = GetUnique(dbHelpdesk, "subscriptions")
        date_added = SQLDate(Now, 0)
        email_address = Replace(tempFrom(1), ">", "")

        If email_address = "" Then
            email_address = Trim(tempFrom(0))
        End If

        email_name = Trim(tempFrom(0))
        email_subject = mail.Subject.Replace("'", "''")
        email_header = mail.Header.Replace("'", "''")

        Console.WriteLine("   Adding new Subscriber: " & id)

        queryStr = "INSERT INTO Subscriptions (id, date_added, email_address, email_name, email_subject, email_header) " & _
        "VALUES (" & _
        id & "," & date_added & ",'" & email_address & "','" & email_name & "','" & email_subject & "','" & email_header & "')"

        result = SQLQuery(dbHelpdesk, queryStr)
        result.Close()

        tolog("ID#" & id & vbTab & email_address & vbTab & "Added to Subscriptions")

        sendreply(mail, email_name, email_address)

        ToSubscriptionDB = True
    End Function


    Function sendreply(ByVal mail As QMailClient.EMail, ByVal email_name As String, ByVal mailto As String)

        textbody = "Hello " & vbCrLf & vbCrLf
        textbody = textbody & "You have successfully subscribed the address " & mailto & ", to the Budget 2009 e-mail list." & vbCrLf & vbCrLf
        textbody = textbody & "If you would like to unsubscribe, please send an email to this address: Budget-Unsubscribe@qp.gov.bc.ca" & vbCrLf & vbCrLf
        textbody = textbody & "If you have any questions or concerns, please email: Budget-Support@qp.gov.bc.ca" & vbCrLf & vbCrLf
        textbody = textbody & "Thank-you"

        'Send the email
        Console.WriteLine("   Sending Reply to: " & mailto)

        Dim mymessage As New MailMessage()

        mymessage.From = New MailAddress("Budget-Support@qp.gov.bc.ca")
        mymessage.To.Add(New MailAddress(mailto))
        mymessage.Subject = "Subscribed: Budget 2009"
        mymessage.Body = textbody
        mymessage.Bcc.Add(New MailAddress("dwayne.gordon@qp.gov.bc.ca"))

        mymessage.IsBodyHtml = False

        Dim mSmtpClient As New Net.Mail.SmtpClient
        ' Send the mail message
        mSmtpClient.Host = "qpmailserv.qp.gov.bc.ca"
        mSmtpClient.Send(mymessage)

        'tolog("Issue#" & issueid & vbTab & "Sent reply message to " & mailto)

        sendreply = True

    End Function


    Function sendalert(ByVal mail As QMailClient.EMail, ByVal issueid As Integer, ByVal SubjectPrefix As String, ByVal mailto As String)

        htmlbody = "<html><body>" & vbCrLf
        htmlbody = htmlbody & "" & vbCrLf

        htmlbody = htmlbody & "<form id=""form1"" name=""form1"" method=""get"" action=""http://www.qp.gov.bc.ca/helpdesk/rep/details.asp"">" & vbCrLf
        htmlbody = htmlbody & "<table bgcolor=""#AFCACF"" width=""100%""><tr><td align=""left"">" & vbCrLf
        htmlbody = htmlbody & "<font color=""#373868""><strong>Issue ID# " & issueid & "</strong></font>" & vbCrLf
        htmlbody = htmlbody & "</td><td align=""center"">" & vbCrLf
        htmlbody = htmlbody & "<input type=""hidden"" name=""id"" value=""" & issueid & """/>" & vbCrLf
        htmlbody = htmlbody & "<input type=""hidden"" name=""sid"" value=""" & sid & """/>" & vbCrLf
        htmlbody = htmlbody & "<input type=""submit"" name=""submit"" value=""Take Issue"" />" & vbCrLf
        htmlbody = htmlbody & "<input type=""submit"" name=""submit"" value=""Close Issue"" />" & vbCrLf
        htmlbody = htmlbody & "<input type=""submit"" name=""submit"" value=""View Issue"" />" & vbCrLf
        htmlbody = htmlbody & "</td><td align=""right"">" & vbCrLf
        htmlbody = htmlbody & "<img src=""http://www.qp.gov.bc.ca/helpdesk/status/" & issueid & "_status.gif"" width=""81"" height=""18"" />" & vbCrLf
        htmlbody = htmlbody & "</td></tr></table>" & vbCrLf
        htmlbody = htmlbody & "</form>" & vbCrLf

        htmlbody = htmlbody & mail.Body.Replace(vbCrLf, "<br>") & vbCrLf
        htmlbody = htmlbody & "</body></html>"

        'Send the email
        Console.WriteLine("   Sending Alert to: " & mailto)

        Dim mymessage As New MailMessage()

        mymessage.From = New MailAddress(mail.From)
        mymessage.To.Add(New MailAddress(mailto))
        mymessage.Subject = SubjectPrefix & " " & mail.Subject
        mymessage.Body = htmlbody
        mymessage.Bcc.Add(New MailAddress("dwayne.gordon@qp.gov.bc.ca"))

        mymessage.IsBodyHtml = True
        Dim mSmtpClient As New Net.Mail.SmtpClient
        ' Send the mail message
        mSmtpClient.Host = "qpmailserv.qp.gov.bc.ca"
        mSmtpClient.Send(mymessage)

        tolog("Issue#" & issueid & vbTab & "Sent new issue message to " & mailto)

        sendalert = True

    End Function

    Function CheckForMail()
        Dim arrList As New ArrayList
        Dim arrMail As New ArrayList
        Dim mail As New QMailClient.EMail

        Console.WriteLine("Checking Mail Server for Mail")

        'Get mail list from serverrDim MailReceiver As QMailClient.POP3Client
        MailReceiver = New POP3Client
        MailReceiver.RemoteServerAddress = "qpmailserv.qp.gov.bc.ca"
        MailReceiver.UserName = "budsub"
        MailReceiver.Password = "Budget20"
        'Optional, please set this TRUE when you are under firewall or 
        'using antivirus software which will scan incoming and outgoing mails.
        MailReceiver.IncreaseNetworkCompatible = True
        If MailReceiver.Login() = False Then
            Console.WriteLine("ERROR: Login failed")
            CheckForMail = False
            Exit Function
        End If

        If Not arrList Is Nothing Then
            arrList.Clear()
            arrList = MailReceiver.GetMailList(True)
            MailReceiver.Quit()
        End If

        If arrList.Count > 0 Then
            Console.WriteLine("Found " & arrList.Count & " message(s).")

            tolog(vbTab & "Found " & arrList.Count & " message(s).")

            For mailindex = 1 To arrList.Count - 1
                mail = getmessage(arrList(mailindex))
                arrMail.Add(mail)
            Next
        Else
            Console.WriteLine("There are no new Messages.")
        End If

        CheckForMail = arrMail
    End Function

    Function getmessage(ByVal mailIndex As QMailClient.EMail)

        Dim MailReceiver As QMailClient.POP3Client

        Console.WriteLine("   Retrieving Message: " & mailIndex.Subject)

        MailReceiver = New POP3Client
        MailReceiver.RemoteServerAddress = "qpmailserv.qp.gov.bc.ca"
        MailReceiver.UserName = "budsub"
        MailReceiver.Password = "Budget20"
        MailReceiver.IncreaseNetworkCompatible = True
        'mailIndex("MessageID")

        Try
            MailReceiver.Login()
            'Mail Index, obtained from mail list(start from 1)
            Mail = MailReceiver.RetrieveMail(mailIndex.UniqueID)

            Console.WriteLine(vbTab & "Retrieved Message from " & mail.from)
            tolog(vbTab & "Found message from " & mail.from)

            MailReceiver.DeleteMail(mailIndex.UniqueID)
        Catch ex As Exception
            Mail = ""
            Console.WriteLine("Error: " & ex.Message)
        Finally
            MailReceiver.Quit()
        End Try

        getmessage = Mail
    End Function

    ' CreateCon:
    ' Returns a ADO Connection object
    Function CreateCon(ByVal SQLDBase)
        '============ SQL SETTINGS ==============
        SQLServer = "EcompNXT"  ' Server name (don't put the leading \\)
        SQLUser = "IIS_Server"           ' Account to log into the SQL server with
        SQLPass = "wave41"       ' Password for account

        Dim cnnDB As New SqlConnection()

        cnnDB.ConnectionString = "Data Source=" & SQLServer & ";Initial Catalog=QP_Budget_Email;Integrated Security=True"

        cnnDB.Open()

        CreateCon = cnnDB

    End Function

    Function SQLDate(ByVal dtDate, ByVal intUseDelim)
        If Len(Trim(dtDate)) > 0 Then
            dtDate = CDate(dtDate)
            SQLDate = Year(dtDate) & "-" & Month(dtDate) & "-" & Day(dtDate)
            SQLDate = SQLDate & " " & Hour(dtDate) & ":" & Minute(dtDate) & ":" & Second(dtDate)
            Dim strDeLim
            strDeLim = "'"

            SQLDate = strDeLim & SQLDate & strDeLim
        Else
            SQLDate = ""
        End If
    End Function

    Function SYSDate(ByVal SQLDate As String)
        If Len(Trim(SQLDate)) > 0 Then

            Dim aryDate As Array

            SQLDate = SQLDate.Replace(" ", "-")
            SQLDate = SQLDate.Replace(":", "-")

            aryDate = SQLDate.Split("-")

            dYear = aryDate(0)
            dMonth = aryDate(1)
            dDay = aryDate(2)
            dHour = aryDate(3)
            dMin = aryDate(4)
            dSec = aryDate(5)

            If dHour > 12 Then
                dHour = dHour - 12
                ampm = "PM"
            Else
                ampm = "AM"
            End If

            SYSDate = "#" & dMonth & "/" & dDay & "/" & dYear & " " & dHour & ":" & dMin & ":" & dSec & " " & ampm & "#"
        Else
            SYSDate = ""
        End If
    End Function

    Function GetUnique(ByVal cnnDB, ByVal dbname)

        Dim queryStr, key
        Dim adoRS As SqlDataReader

        queryStr = "SELECT " & dbname & " FROM db_keys"

        adoRS = SQLQuery(cnnDB, queryStr)

        ' Get the key from the results and return it
        key = 0
        While adoRS.Read()
            key = CInt(adoRS(0).ToString)
        End While

        adoRS.Close()

        If key <> 0 Then
            GetUnique = key

            ' Increment the key and update the database for next time.
            queryStr = _
            "UPDATE db_keys SET " & dbname & "=" & (key + 1)

            adoRS = SQLQuery(cnnDB, queryStr)

            adoRS.Close()
        Else
            GetUnique = False
        End If


    End Function

    Function SQLQuery(ByVal cnnDB, ByVal queryStr) As SqlDataReader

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

            htmlbody = "<strong><font color=""RED"">SQL Error:<br>" & ex.Message & "</font></strong>"
            htmlbody = htmlbody & "<br><br>"
            htmlbody = htmlbody & queryStr

            'Send the email
            Dim mymessage As New MailMessage()

            mymessage.From = New MailAddress("budget-support@qp.gov.bc.ca")
            mymessage.To.Add(New MailAddress("dwayne.gordon@qp.gov.bc.ca"))
            mymessage.Subject = "ERROR: Budget Subscriptions"
            mymessage.Body = htmlbody
            mymessage.Priority = MailPriority.High

            mymessage.IsBodyHtml = True
            Dim mSmtpClient As New Net.Mail.SmtpClient
            ' Send the mail message
            mSmtpClient.Host = "qpmailserv.qp.gov.bc.ca"
            mSmtpClient.Send(mymessage)

        End Try

    End Function

    Function tolog(ByVal textline)
        logfile = appPath & "update_log.txt"
        textline = Now() & vbTab & textline & vbCrLf
        My.Computer.FileSystem.WriteAllText(logfile, textline, True)
        tolog = True
    End Function

    Function updateStatusLog()
        statusFile = appPath & "status.txt"

        textline = "DO NOT REMOVE or RENAME this File" & vbCrLf
        textline = textline & "HOSTMONITOR uses it to Verify that this App is running!" & vbCrLf & vbCrLf
        textline = textline & "Last run: " & Now() & vbCrLf

        My.Computer.FileSystem.WriteAllText(statusFile, textline, False)

        updateStatusLog = True
    End Function

End Module
