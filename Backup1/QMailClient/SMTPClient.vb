'===============================================================================
' Description:      SMTPClient
'                   SMTP Client Class
'                   Based on TCP Socket
'                   Copyright 2004 by Q

' Created:          2004.8.11, Verion 0.9.0

' Version:          0.9.3

' Modification:     ==2004.8.13, Version 0.9.1==
'                   * Multi-recipient supported.
'                   * Cc,Bcc features supported.
'                   * Priority feature supported.                   
'                   * Add Reset method.
'    
'                   ==2004.8.13==
'                   * Add version control in mail header
'
'                   ==2004.9.7, Version 0.9.2==
'                   * Add Statue property, which only return two value(open or closed)
'
'                   ==2004.12.6, Version 0.9.3==
'                   * Changed SMTP command "HELO" to "HELO hostname" and "EHLO" to "EHLO hostname", 
'                   this will avoid error when some smtp server need this kind of format of hello command.
'===============================================================================

Imports System.Net
Imports System.Net.Sockets
Imports System.Text
Imports System.Threading
''' -----------------------------------------------------------------------------
''' Project	 : QMailClient
''' Class	 : SMTPClient
''' 
''' -----------------------------------------------------------------------------
''' <summary>
''' Represents the object which communicate with a SMTP mail server. This class can be inherited. 
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Tony]	2005-12-1	Created
''' </history>
''' -----------------------------------------------------------------------------
Public Class SMTPClient

    Protected sockSMTP As New Socket(AddressFamily.InterNetwork, SocketType.Stream, ProtocolType.Tcp)
    Protected m_Port As Int16 = 25      'Use default SMTP port 25
    Protected m_Remote As IPEndPoint
    Protected m_User As String
    Protected m_Pass As String
    Protected m_WaitBeforeReceive As Boolean

    Protected Const BufferLength As Int16 = 1024
    Protected Const ProductInformation As String = "QMailClient.SMTPClient Library 0.9.3"        'Version control in field "X-SMTP-Client"

    Private bufferReceive(BufferLength) As Byte
    Private bufferSend() As Byte
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Return or set the reomte mail server address.
    ''' </summary>
    ''' <value>IP address or domain name</value>
    ''' <remarks>
    ''' It can be a IP address like "10.0.0.1" or a domain name like "mail.yahoo.com"
    ''' </remarks>
    ''' <history>
    ''' 	[Tony]	2005-3-28	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property RemoteServerAddress() As String
        Get
            Return m_Remote.Address.ToString
        End Get
        Set(ByVal Value As String)
            Try
                m_Remote = New IPEndPoint(Dns.Resolve(Value).AddressList(0), m_Port)
            Catch ex As Exception
                Throw New Exception("Invalid server address" & vbCrLf & ex.Message)
            End Try
        End Set
    End Property

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Return or set the remote SMTP server's listenning port.
    ''' </summary>
    ''' <value>An Int16 value.</value>
    ''' <remarks>
    ''' It should be 0 ~ 65535. Default for SMTP server is 25
    ''' </remarks>
    ''' <history>
    ''' 	[Tony]	2005-3-28	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property RemoteServerPort() As Int16
        Get
            Return m_Port
        End Get
        Set(ByVal Value As Int16)
            m_Port = Value
            If Not m_Remote Is Nothing Then
                m_Remote.Port = m_Port
            End If
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Return or set SMTP mail server login user name
    ''' </summary>
    ''' <value>User name string</value>
    ''' <remarks>
    ''' Only needed when the server need authentication
    ''' </remarks>
    ''' <history>
    ''' 	[Tony]	2005-12-1	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property UserName() As String
        Get
            Return m_User
        End Get
        Set(ByVal Value As String)
            m_User = Value
        End Set
    End Property

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Return or set SMTP mail server login user password
    ''' </summary>
    ''' <value>Password string</value>
    ''' <remarks>
    ''' Only needed when the server need authentication
    ''' </remarks>
    ''' <history>
    ''' 	[Tony]	2005-12-1	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property Password() As String
        Get
            Return m_Pass
        End Get
        Set(ByVal Value As String)
            m_Pass = Value
        End Set
    End Property

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Return or set whether the working socket should wait for some period of time 
    ''' between sending and receving message.
    ''' </summary>
    ''' <value>True or False</value>
    ''' <remarks>
    ''' Set this property to TRUE when you are behide a firewall, using an anti-virus 
    ''' software which scans incoming emails or there is a high network latency. 
    ''' Otherwise, set this property to FALSE, it will increase performance.
    ''' </remarks>
    ''' <history>
    ''' 	[Tony]	2005-12-1	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property IncreaseNetworkCompatible() As Boolean
        Get
            Return m_WaitBeforeReceive
        End Get
        Set(ByVal Value As Boolean)
            m_WaitBeforeReceive = Value
        End Set
    End Property

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Return the working socket's connection state
    ''' </summary>
    ''' <value>ConnectionState enumeration</value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Tony]	2005-12-1	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public ReadOnly Property Statue() As ConnectionState
        Get
            If sockSMTP.Connected = True Then
                Return ConnectionState.Open
            Else
                Return ConnectionState.Closed
            End If
        End Get
    End Property

    Public Sub New()
        'DO NOTHING
    End Sub

    Public Sub New(ByVal UserName As String, ByVal Password As String)
        m_User = UserName
        m_Pass = Password
    End Sub

    Public Sub New(ByVal RemoteServer As String, ByVal UserName As String, ByVal Password As String, Optional ByVal RemoteServerPort As Int16 = 25)
        Try
            m_Remote = New IPEndPoint(Dns.Resolve(RemoteServer).AddressList(0), RemoteServerPort)
        Catch ex As Exception
            Throw New Exception("Invalid server address" & vbCrLf & ex.Message)
        End Try
        m_User = UserName
        m_Pass = Password
    End Sub

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Reset the connection state.
    ''' </summary>
    ''' <remarks>
    ''' Not recommended to use this method directly.
    ''' </remarks>
    ''' <history>
    ''' 	[Tony]	2005-12-1	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Sub Reset()
        SendCommand("RSET")
    End Sub
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Send the mail
    ''' </summary>
    ''' <param name="MailToSend">The instance of the EMail class to be sent</param>
    ''' <returns>An Int16 value, 0:Failed, 1:Successful</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Tony]	2005-3-28	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function SendMail(ByVal MailToSend As EMail) As Int16
        Dim strMailTo() As String = MailToSend.To.Split(";")
        Dim i As Int32

        If CorrectedResponse(SendCommand("MAIL FROM:" & MailToSend.From)) = False Then
            Me.Reset()
            Throw New Exception("Invalid MailFrom address")
        End If

        'Send Recipient address
        For i = 0 To strMailTo.Length - 1
            If CorrectedResponse(SendCommand("RCPT TO:" & strMailTo(i))) = False Then
                Me.Reset()
                Throw New Exception("Invalid MailTo address or MailTo address not allowed")
            End If
        Next i
        'Send Cc address
        If MailToSend.Cc <> "" Then
            Dim strMailCc() As String = MailToSend.Cc.Split(";")
            For i = 0 To strMailCc.Length - 1
                If CorrectedResponse(SendCommand("RCPT TO:" & strMailCc(i))) = False Then
                    Me.Reset()
                    Throw New Exception("Invalid MailCc address")
                End If
            Next i
        End If
        'Send Bcc address
        If MailToSend.Bcc <> "" Then
            Dim strMailBcc() As String = MailToSend.Cc.Split(";")
            For i = 0 To strMailBcc.Length - 1
                If CorrectedResponse(SendCommand("RCPT TO:" & strMailBcc(i))) = False Then
                    Me.Reset()
                    Throw New Exception("Invalid MailBcc address")
                End If
            Next i
        End If

        If CorrectedResponse(SendCommand("DATA")) = True Then
            'Add mail header
            MailToSend.AddCustomHeaderField("SMTP-Client", ProductInformation)

            MailToSend.EncodeMail()
            'Just ends with "<CRLF>.", because SendCommand method will append an "<CRLF>"
            If CorrectedResponse(SendCommand(MailToSend.SourceCode & vbCrLf & ".")) = True Then
                Return 1
            Else
                Me.Reset()
                Return 0
            End If
        Else
            Me.Reset()
            Throw New Exception("Server refuse data")
        End If
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Leave the mail server and close the connection.
    ''' </summary>
    ''' <returns>True, success; False, failed.</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Tony]	2005-12-1	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function Quit() As Boolean
        If CorrectedResponse(SendCommand("QUIT")) = True Then
            sockSMTP.Close()
            Return True
        Else
            Return False
        End If
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Login the SMTP server using the given user name and password.
    ''' </summary>
    ''' <returns>True, success; False, failed.</returns>
    ''' <remarks>
    ''' Only use this method when the SMTP server need authentication.  Please ensure 
    ''' UserName and Password properties are set before use this method.
    ''' </remarks>
    ''' <history>
    ''' 	[Tony]	2005-12-1	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function AuthLogin() As Boolean
        If sockSMTP.Connected = True Then
            SendCommand("EHLO " & RemoteServerAddress)
            SendCommand("AUTH LOGIN")
            If CorrectedResponse(SendCommand(Convert.ToBase64String(Encoding.ASCII.GetBytes(UserName)))) = True Then
                If CorrectedResponse(SendCommand(Convert.ToBase64String(Encoding.ASCII.GetBytes(Password)))) = True Then
                    Return True
                Else
                    Me.Reset()
                    Return False
                End If
            Else
                Me.Reset()
                Return False
            End If
        End If
    End Function
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Login the SMTP server using the user name and password given in the parameters.
    ''' </summary>
    ''' <param name="UserName">User name</param>
    ''' <param name="Password">Password belongs to the user name</param>
    ''' <returns>True, success; False, failed.</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Tony]	2005-12-1	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function AuthLogin(ByVal UserName As String, ByVal Password As String) As Boolean
        Me.UserName = UserName
        Me.Password = Password
        Return AuthLogin()
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Close the connection forcedly.
    ''' </summary>
    ''' <remarks>
    ''' Not recommended to use this method directly. This may cause data losing or other 
    ''' problems.
    ''' </remarks>
    ''' <history>
    ''' 	[Tony]	2005-12-1	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Sub CloseForcedly()
        sockSMTP.Close()
    End Sub


    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Send a SMTP command to the server
    ''' </summary>
    ''' <param name="Command">Command name</param>
    ''' <returns>Server's response text in bytes array</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Tony]	2005-12-1	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Private Function SendCommand(ByVal Command As String) As Byte()
        Try
            bufferSend = Encoding.ASCII.GetBytes(Command & vbCrLf)
            sockSMTP.Send(bufferSend)

            'This command is used to be compatible with high latency network
            If m_WaitBeforeReceive = True Then
                Thread.Sleep(1000)
            End If

            Array.Clear(bufferReceive, 0, BufferLength)
            sockSMTP.Receive(bufferReceive)

            Return bufferReceive
        Catch ex As Exception
            Throw New Exception("Error In Sending Command To Server:" & vbCrLf & ex.Message)
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Check the response of the server.
    ''' </summary>
    ''' <param name="ReceivedBytes">Server's response, it is in bytes array format.</param>
    ''' <param name="Message">Optional. The message of the server's response.</param>
    ''' <returns>True, command execute successful; False, command execute failed.</returns>
    ''' <remarks>
    ''' <p>The first digital of the three digitals in response message indicates as follow:</p>
    ''' <p>1: command accepted, waiting for confirm</p>
    ''' <p>2: command executed</p>
    ''' <p>3: command accepted, waiting for more information</p>
    ''' <p>4: command refused</p>
    ''' <p>5: command failed</p>
    ''' </remarks>
    ''' <history>
    ''' 	[Tony]	2005-12-1	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Private Function CorrectedResponse(ByVal ReceivedBytes() As Byte, Optional ByRef Message As String = "") As Boolean

        Dim strText As String = Encoding.ASCII.GetString(ReceivedBytes)
        Message = strText
        Select Case strText.Substring(0, 1)
            Case 1, 2, 3
                Return True
            Case 4, 5
                Return False
            Case Else
                Return False
        End Select
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Make the connection to the mail server.
    ''' </summary>
    ''' <returns>True, connect successful; False, connect failed.</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Tony]	2005-12-1	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function Connect() As Boolean
        Try
            If sockSMTP.Connected = True Then       'Avoid call sockSMTP.Connect twice!
                Return True
            Else
                sockSMTP.Connect(m_Remote)
            End If

            If sockSMTP.Connected = True Then
                sockSMTP.Receive(bufferReceive)
                SendCommand("HELO " & RemoteServerAddress)
                Return True
            Else
                Return False
            End If
        Catch ex As Exception
            sockSMTP.Close()
            Throw New Exception("Failed to Connect Host:" & vbCrLf & ex.Message)
        End Try
    End Function
End Class
