Attribute VB_Name = "SpamReporter"
' ============================================================
' SpamReporter.bas - Outlook VBA Spam Abuse Reporter
'
' INSTALL (automatic):
'   Double-click Install-SpamReporter.cmd
'
' INSTALL (manual):
'   1. In Outlook: Alt+F11 to open VBA editor
'   2. File > Import File > select this file
'   3. Close editor
'   4. Add button: File > Options > Quick Access Toolbar
'      > Choose commands from: Macros
'      > Select "SpamReporter.ReportSpam" > Add > OK
'
' USAGE:
'   Select a spam email, click the QAT button (or Alt+F8 > ReportSpam > Run)
' ============================================================
Option Explicit

' ── Entry points ────────────────────────────────────────────
' Ribbon/QAT callback (onAction requires this exact signature)
Public Sub ReportSpamBtn(control As Object)
    ReportSpam
End Sub

Public Sub ReportSpam()
    Dim sel As Outlook.Selection
    Set sel = Application.ActiveExplorer.Selection

    If sel.Count = 0 Then
        MsgBox "Select a spam email first.", vbExclamation, "Spam Reporter"
        Exit Sub
    End If
    If sel.Item(1).Class <> olMail Then
        MsgBox "Please select an email message.", vbExclamation, "Spam Reporter"
        Exit Sub
    End If

    Dim oMail As Outlook.MailItem
    Set oMail = sel.Item(1)

    ' Get raw transport headers via MAPI property PR_TRANSPORT_MESSAGE_HEADERS
    Dim rawHeaders As String
    On Error Resume Next
    rawHeaders = oMail.PropertyAccessor.GetProperty( _
        "http://schemas.microsoft.com/mapi/proptag/0x007D001E")
    On Error GoTo 0

    If Len(rawHeaders) = 0 Then
        MsgBox "Could not read email headers." & vbCrLf & _
               "This sometimes happens with IMAP folders that haven't been fully synced." & vbCrLf & _
               "Try opening the email fully first.", vbExclamation, "Spam Reporter"
        Exit Sub
    End If

    ' Parse
    Dim fromAddr As String, returnPath As String
    Dim senderDomain As String, originIP As String
    Dim msgSubject As String, msgDate As String, msgId As String

    fromAddr     = GetHeaderValue(rawHeaders, "From")
    returnPath   = GetHeaderValue(rawHeaders, "Return-Path")
    msgSubject   = GetHeaderValue(rawHeaders, "Subject")
    msgDate      = GetHeaderValue(rawHeaders, "Date")
    msgId        = GetHeaderValue(rawHeaders, "Message-ID")
    originIP     = FindOriginatingIP(rawHeaders)
    senderDomain = ExtractDomain(fromAddr)
    If senderDomain = "" Then senderDomain = ExtractDomain(returnPath)

    ' RDAP lookups
    Dim abuseContacts As String
    abuseContacts = FindAbuseContacts(originIP, senderDomain)

    ' Build report and open compose window
    Dim oReport As Outlook.MailItem
    Set oReport = Application.CreateItem(olMailItem)

    ' Reporter identity from Outlook session
    Dim reporterEmail As String : reporterEmail = GetReporterEmail()
    Dim reporterOrg As String   : reporterOrg   = GetReporterOrg()

    ' Write X-ARF JSON and evidence to temp files then attach
    Dim tmpDir As String : tmpDir = Environ("TEMP") & "\"
    Dim stamp As String  : stamp  = Format(Now, "yyyymmddHHmmss")

    Dim xarfPath As String : xarfPath = tmpDir & "xarf_" & stamp & ".json"
    Dim evPath   As String : evPath   = tmpDir & "spam_evidence_" & stamp & ".txt"

    SaveToFile BuildXARFJson(fromAddr, originIP, msgDate, msgId, _
                             reporterEmail, reporterOrg, senderDomain), xarfPath

    SaveToFile rawHeaders & vbCrLf & vbCrLf & _
               "--- Original Message Body ---" & vbCrLf & oMail.Body, evPath

    With oReport
        .To      = abuseContacts
        .Subject = "X-ARF Spam Report - " & senderDomain & " - " & Format(Now, "yyyy-mm-dd")
        .Body    = BuildReport(fromAddr, returnPath, senderDomain, originIP, _
                               msgSubject, msgDate, msgId, rawHeaders, abuseContacts)
        .Attachments.Add xarfPath, olByValue, 0, "xarf-report.json"
        .Attachments.Add evPath,   olByValue, 0, "spam-evidence.txt"
        .Display
    End With
End Sub

' ── Header parsing ───────────────────────────────────────────
Function GetHeaderValue(headers As String, fieldName As String) As String
    ' Unfold RFC 2822 headers and extract the named field value
    Dim lines() As String
    lines = Split(Replace(headers, vbCr, ""), vbLf)

    Dim i As Long, result As String
    For i = 0 To UBound(lines)
        Dim line As String
        line = lines(i)
        If LCase(Left(line, Len(fieldName) + 1)) = LCase(fieldName) & ":" Then
            result = Trim(Mid(line, Len(fieldName) + 2))
            ' Unfold continuation lines
            Dim j As Long
            For j = i + 1 To UBound(lines)
                If Left(lines(j), 1) = " " Or Left(lines(j), 1) = vbTab Then
                    result = result & " " & Trim(lines(j))
                Else
                    Exit For
                End If
            Next j
            GetHeaderValue = result
            Exit Function
        End If
    Next i
End Function

Function ExtractDomain(emailAddr As String) As String
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "@([\w.\-]+)"
    re.IgnoreCase = True
    Dim m As Object
    Set m = re.Execute(emailAddr)
    If m.Count > 0 Then ExtractDomain = m(0).SubMatches(0)
End Function

Function FindOriginatingIP(headers As String) As String
    ' Walk all Received: headers, collect non-private IPs, return last (origin)
    Dim lines() As String
    lines = Split(Replace(headers, vbCr, ""), vbLf)

    Dim ips() As String
    ReDim ips(0)
    Dim ipCount As Long

    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "\b(\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3})\b"
    re.Global = True

    Dim i As Long
    For i = 0 To UBound(lines)
        If LCase(Left(Trim(lines(i)), 9)) = "received:" Then
            ' Collect folded lines
            Dim block As String
            block = lines(i)
            Dim j As Long
            For j = i + 1 To UBound(lines)
                If Left(lines(j), 1) = " " Or Left(lines(j), 1) = vbTab Then
                    block = block & lines(j)
                Else
                    Exit For
                End If
            Next j

            Dim matches As Object
            Set matches = re.Execute(block)
            Dim k As Long
            For k = 0 To matches.Count - 1
                Dim ip As String
                ip = matches(k).Value
                If Not IsPrivateIP(ip) Then
                    ReDim Preserve ips(ipCount)
                    ips(ipCount) = ip
                    ipCount = ipCount + 1
                End If
            Next k
        End If
    Next i

    If ipCount > 0 Then FindOriginatingIP = ips(ipCount - 1)
End Function

Function IsPrivateIP(ip As String) As Boolean
    Dim parts() As String
    parts = Split(ip, ".")
    If UBound(parts) < 3 Then IsPrivateIP = True : Exit Function

    Dim o1 As Integer, o2 As Integer
    o1 = CInt(parts(0))
    o2 = CInt(parts(1))

    IsPrivateIP = (o1 = 10) Or _
                  (o1 = 127) Or _
                  (o1 = 169 And o2 = 254) Or _
                  (o1 = 192 And o2 = 168) Or _
                  (o1 = 172 And o2 >= 16 And o2 <= 31)
End Function

' ── RDAP lookups ─────────────────────────────────────────────
Function FindAbuseContacts(originIP As String, senderDomain As String) As String
    Dim emails As String
    Dim seen As String : seen = "|"  ' sentinels so InStr always finds whole tokens

    Dim regDomain As String
    Dim tld As String
    If senderDomain <> "" Then
        regDomain = ExtractRegistrableDomain(senderDomain)
        tld = ExtractTLD(senderDomain)
    End If

    ' 1. Registrable domain RDAP — returns ALL abuse addresses incl. registrar
    If regDomain <> "" Then
        AddAllEmails RDAPDomainAbuse(regDomain), emails, seen
        ' RFC 2142 fallback on registrable domain (not the full subdomain)
        Dim fb As String
        fb = "abuse@" & regDomain
        If InStr(seen, "|" & fb & "|") = 0 Then
            emails = JoinEmail(emails, fb) : seen = seen & "|" & fb & "|"
        End If
    End If

    ' 2. TLD zone registry abuse via IANA RDAP (always mandatory)
    If tld <> "" Then
        AddAllEmails RDAPTLDAbuse(tld), emails, seen
    End If

    ' 3. IP RDAP
    If originIP <> "" Then
        AddAllEmails RDAPIPAbuse(originIP), emails, seen
    End If

    FindAbuseContacts = emails
End Function

Function ExtractRegistrableDomain(fullDomain As String) As String
    ' Returns the registrable domain (eTLD+1).
    ' Strategy:
    '   1. For 2-letter ccTLDs (.id, .uk, .au, .jp …), if the SLD is a well-known
    '      generic delegation (ac, co, gov, edu, net, org …) treat SLD+TLD as the
    '      public suffix and return label.SLD.TLD  (e.g. poltekpelsumbar.ac.id)
    '   2. Otherwise return the last two labels  (e.g. vservers.es)
    Dim parts() As String
    parts = Split(LCase(fullDomain), ".")
    Dim n As Integer
    n = UBound(parts)

    If n <= 1 Then ExtractRegistrableDomain = fullDomain : Exit Function

    Dim tld As String : tld = parts(n)
    Dim sld As String : sld = parts(n - 1)

    ' Generic SLDs used under ccTLDs worldwide
    Dim genericSLDs As String
    genericSLDs = "|ac|co|com|edu|gov|mil|net|org|sch|ne|or|go|gv|lg|gr|"

    If Len(tld) = 2 And n >= 2 Then
        If InStr(genericSLDs, "|" & sld & "|") > 0 Then
            ExtractRegistrableDomain = parts(n - 2) & "." & sld & "." & tld
            Exit Function
        End If
    End If

    ' Default: last two parts
    ExtractRegistrableDomain = sld & "." & tld
End Function

Function ExtractTLD(fullDomain As String) As String
    Dim parts() As String
    parts = Split(LCase(fullDomain), ".")
    If UBound(parts) >= 0 Then ExtractTLD = parts(UBound(parts))
End Function

Function RDAPTLDAbuse(tld As String) As String
    ' IANA RDAP returns the registry operator for every TLD/ccTLD.
    ' Their contacts are NOT labeled "abuse" — they use administrative/sponsoring_org roles.
    ' So we take ANY email from the IANA response (all contacts are registry staff),
    ' then prepend the canonical abuse@nic.{tld} address.
    Dim resp As String
    resp = HttpGet("https://rdap.iana.org/domain/" & tld)

    Dim result As String
    Dim seen As String : seen = "|"

    ' Always include abuse@nic.{tld} — standard ccTLD abuse address (RFC 2142 style)
    Dim nicAbuse As String : nicAbuse = "abuse@nic." & tld
    result = nicAbuse : seen = seen & nicAbuse & "|"

    If resp <> "" Then
        ' Pass 1: emails already near "abuse" keyword
        Dim abuseEmails As String
        abuseEmails = ExtractAllAbuseEmails(resp)
        If abuseEmails <> "" Then
            Dim arr1() As String : arr1 = Split(abuseEmails, "|")
            Dim j As Integer
            For j = 0 To UBound(arr1)
                Dim a1 As String : a1 = Trim(arr1(j))
                If a1 <> "" And InStr(seen, "|" & a1 & "|") = 0 Then
                    result = result & "|" & a1 : seen = seen & a1 & "|"
                End If
            Next j
        End If

        ' Pass 2: any email in the IANA response (registry admin/tech contacts)
        Dim re As Object
        Set re = CreateObject("VBScript.RegExp")
        re.Global = True : re.IgnoreCase = True
        re.Pattern = "[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}"
        Dim allM As Object : Set allM = re.Execute(resp)
        Dim i As Long
        For i = 0 To allM.Count - 1
            Dim addr As String : addr = LCase(allM(i).Value)
            If InStr(seen, "|" & addr & "|") = 0 Then
                result = result & "|" & addr : seen = seen & addr & "|"
            End If
        Next i
    End If

    RDAPTLDAbuse = result
End Function

Function JoinEmail(existing As String, newAddr As String) As String
    If existing = "" Then JoinEmail = newAddr _
    Else JoinEmail = existing & "; " & newAddr
End Function

Sub AddAllEmails(pipeList As String, ByRef emails As String, ByRef seen As String)
    ' Splits a pipe-delimited list and adds each unseen address to emails/seen
    If pipeList = "" Then Exit Sub
    Dim arr() As String
    arr = Split(pipeList, "|")
    Dim i As Integer
    For i = 0 To UBound(arr)
        Dim addr As String : addr = Trim(arr(i))
        If addr = "" Then GoTo NextAddr
        If InStr(seen, "|" & addr & "|") > 0 Then GoTo NextAddr
        emails = JoinEmail(emails, addr)
        seen = seen & "|" & addr & "|"
NextAddr:
    Next i
End Sub

Function RDAPDomainAbuse(domain As String) As String
    ' Returns pipe-delimited abuse emails (registrant + registrar contacts)
    Dim urls(1) As String
    urls(0) = "https://lookup.icann.org/rdap/domain/" & domain
    urls(1) = "https://rdap.verisign.com/com/v1/domain/" & domain

    Dim i As Integer
    For i = 0 To UBound(urls)
        Dim resp As String
        resp = HttpGet(urls(i))
        If resp <> "" Then
            Dim found As String
            found = ExtractAllAbuseEmails(resp)
            If found <> "" Then RDAPDomainAbuse = found : Exit Function
        End If
    Next i
End Function

Function RDAPIPAbuse(ip As String) As String
    ' Returns pipe-delimited abuse emails
    Dim urls(4) As String
    urls(0) = "https://rdap.arin.net/registry/ip/" & ip
    urls(1) = "https://rdap.db.ripe.net/ip/" & ip
    urls(2) = "https://rdap.apnic.net/ip/" & ip
    urls(3) = "https://rdap.lacnic.net/rdap/ip/" & ip
    urls(4) = "https://rdap.afrinic.net/rdap/ip/" & ip

    Dim i As Integer
    For i = 0 To UBound(urls)
        Dim resp As String
        resp = HttpGet(urls(i))
        If resp <> "" Then
            Dim found As String
            found = ExtractAllAbuseEmails(resp)
            If found <> "" Then RDAPIPAbuse = found : Exit Function
        End If
    Next i
End Function

Function HttpGet(url As String) As String
    On Error GoTo Fail
    Dim http As Object
    Set http = CreateObject("MSXML2.XMLHTTP.6.0")
    http.Open "GET", url, False
    http.setRequestHeader "Accept", "application/rdap+json, application/json"
    http.setRequestHeader "User-Agent", "OutlookSpamReporter/1.0"
    http.Send
    If http.Status = 200 Then HttpGet = http.responseText
    Exit Function
Fail:
    HttpGet = ""
End Function

Function ExtractAbuseEmail(json As String) As String
    ' Returns the first abuse email (backwards-compat wrapper)
    Dim all As String
    all = ExtractAllAbuseEmails(json)
    If InStr(all, "|") > 0 Then
        ExtractAbuseEmail = Left(all, InStr(all, "|") - 1)
    Else
        ExtractAbuseEmail = all
    End If
End Function

Function ExtractAllAbuseEmails(json As String) As String
    ' Returns pipe-delimited list of ALL abuse-related emails found in RDAP JSON.
    ' Pass 1: emails within 200 chars of "abuse" keyword (covers nested registrar entities)
    ' Pass 2: emails whose address itself contains "abuse"
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.IgnoreCase = True
    re.Pattern = "[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}"

    Dim allMatches As Object
    Set allMatches = re.Execute(json)
    If allMatches.Count = 0 Then Exit Function

    Dim lj As String : lj = LCase(json)
    Dim result As String
    Dim seen As String
    Dim i As Long

    For i = 0 To allMatches.Count - 1
        Dim addr As String : addr = LCase(allMatches(i).Value)
        If InStr(seen, "|" & addr & "|") > 0 Then GoTo NextMatch

        Dim pos As Long : pos = allMatches(i).FirstIndex
        Dim s As Long : s = pos - 200
        If s < 0 Then s = 0
        Dim ctx As String
        ctx = Mid(lj, s + 1, 200 + Len(addr))

        If InStr(ctx, "abuse") > 0 Or InStr(addr, "abuse") > 0 Then
            seen = seen & "|" & addr & "|"
            If result = "" Then result = addr Else result = result & "|" & addr
        End If
NextMatch:
    Next i

    ExtractAllAbuseEmails = result
End Function

' ── Report builder ───────────────────────────────────────────
Function BuildReport(fromAddr As String, returnPath As String, _
                     senderDomain As String, originIP As String, _
                     msgSubject As String, msgDate As String, msgId As String, _
                     rawHeaders As String, abuseContacts As String) As String
    Dim sep As String
    sep = String(60, "-")
    Dim nl As String
    nl = vbCrLf

    Dim r As String
    r = "Dear Abuse Department," & nl & nl
    r = r & "I am reporting unsolicited commercial email (spam/UCE) originating" & nl
    r = r & "from a sender on your network or domain." & nl
    r = r & "Please investigate and take appropriate action." & nl & nl
    r = r & sep & nl
    r = r & "SPAM EMAIL DETAILS" & nl
    r = r & sep & nl
    r = r & "Date          : " & msgDate & nl
    r = r & "From          : " & fromAddr & nl
    r = r & "Return-Path   : " & returnPath & nl
    r = r & "Domain        : " & senderDomain & nl
    r = r & "Originating IP: " & originIP & nl
    r = r & "Subject       : " & msgSubject & nl
    r = r & "Message-ID    : " & msgId & nl & nl
    r = r & sep & nl
    r = r & "FULL TRANSPORT HEADERS" & nl
    r = r & sep & nl
    r = r & Left(rawHeaders, 3000) & nl & nl
    r = r & sep & nl & nl
    r = r & "Report sent to: " & abuseContacts & nl & nl
    r = r & "Regards," & nl

    BuildReport = r
End Function

' ── X-ARF helpers ────────────────────────────────────────────
Function BuildXARFJson(fromAddr As String, originIP As String, _
                       msgDate As String, msgId As String, _
                       reporterEmail As String, reporterOrg As String, _
                       senderDomain As String) As String
    ' Produces an X-ARF compliant JSON report attachment.
    ' Schema: arf+spam  Ref: https://github.com/abusix/xarf
    '
    ' The receiving abuse desk automation (fail2ban-compatible tooling,
    ' Abusix, etc.) will parse this attachment to extract structured data.
    ' The human-readable report is in the email body; this file is
    ' the machine-readable counterpart.

    Dim ts As String
    ' RFC 3339 timestamp — approximate from local time (good enough for abuse reports)
    ts = Format(Now, "yyyy-mm-dd") & "T" & Format(Now, "hh:mm:ss") & "+00:00"

    Dim j As String
    j = "{" & vbCrLf
    j = j & "  ""SchemaName"": ""arf+spam""," & vbCrLf
    j = j & "  ""SchemaVersion"": 1," & vbCrLf
    j = j & "  ""UserAgent"": ""OutlookSpamReporter/1.0""," & vbCrLf
    j = j & "  ""Category"": ""spam""," & vbCrLf
    j = j & "  ""ReporterInfo"": {" & vbCrLf
    j = j & "    ""ReporterOrg"": """ & EscapeJson(reporterOrg) & """," & vbCrLf
    j = j & "    ""ReporterEmail"": """ & EscapeJson(reporterEmail) & """" & vbCrLf
    j = j & "  }," & vbCrLf
    j = j & "  ""Date"": """ & ts & """," & vbCrLf
    j = j & "  ""Source"": """ & EscapeJson(originIP) & """," & vbCrLf
    j = j & "  ""SourceType"": ""ip""," & vbCrLf
    j = j & "  ""Domain"": """ & EscapeJson(senderDomain) & """," & vbCrLf
    j = j & "  ""OriginalFrom"": """ & EscapeJson(fromAddr) & """," & vbCrLf
    j = j & "  ""OriginalDate"": """ & EscapeJson(msgDate) & """," & vbCrLf
    j = j & "  ""OriginalMessageId"": """ & EscapeJson(msgId) & """," & vbCrLf
    j = j & "  ""Attachment"": ""text/plain""" & vbCrLf
    j = j & "}"

    BuildXARFJson = j
End Function

Function EscapeJson(s As String) As String
    s = Replace(s, "\", "\\")
    s = Replace(s, """", "\""")
    s = Replace(s, vbCrLf, "\n")
    s = Replace(s, vbCr, "\n")
    s = Replace(s, vbLf, "\n")
    EscapeJson = s
End Function

Sub SaveToFile(content As String, filePath As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Dim f As Object
    Set f = fso.CreateTextFile(filePath, True, False)  ' overwrite, ASCII
    f.Write content
    f.Close
End Sub

Function GetReporterEmail() As String
    On Error Resume Next
    ' Walk all accounts, prefer IMAP/POP SMTP address
    Dim acc As Outlook.Account
    For Each acc In Application.Session.Accounts
        If acc.SmtpAddress <> "" Then
            GetReporterEmail = acc.SmtpAddress
            Exit Function
        End If
    Next acc
    ' Fallback for Exchange
    GetReporterEmail = Application.Session.CurrentUser.Address
    On Error GoTo 0
End Function

Function GetReporterOrg() As String
    On Error Resume Next
    GetReporterOrg = Application.Session.CurrentUser.Name
    If GetReporterOrg = "" Then GetReporterOrg = "Unknown"
    On Error GoTo 0
End Function
