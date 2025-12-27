<%@ Language=VBScript %>
<%
Option Explicit
Const ADS_SECURE_AUTHENTICATION = 1

Dim ns, ou, usr, cn, sam

On Error Resume Next
Set ns = GetObject("LDAP:")
Set ou = ns.OpenDSObject( _
    "LDAP://DC-ACME/OU=UsersASP,DC=acme,DC=net", _
    "ACME\Administrator", _
    "Ferruzca2812!", _
    ADS_SECURE_AUTHENTICATION)

If Err.Number <> 0 Then
    Response.Write "ERROR BIND: " & Err.Number & " - " & Err.Description
    Response.End
End If
On Error GoTo 0

Response.Write "Bind OK<br/><br/>"

For Each usr In ou
    If LCase(usr.Class) = "user" Then
        cn = ""
        sam = ""
        On Error Resume Next
        cn = usr.Get("cn")
        sam = usr.Get("sAMAccountName")
        On Error GoTo 0
        Response.Write cn & " | " & sam & "<br/>"
    End If
Next

Set ou = Nothing
Set ns = Nothing
%>
