<%@ Language=VBScript %>
<%
Option Explicit
Const ADS_SECURE_AUTHENTICATION = 1

Dim cn, mode, message
Dim ns, ou

cn = Request("cn")
mode = Request("mode")
message = ""

If mode = "confirm" Then
    If cn <> "" Then
        On Error Resume Next
        Set ns = GetObject("LDAP:")
        Set ou = ns.OpenDSObject( _
            "LDAP://DC-ACME/OU=UsersASP,DC=acme,DC=net", _
            "ACME\Administrator", _
            "Ferruzca2812!", _
            ADS_SECURE_AUTHENTICATION)

        ou.Delete "user", "CN=" & cn

        If Err.Number = 0 Then
            message = "Usuario " & cn & " eliminado correctamente."
        Else
            message = "Error al eliminar usuario: " & Err.Number & " - " & Err.Description
        End If

        On Error GoTo 0
        Set ou = Nothing
        Set ns = Nothing
    Else
        message = "No se indicó CN."
    End If
End If
%>
<html>
<head>
    <title>Eliminar usuario</title>
    <meta charset="utf-8" />
    <style>
        body {
            font-family: "Segoe UI", Arial, sans-serif;
            background-color: #f4f6f9;
            margin: 0;
        }
        .page-header {
            background: linear-gradient(90deg,#b00020,#d32f2f);
            color: #ffffff;
            padding: 20px 40px;
        }
        .page-header h1 {
            margin: 0;
            font-size: 24px;
            font-weight: 600;
        }
        .container {
            max-width: 550px;
            margin: 30px auto 40px auto;
            background-color: #ffffff;
            border-radius: 8px;
            box-shadow: 0 4px 12px rgba(0,0,0,0.06);
            padding: 25px 30px 30px 30px;
        }
        .warning {
            padding: 12px 14px;
            border-radius: 4px;
            background-color: #fff3cd;
            border: 1px solid #ffe08a;
            color: #8a6d1f;
            margin-bottom: 18px;
            font-size: 14px;
        }
        .message-ok {
            padding: 10px 12px;
            border-radius: 4px;
            background-color: #e6f6ea;
            border: 1px solid #8fd19e;
            color: #1f7a36;
            margin-bottom: 16px;
            font-size: 14px;
        }
        .message-error {
            padding: 10px 12px;
            border-radius: 4px;
            background-color: #fdeceb;
            border: 1px solid #f5a3a0;
            color: #b3261e;
            margin-bottom: 16px;
            font-size: 14px;
        }
        .user-name {
            font-weight: 600;
        }
        .actions {
            margin-top: 10px;
        }
        .btn {
            display: inline-block;
            padding: 8px 16px;
            border-radius: 4px;
            text-decoration: none;
            font-size: 14px;
            font-weight: 500;
            cursor: pointer;
        }
        .btn-danger {
            background-color: #d32f2f;
            color: #ffffff;
            border: none;
        }
        .btn-danger:hover {
            background-color: #b71c1c;
        }
        .btn-secondary {
            background-color: #e6e9ee;
            color: #333333;
        }
        .btn-secondary:hover {
            background-color: #d4d8df;
        }
    </style>
</head>
<body>
    <div class="page-header">
        <h1>Eliminar usuario</h1>
    </div>

    <div class="container">
<%
If message <> "" Then
    If InStr(1, message, "Error", vbTextCompare) > 0 Then
%>
        <div class="message-error"><%= message %></div>
<%
    Else
%>
        <div class="message-ok"><%= message %></div>
<%
    End If
%>
        <div class="actions">
            <a class="btn btn-secondary" href="index.asp">Volver al listado</a>
        </div>
<%
Else
%>
        <div class="warning">
            ¿Realmente deseas eliminar la cuenta de dominio
            <span class="user-name"><%= cn %></span>?<br />
            Esta acción no se puede deshacer.
        </div>
        <div class="actions">
            <a class="btn btn-danger" href="deleteUser.asp?mode=confirm&cn=<%= Server.URLEncode(cn) %>">Sí, eliminar usuario</a>
            <a class="btn btn-secondary" href="index.asp">Cancelar</a>
        </div>
<%
End If
%>
    </div>
</body>
</html>
