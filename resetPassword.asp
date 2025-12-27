<%@ Language=VBScript %>
<%
Option Explicit
Const ADS_SECURE_AUTHENTICATION = 1

Dim cn, mode, message
Dim pwd, path
Dim ns, usr

cn = Request("cn")
mode = Request("mode")
message = ""

If mode = "save" Then
    pwd = Trim(Request.Form("pwd"))
    If cn <> "" And pwd <> "" Then
        path = "LDAP://DC-ACME/CN=" & cn & ",OU=UsersASP,DC=acme,DC=net"
        On Error Resume Next
        Set ns = GetObject("LDAP:")
        Set usr = ns.OpenDSObject( _
            path, _
            "ACME\Administrator", _
            "Ferruzca2812!", _
            ADS_SECURE_AUTHENTICATION)

        usr.SetPassword pwd
        usr.SetInfo

        If Err.Number = 0 Then
            message = "Contraseña actualizada correctamente para " & cn
        Else
            message = "Error al cambiar la contraseña: " & Err.Number & " - " & Err.Description
        End If

        On Error GoTo 0
        Set usr = Nothing
        Set ns = Nothing
    Else
        message = "Debe indicar el nuevo password."
    End If
End If
%>
<html>
<head>
    <title>Reset password</title>
    <meta charset="utf-8" />
    <style>
        body {
            font-family: "Segoe UI", Arial, sans-serif;
            background-color: #f4f6f9;
            margin: 0;
        }
        .page-header {
            background: linear-gradient(90deg,#0052a3,#007acc);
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
        .info-user {
            font-size: 14px;
            margin-bottom: 12px;
            color: #444444;
        }
        .info-user span {
            font-weight: 600;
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
        label {
            display: block;
            font-size: 14px;
            font-weight: 500;
            margin-bottom: 4px;
            color: #333333;
        }
        input[type="password"] {
            width: 100%;
            box-sizing: border-box;
            padding: 8px 10px;
            border-radius: 4px;
            border: 1px solid #ccd3dd;
            font-size: 14px;
            margin-bottom: 14px;
        }
        input[type="password"]:focus {
            outline: none;
            border-color: #007acc;
            box-shadow: 0 0 0 2px rgba(0,122,204,0.15);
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
        .btn-primary {
            background-color: #007acc;
            color: #ffffff;
            border: none;
        }
        .btn-primary:hover {
            background-color: #005fa0;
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
        <h1>Reset de contraseña</h1>
    </div>

    <div class="container">
        <div class="info-user">
            Usuario seleccionado: <span><%= cn %></span>
        </div>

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
End If

If message = "" Or InStr(1, message, "Error", vbTextCompare) > 0 Then
%>
        <form method="post" action="resetPassword.asp?mode=save&cn=<%= Server.URLEncode(cn) %>">
            <label>Nuevo password</label>
            <input type="password" name="pwd" />

            <div class="actions">
                <input class="btn btn-primary" type="submit" value="Actualizar password" />
                <a class="btn btn-secondary" href="index.asp">Volver al listado</a>
            </div>
        </form>
<%
Else
%>
        <div class="actions">
            <a class="btn btn-secondary" href="index.asp">Volver al listado</a>
        </div>
<%
End If
%>
    </div>
</body>
</html>
