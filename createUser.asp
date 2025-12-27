<%@ Language=VBScript %>
<%
Option Explicit
Const ADS_SECURE_AUTHENTICATION = 1

Dim mode, message
Dim cn, sam, descr, pwd
Dim ns, ou, usr

mode = Request("mode")
message = ""

If mode = "save" Then
    cn = Trim(Request.Form("cn"))
    sam = Trim(Request.Form("sam"))
    descr = Trim(Request.Form("descr"))
    pwd = Trim(Request.Form("pwd"))

    If cn <> "" And sam <> "" And pwd <> "" Then
        On Error Resume Next
        Set ns = GetObject("LDAP:")
        Set ou = ns.OpenDSObject( _
            "LDAP://DC-ACME/OU=UsersASP,DC=acme,DC=net", _
            "ACME\Administrator", _
            "Ferruzca2812!", _
            ADS_SECURE_AUTHENTICATION)

        Set usr = ou.Create("user", "CN=" & cn)
        usr.Put "sAMAccountName", sam
        usr.Put "userPrincipalName", sam & "@acme.net"
        usr.Put "displayName", cn
        If descr <> "" Then usr.Put "description", descr
        usr.SetInfo
        usr.SetPassword pwd
        usr.Put "userAccountControl", 512
        usr.SetInfo

        If Err.Number = 0 Then
            message = "Usuario creado correctamente."
        Else
            message = "Error al crear usuario: " & Err.Number & " - " & Err.Description
        End If

        On Error GoTo 0
        Set usr = Nothing
        Set ou = Nothing
        Set ns = Nothing
    Else
        message = "CN, usuario y contraseña son obligatorios."
    End If
End If
%>
<html>
<head>
    <title>Crear usuario</title>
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
            max-width: 650px;
            margin: 30px auto 40px auto;
            background-color: #ffffff;
            border-radius: 8px;
            box-shadow: 0 4px 12px rgba(0,0,0,0.06);
            padding: 25px 30px 30px 30px;
        }
        .form-title {
            font-size: 18px;
            font-weight: 600;
            margin-bottom: 18px;
            color: #333333;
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
        input[type="text"],
        input[type="password"] {
            width: 100%;
            box-sizing: border-box;
            padding: 8px 10px;
            border-radius: 4px;
            border: 1px solid #ccd3dd;
            font-size: 14px;
            margin-bottom: 14px;
        }
        input[type="text"]:focus,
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
        <h1>Nuevo usuario de dominio</h1>
    </div>

    <div class="container">
        <div class="form-title">Captura de datos</div>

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
%>

        <form method="post" action="createUser.asp?mode=save">
            <label>Nombre para mostrar (CN)</label>
            <input type="text" name="cn" />

            <label>Usuario (sAMAccountName)</label>
            <input type="text" name="sam" />

            <label>Descripción</label>
            <input type="text" name="descr" />

            <label>Contraseña inicial</label>
            <input type="password" name="pwd" />

            <div class="actions">
                <input class="btn btn-primary" type="submit" value="Crear usuario" />
                <a class="btn btn-secondary" href="index.asp">Volver al listado</a>
            </div>
        </form>
    </div>
</body>
</html>
