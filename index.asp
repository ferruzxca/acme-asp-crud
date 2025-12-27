<%@ Language=VBScript %>
<%
Option Explicit
Const ADS_SECURE_AUTHENTICATION = 1

Dim ns, ou, usr, cn, sam, descr, hay

On Error Resume Next
Set ns = GetObject("LDAP:")
Set ou = ns.OpenDSObject( _
    "LDAP://DC-ACME/OU=UsersASP,DC=acme,DC=net", _
    "ACME\Administrator", _
    "Ferruzca2812!", _
    ADS_SECURE_AUTHENTICATION)

If Err.Number <> 0 Then
    Response.Write "ERROR GETUSERSOU: " & Err.Number & " - " & Err.Description
    Response.End
End If
On Error GoTo 0

hay = False
%>
<html>
<head>
    <title>ASP CRUD - Usuarios ACME</title>
    <meta charset="utf-8" />
    <style>
        body {
            font-family: "Segoe UI", Arial, sans-serif;
            background-color: #f4f6f9;
            margin: 0;
            padding: 0;
        }
        .page-header {
            background: linear-gradient(90deg,#0052a3,#007acc);
            color: #ffffff;
            padding: 20px 40px;
        }
        .page-header h1 {
            margin: 0;
            font-size: 26px;
            font-weight: 600;
        }
        .page-header span {
            font-size: 13px;
            opacity: 0.9;
        }
        .container {
            max-width: 1000px;
            margin: 30px auto 40px auto;
            background-color: #ffffff;
            border-radius: 8px;
            box-shadow: 0 4px 12px rgba(0,0,0,0.06);
            padding: 25px 30px 30px 30px;
        }
        .toolbar {
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-bottom: 18px;
        }
        .toolbar-title {
            font-size: 18px;
            font-weight: 600;
            color: #333333;
        }
        .btn {
            display: inline-block;
            padding: 8px 16px;
            border-radius: 4px;
            text-decoration: none;
            font-size: 14px;
            font-weight: 500;
        }
        .btn-primary {
            background-color: #007acc;
            color: #ffffff;
        }
        .btn-primary:hover {
            background-color: #005fa0;
        }
        .btn-link {
            color: #007acc;
            text-decoration: none;
        }
        .btn-link:hover {
            text-decoration: underline;
        }
        table {
            width: 100%;
            border-collapse: collapse;
            font-size: 14px;
        }
        th, td {
            padding: 10px 8px;
            text-align: left;
        }
        th {
            background-color: #f0f4f8;
            color: #333333;
            border-bottom: 1px solid #d6dde7;
        }
        tr:nth-child(even) td {
            background-color: #fafbfc;
        }
        tr:nth-child(odd) td {
            background-color: #ffffff;
        }
        td {
            border-bottom: 1px solid #eef1f5;
            color: #444444;
        }
        .actions a {
            margin-right: 6px;
            font-size: 13px;
        }
        .actions a:first-child {
            color: #007acc;
        }
        .actions a:last-child {
            color: #cc0033;
        }
        .empty-row td {
            text-align: center;
            color: #777777;
            font-style: italic;
        }
    </style>
</head>
<body>
    <div class="page-header">
        <h1>Administración de Usuarios</h1>
        <span>OU=UsersASP, dominio ACME.NET</span>
    </div>

    <div class="container">
        <div class="toolbar">
            <div class="toolbar-title">Listado de cuentas</div>
            <div>
                <a class="btn btn-primary" href="createUser.asp">+ Nuevo usuario</a>
            </div>
        </div>

        <table>
            <tr>
                <th>Nombre para mostrar (CN)</th>
                <th>Usuario</th>
                <th>Descripción</th>
                <th style="width: 210px;">Acciones</th>
            </tr>
<%
For Each usr In ou
    If LCase(usr.Class) = "user" Then
        hay = True

        cn = ""
        sam = ""
        descr = ""

        On Error Resume Next
        cn = usr.Get("cn")
        sam = usr.Get("sAMAccountName")
        descr = usr.Get("description")
        On Error GoTo 0
%>
            <tr>
                <td><%= cn %></td>
                <td><%= sam %></td>
                <td><%= descr %></td>
                <td class="actions">
                    <a href="resetPassword.asp?cn=<%= Server.URLEncode(cn) %>">Reset password</a>
                    <a href="deleteUser.asp?cn=<%= Server.URLEncode(cn) %>">Eliminar cuenta</a>
                </td>
            </tr>
<%
    End If
Next

If Not hay Then
%>
            <tr class="empty-row">
                <td colspan="4">No hay usuarios registrados en la OU UsersASP.</td>
            </tr>
<%
End If

Set ou = Nothing
Set ns = Nothing
%>
        </table>
    </div>
</body>
</html>
