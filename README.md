# ASP Classic CRUD contra Active Directory (Práctica 5)

Laboratorio de integración entre:

- Active Directory sobre Windows Server 2022 (DC-ACME)
- IIS con ASP clásico (IIS-ASP)
- Cliente Windows 10 cableado (W10-WIRED)
- Cliente Android inalámbrico

El objetivo es administrar usuarios de la OU `UsersASP` del dominio `acme.net` desde un sitio web ASP clásico, y validar que esos usuarios puedan iniciar sesión en el dominio.

## Topología

Red lógica de laboratorio:

- Red: `192.168.100.0/24`
- Controlador de dominio + DNS: `DC-ACME` → `192.168.100.20`
- Servidor IIS con ASP: `IIS-ASP` → `192.168.100.30`
- Cliente Windows 10 cableado: `W10-WIRED` → `192.168.100.10` (ejemplo)
- Cliente Android inalámbrico: `192.168.100.50` (ejemplo)

Dominio: `acme.net`  
OU objetivo: `OU=UsersASP,DC=acme,DC=net`

## Requisitos

- VMware Fusion o similar, con red compartida entre las VMs y el Android (a través del módem Wi-Fi).
- ISOs de:
  - Windows Server 2022 (para DC-ACME y IIS-ASP)
  - Windows 10 / 11 (para W10-WIRED)
- Active Directory Domain Services instalado en `DC-ACME`.
- DNS integrado en el dominio.
- IIS con ASP clásico instalado en `IIS-ASP`.

## Configuración resumida de las VMs

### DC-ACME (Controlador de dominio + DNS)

- Windows Server 2022 Desktop Experience.
- Nombre de equipo: `DC-ACME`.
- IP estática: `192.168.100.20`
  - Máscara: `255.255.255.0`
  - Gateway: `192.168.100.1` (módem)
  - DNS preferido: `192.168.100.20` (a sí mismo)
- Rol AD DS y DNS instalados.
- Dominio creado: `acme.net`.
- OU creada: `UsersASP` directamente bajo `acme.net`.

### IIS-ASP (IIS con ASP clásico)

- Windows Server 2022 Desktop Experience.
- Nombre de equipo: `IIS-ASP`.
- Miembro del dominio `acme.net`.
- IP estática: `192.168.100.30`
  - Máscara: `255.255.255.0`
  - Gateway: `192.168.100.1`
  - DNS preferido: `192.168.100.20`
- Roles:
  - Web Server (IIS)
  - Application Development: ASP, ASP.NET 4.8, .NET Extensibility 4.8, ISAPI Extensions, ISAPI Filters
- HTTP habilitado en el firewall (TCP 80).

Los archivos ASP de este repositorio se copian en:

```text
C:\inetpub\wwwroot\aspcrud
```

y se exponen via `Default Web Site` como:

```text
http://IIS-ASP/aspcrud/index.asp
```

o por IP:

```text
http://192.168.100.30/aspcrud/index.asp
```

### W10-WIRED (cliente cableado)

- Windows 10/11.
- IP estática: `192.168.100.10`
  - Máscara: `255.255.255.0`
  - Gateway: `192.168.100.1`
  - DNS: `192.168.100.20`
- Unido al dominio `acme.net`.
- Se utiliza para validar que los usuarios creados en el sitio ASP pueden iniciar sesión en el dominio.

### Android (cliente inalámbrico)

Conectado al mismo Wi-Fi que el módem que sirve a las VMs.

Configuración IP estática recomendada:

- IP: `192.168.100.50`
- Máscara: `255.255.255.0`
- Gateway: `192.168.100.1`
- DNS 1: `192.168.100.20`
- DNS 2: (opcional) `8.8.8.8`

Desde el navegador de Android se consume:

```text
http://192.168.100.30/aspcrud/index.asp
```

para hacer CRUD de usuarios.

## Archivos incluidos

En la raíz del proyecto:

- `index.asp`  
  Listado de usuarios de la OU `UsersASP`, con enlace a crear, resetear contraseña y eliminar.

- `createUser.asp`  
  Alta de usuarios en la OU `UsersASP`. Captura:
  - CN (nombre para mostrar)
  - `sAMAccountName` (usuario)
  - Descripción
  - Contraseña inicial

- `resetPassword.asp`  
  Cambio de contraseña para un usuario existente, identificado por CN.

- `deleteUser.asp`  
  Eliminación de una cuenta de usuario en la OU `UsersASP`.

- `testAD2.asp`  
  Página de prueba para verificar el bind contra Active Directory y listar usuarios básicos.

Todos los archivos usan ASP clásico (VBScript) y diseño con CSS inline pensado para un entorno tipo empresarial (tipografía Segoe UI, headers azules, botones, tarjetas).

## Credenciales de servicio en el código

El código se conecta a Active Directory usando una cuenta de dominio:

- Usuario: `ACME\Administrator`
- Password: `Ferruzca2812!`

En un entorno real estas credenciales deben:

- Cambiarse por una cuenta de servicio con privilegios limitados.
- Nunca almacenarse en texto plano.
- Gestionarse mediante mecanismos seguros.

En este laboratorio educativo se dejan explícitas para simplificar la práctica.

## Instalación rápida

1. Crear la OU `UsersASP` en `acme.net` desde DC-ACME.
2. Unir el servidor `IIS-ASP` al dominio `acme.net`.
3. Activar IIS con ASP clásico en `IIS-ASP`.
4. Crear carpeta:

   ```text
   C:\inetpub\wwwroot\aspcrud
   ```

5. Copiar todos los `.asp` de este repositorio dentro de esa carpeta.
6. Desde cualquier cliente de la red (W10 o Android):

   ```text
   http://192.168.100.30/aspcrud/index.asp
   ```

7. Crear un usuario de prueba con `createUser.asp`.
8. Validar que el usuario aparece en `index.asp` y en la consola de AD (`Active Directory Users and Computers`).
9. Desde W10-WIRED, iniciar sesión en el dominio con ese usuario para cerrar el ciclo de la práctica.

## Uso

- Alta de usuario: `createUser.asp`
- Listado y navegación: `index.asp`
- Reset de contraseña: enlace desde `index.asp` hacia `resetPassword.asp`
- Eliminación de usuario: enlace desde `index.asp` hacia `deleteUser.asp`

Este proyecto está pensado como material de práctica de laboratorio para cursos de:
- Administración de redes
- Servidores Windows
- IIS y aplicaciones clásicas
- Integración de servicios web con Active Directory
