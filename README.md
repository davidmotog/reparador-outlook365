# Reparador Outlook365

Herramienta independiente para Windows que renueva la caché local de inicio de sesión cuando Outlook muestra el error **1200**, la etiqueta **657rx** o el código **80090016**. Conserva las carpetas originales en un respaldo que puedes restaurar.

**[Descargar Reparador Outlook365 para Windows](https://github.com/davidmotog/reparador-outlook365/releases/latest/download/Reparador-Outlook365.exe)** · [Ver la última versión](https://github.com/davidmotog/reparador-outlook365/releases/latest)

## Reparar el inicio de sesión

1. Abre el ejecutable desde la cuenta de Windows donde falla Outlook.
2. Cierra Outlook, Teams y las demás aplicaciones de Office. **Diagnosticar** comprueba qué cachés existen y muestra las aplicaciones que siguen abiertas.
3. Pulsa **Reparar inicio de sesión** y confirma. La herramienta mueve `OneAuth` e `IdentityCache`, si existen, a una carpeta fechada en `%LOCALAPPDATA%\Microsoft\ReparadorOutlook365`.
4. Reinicia Windows, abre Outlook e inicia sesión. Otras aplicaciones de Microsoft también pueden pedir que vuelvas a identificarte.

Para guardar la caché activa antes de aplicar cambios, cierra las aplicaciones y pulsa **Crear copia de seguridad**. La copia aparece en la lista de respaldos. Puedes seguir usando Outlook sin reiniciar después de crearla.

Para deshacer el cambio, cierra las aplicaciones, escoge un respaldo y pulsa **Restaurar respaldo**. Si Windows ya generó una caché nueva, la herramienta la conserva en otro respaldo. Las copias se quedan en el perfil local de Windows y contienen datos de inicio de sesión.

Si persiste el fallo, el enlace de ayuda de la ventana abre las instrucciones de Microsoft sobre autenticación y el componente WAM. [Guía oficial de Microsoft](https://learn.microsoft.com/es-es/troubleshoot/microsoft-365/admin/authentication/automatic-authentication-fails)

## Verificar la descarga

Desde PowerShell, calcula el SHA-256 del ejecutable y compáralo con el valor de [SHA256SUMS.txt](https://github.com/davidmotog/reparador-outlook365/releases/latest/download/SHA256SUMS.txt) de la misma versión.

    Get-FileHash .\Reparador-Outlook365.exe -Algorithm SHA256

## Compilar

Ejecuta `.\Compilar.ps1` desde Windows PowerShell 5.1. Usa el compilador incluido en .NET Framework y genera `Reparador Outlook365.exe` en la misma carpeta.
