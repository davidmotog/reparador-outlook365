# Reparador Outlook365

La esquina inferior derecha de la ventana principal muestra la versión del ejecutable que tienes abierto.

Herramienta independiente para Windows que renueva la caché local de inicio de sesión cuando Outlook muestra el error **1200**, la etiqueta **657rx** o el código **80090016**. Conserva las carpetas originales en un respaldo que puedes restaurar.

**[Descargar Reparador Outlook365 para Windows](https://github.com/davidmotog/reparador-outlook365/releases/latest/download/Reparador-Outlook365.exe)** · [Ver la última versión](https://github.com/davidmotog/reparador-outlook365/releases/latest)

Si Windows impide abrir el archivo, consulta [qué hacer si Windows 11 bloquea el ejecutable](#si-windows-11-bloquea-el-ejecutable).

## Reparar el inicio de sesión

1. Abre el ejecutable desde la cuenta de Windows donde falla Outlook.
2. Cierra Outlook, Teams y las demás aplicaciones de Office. **Diagnosticar** comprueba qué cachés existen y muestra las aplicaciones que siguen abiertas.
3. Pulsa **Reparar inicio de sesión** y confirma. La herramienta mueve `OneAuth` e `IdentityCache`, si existen, a una carpeta fechada en `%LOCALAPPDATA%\Microsoft\ReparadorOutlook365`.
4. Reinicia Windows, abre Outlook e inicia sesión. Otras aplicaciones de Microsoft también pueden pedir que vuelvas a identificarte.

Para guardar la caché activa antes de aplicar cambios, cierra las aplicaciones y pulsa **Crear copia de seguridad**. La copia aparece en la lista de respaldos. Puedes seguir usando Outlook sin reiniciar después de crearla.

Para deshacer el cambio, cierra las aplicaciones, escoge un respaldo y pulsa **Restaurar respaldo**. Si Windows ya generó una caché nueva, la herramienta la conserva en otro respaldo. Las copias se quedan en el perfil local de Windows y contienen datos de inicio de sesión.

Si persiste el fallo, el enlace de ayuda de la ventana abre las instrucciones de Microsoft sobre autenticación y el componente WAM. [Guía oficial de Microsoft](https://learn.microsoft.com/es-es/troubleshoot/microsoft-365/admin/authentication/automatic-authentication-fails)

## Error CAA50021 de Office

1. Abre el programa en la sesión de Windows afectada, cierra Office y Teams y pulsa **Error CAA50021…**.
2. Elige una credencial genérica de `MicrosoftOffice16`. Comprueba el usuario y el destino completos. Si reconoces la entrada afectada, pulsa **Quitar credencial** y confirma. Si no hay entradas o no sabes cuál corresponde, omite este paso.
3. En el siguiente desplegable, indica si usas la misma cuenta para iniciar sesión en Windows. Solo si es una cuenta adicional se habilita **Abrir cuentas de Windows**. Revisa allí la conexión antes de desconectarla. Conserva la cuenta de inicio de sesión y consulta con TI si la conexión gestiona el equipo.
4. Si hiciste cambios, guarda tu trabajo, reinicia Windows y vuelve a iniciar sesión en Office.

La selección inicial está vacía. La herramienta comprueba de nuevo la entrada antes de quitarla. Los respaldos de caché no restauran credenciales del Administrador de credenciales. El asistente no desconecta cuentas ni reinicia el equipo automáticamente.

## Si Windows 11 bloquea el ejecutable

La descarga de GitHub se distribuye sin firma digital. Si aparece **Control inteligente de aplicaciones**, Windows ha bloqueado el archivo antes de iniciar el programa. Este control se aplica a nivel de equipo y carece de excepciones para aplicaciones individuales. Puedes comprobar su estado en **Seguridad de Windows → Control de aplicaciones y navegador → Configuración de Control inteligente de aplicaciones**. [Preguntas frecuentes de Microsoft](https://support.microsoft.com/es-es/windows/security/threat-malware-protection/smart-app-control-frequently-asked-questions)

Si aparece **Windows protegió su PC** o **Editor desconocido** en un aviso de **Microsoft Defender SmartScreen**, se trata de la comprobación de reputación del archivo y del editor. [Cómo funciona SmartScreen](https://learn.microsoft.com/es-es/windows/apps/package-and-deploy/smartscreen-reputation)

Descarga el archivo desde los enlaces oficiales de este repositorio y [comprueba su SHA-256](#verificar-la-descarga). La suma comprueba la integridad del archivo. Para identificar al editor, Windows usa una firma de código de confianza. Si el aviso persiste, informa del mensaje exacto y de la versión de Windows. Si el equipo está administrado por una empresa, consulta con su equipo de TI. [Informar de un bloqueo en GitHub](https://github.com/davidmotog/reparador-outlook365/issues) · [Firma para Control inteligente de aplicaciones](https://learn.microsoft.com/es-es/windows/apps/develop/smart-app-control/code-signing-for-smart-app-control)

## Verificar la descarga

Desde PowerShell, calcula el SHA-256 del ejecutable y compáralo con el valor de [SHA256SUMS.txt](https://github.com/davidmotog/reparador-outlook365/releases/latest/download/SHA256SUMS.txt) de la misma versión.

    Get-FileHash .\Reparador-Outlook365.exe -Algorithm SHA256

## Compilar

Ejecuta `.\Compilar.ps1` desde Windows PowerShell 5.1. Usa el compilador incluido en .NET Framework y genera `Reparador Outlook365.exe` en la misma carpeta.

## Code signing policy

El proyecto está preparado para solicitar la firma gratuita de [SignPath Foundation](https://signpath.org/). La aprobación del proyecto y la primera firma están pendientes. Las versiones actuales de GitHub se distribuyen sin firma.

El mantenedor del código y responsable de revisar cambios y aprobar solicitudes de firma es [davidmotog](https://github.com/davidmotog). El [flujo de GitHub Actions](.github/workflows/firma.yml) compila desde el repositorio y comprueba la firma Authenticode, el sello de tiempo y el editor antes de generar el SHA-256 del ejecutable firmado.

El diagnóstico y los respaldos se realizan en el equipo del usuario. El botón de ayuda abre la documentación de Microsoft en el navegador cuando el usuario pulsa el enlace.

## Licencia

El código de este proyecto se distribuye con la [licencia MIT](LICENSE). Los componentes de terceros conservan sus respectivas licencias.
