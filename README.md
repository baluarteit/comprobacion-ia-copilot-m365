# Comprobación gratuita de IA y Copilot para Microsoft 365

**Script gratuito de Baluarte IT.** En unos minutos revisa 5 puntos de tu Microsoft 365 que conviene tener bajo control antes de activar Copilot o permitir otras herramientas de IA, y genera un informe en español: qué está bien, qué no y cómo corregirlo.

- **Solo lectura.** No cambia nada en tu tenant. Puedes revisar el código: es un único archivo `.ps1`.
- **Pensado para la IA.** Copilot responde con todo lo que cada empleado puede abrir. Si algo está compartido de más, Copilot lo encuentra. Y una app de IA conectada al correo o a los archivos es un proveedor más que lee datos de la empresa.
- **En español**, con la referencia de cada punto (RGPD, decálogo de la AEPD sobre IA) y la corrección concreta.
- **Listas completas** de equipos, invitados y apps afectados, en archivos CSV.

Puedes ver un [informe de ejemplo con datos ficticios](docs/ejemplo-informe.html): descárgalo y ábrelo con el navegador.

> ¿Vas a desplegar Copilot o quieres poner orden en el uso de la IA? El **[kit IA y Copilot sin sustos](https://baluarteit.github.io/ia-copilot/)** de Baluarte IT revisa 23 puntos (enlaces abiertos en el registro de auditoría, comparticiones con toda la plantilla, uso real de las licencias de Copilot, etiquetas, DLP y retención), genera un informe para la dirección y el inventario de apps de IA, e incluye la política de uso de IA, la información a la plantilla, la formación en PowerPoint con test (artículo 4 del Reglamento de IA) y la guía paso a paso.

## Qué comprueba

| # | Comprobación | Por qué importa con IA |
|---|---|---|
| IA-01 | Nivel de compartición externa de SharePoint y OneDrive | Con enlaces "Cualquiera", un documento puede acabar fuera sin saber quién lo ve |
| IA-06 | Equipos de Teams y grupos de Microsoft 365 públicos | Los archivos de un equipo público los ve cualquier empleado, y Copilot los usa para responder a cualquiera |
| IA-08 | Invitados sin actividad en 90 días | Externos que ya no colaboran siguen viendo documentos internos |
| IA-11 | Apps de IA y de grabación de reuniones conectadas | "IA en la sombra": asistentes y grabadoras con acceso al correo, los archivos o el calendario |
| IA-12 | Autorización de apps reservada a los administradores | Si cualquiera puede autorizar apps, un clic basta para que una IA lea su correo para siempre |

IA-08 necesita Entra ID P1 para leer la actividad de los invitados. Si tu licencia no la incluye, aparece como "No disponible" y el resto sigue funcionando.

## Antes de empezar: abre PowerShell 7

El script no funciona en Windows PowerShell 5.1 (la consola azul que trae Windows).

1. Si no lo tienes, instálalo: `winget install --id Microsoft.PowerShell --source winget`
2. Abre "PowerShell 7" desde el menú Inicio o escribe `pwsh`.
3. Comprueba que `$PSVersionTable.PSVersion` empieza por 7.

## Instalación (una sola vez)

```powershell
Set-ExecutionPolicy -Scope CurrentUser RemoteSigned
Set-PSRepository PSGallery -InstallationPolicy Trusted
Install-Module Microsoft.Graph.Authentication, Microsoft.Graph.Users, Microsoft.Graph.Identity.DirectoryManagement -Scope CurrentUser -Force
```

Después, ve a la carpeta donde guardaste el script y desbloquéalo (Windows bloquea los archivos descargados):

```powershell
cd $HOME\Downloads
Unblock-File .\Invoke-IACopilotCheckGratis.ps1
```

## Uso

```powershell
.\Invoke-IACopilotCheckGratis.ps1
.\Invoke-IACopilotCheckGratis.ps1 -UserPrincipalName lector@tuempresa.es -OutputPath C:\IA\Informes
.\Invoke-IACopilotCheckGratis.ps1 -DiasInactividad 60
```

Usa una cuenta con el rol **Lector global**. La primera vez, Microsoft pide aceptar los permisos de lectura (User.Read.All, Directory.Read.All, Policy.Read.All, AuditLog.Read.All, Reports.Read.All, Organization.Read.All, Application.Read.All, Group.Read.All y SharePointTenantSettings.Read.All); varios requieren que un **administrador global** los apruebe una vez. Si no se aprueban, el script sigue con menos permisos y lo indica.

Usa siempre la misma carpeta de salida: el script compara cada ejecución con la anterior y marca lo que mejora o empeora.

## Qué genera

Una carpeta `Informe-IA-Gratis-AAAAMMDD-HHMM` con:

- `Informe.html`: el informe para leer o enviar.
- `Resumen.csv`: los 5 resultados.
- `detalle-IA-XX.csv`: la lista completa de equipos, invitados o apps afectados.
- `errores-tecnicos.txt`, solo si algo no se pudo leer.

El informe contiene nombres de cuentas, equipos y apps. Trátalo como información interna.

## Errores habituales

| Síntoma | Solución |
|---|---|
| "No se puede cargar el archivo ... no está firmado digitalmente" | `Unblock-File .\Invoke-IACopilotCheckGratis.ps1` |
| `Could not load file or assembly Microsoft.Graph...` | Reinstala los módulos con `-Force` y abre una consola nueva |
| No aparece la ventana de inicio de sesión | En Windows se usa el administrador de cuentas web (WAM): puede estar detrás de otras ventanas |
| Comprobaciones "No disponible" por permisos | Un administrador global debe aceptar los permisos de lectura una vez |

## Probarlo sin tenant

`pruebas/prueba-con-datos-ficticios.ps1` simula las respuestas de Microsoft Graph y genera un informe con datos inventados.

## Licencia y responsabilidad

El código tiene [licencia MIT](LICENSE): puedes usarlo, modificarlo y redistribuirlo citando la autoría.

El script se ofrece tal cual, sin garantía. Revisa el código antes de ejecutarlo y usa una cuenta de solo lectura. El resultado es orientativo y no sustituye a una auditoría ni a un asesoramiento jurídico. Microsoft 365, Copilot, Entra ID, SharePoint y Teams son marcas de Microsoft. Este proyecto no está afiliado a Microsoft.

## Sugerencias y errores

Abre una *issue* con la versión del script (sale al empezar la ejecución) y el mensaje de error. **No pegues datos de tu tenant**: ni nombres de cuentas, ni dominios, ni el informe.
