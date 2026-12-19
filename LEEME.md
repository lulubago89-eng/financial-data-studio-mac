# Actualización 0.3
Consulta LEEME_V03.txt y RESULTADOS_PRUEBAS.md para la nueva versión. Los flujos GitHub incluyen Windows y Mac.

# Compilar Financial Data Studio para Mac SIN tener una Mac

Esta carpeta contiene el código y un workflow de GitHub Actions que creará dos aplicaciones separadas en máquinas macOS virtuales de GitHub. **No ejecutes COMPILAR_MAC.command en Windows**. La compilación se realizará en servidores Mac y desde Windows descargarás los ZIP finales. El programa instalado por los alumnos consulta las fuentes oficiales directamente; no depende de GitHub para funcionar cada trimestre.

## Opción recomendada: con Codex en tu Windows

1. Descomprime este ZIP en una carpeta nueva. En Codex abre esa carpeta como proyecto local.
2. Pega este prompt:

> Esta computadora es Windows. NO ejecutes COMPILAR_MAC.command aquí. Usa el workflow .github/workflows/compilar-mac.yml incluido. Comprueba si GitHub CLI (`gh`) y Git están instalados y si mi cuenta está autenticada; si no, guíame para iniciar sesión de manera segura. Crea un repositorio NUEVO llamado financial-data-studio-mac, privado de manera predeterminada, sin sobrescribir repositorios existentes. Antes de lanzar la compilación comprueba los minutos disponibles de GitHub Actions y consúltame si habrá un cargo o si quieres cambiar la visibilidad. Sube el contenido completo de esta carpeta, incluida `.github/workflows/compilar-mac.yml`, a su rama principal. Ejecuta el workflow manual Compilar Financial Data Studio para Mac usando GitHub Actions, espera ambos trabajos (Apple Silicon e Intel), lee los logs si fallan, corrige los problemas de compilación sin modificar el motor financiero salvo que sea necesario, y descarga los dos artefactos. Entrega únicamente los ZIP interiores FinancialDataStudio_Alumnos_Mac_AppleSilicon.zip y FinancialDataStudio_Alumnos_Mac_Intel.zip en mi carpeta local. No publiques el código ni credenciales sin mi aprobación. No desactives la verificación de certificados ni Gatekeeper. Indica qué pruebas pasaron y qué queda pendiente de verificar en una Mac real.

3. Si Codex te solicita iniciar sesión, utiliza la autenticación normal de GitHub, no pegues un token en la conversación ni lo guardes en archivos del proyecto. Si solicita acceso a repositorios, autoriza solo el repositorio nuevo cuando sea posible.
4. Al finalizar, comprueba que GitHub Actions muestre ambos trabajos exitosos y que ambos ZIP estén descargados.

## Alternativa: interfaz de GitHub

- Crea un repositorio nuevo en GitHub. Privado si no quieres publicar el código; verifica tu cuota de Actions. En repositorios públicos los runners estándar pueden ser gratuitos, pero el código queda públicamente accesible. No cambies a público sin decidirlo conscientemente.
- Publica todos los archivos de la carpeta (incluida la carpeta oculta `.github`); se recomienda Git o Codex para incluir correctamente los archivos ocultos.
- Abre el repositorio > pestaña **Actions** > **Compilar Financial Data Studio para Mac** > **Run workflow**.
- Cuando ambos trabajos aparezcan verdes, abre esa ejecución y localiza **Artifacts**. Descarga los dos artefactos. GitHub los entrega en un ZIP exterior; extrae este ZIP para encontrar el ZIP interior que debes compartir:
  - FinancialDataStudio_Alumnos_Mac_AppleSilicon.zip
  - FinancialDataStudio_Alumnos_Mac_Intel.zip
- Los artefactos de esta ejecución se conservan 14 días; descárgalos y guárdalos.

## Verificación y límites

El workflow prueba el motor, firmas locales, empaquetado y un autodiagnóstico ejecutado desde cada binario (Tcl, certificados SSL y exportación de un XLSX sintético). Esto no verifica la GUI completa ni una descarga real desde una Mac física; pide a un alumno con cada arquitectura que compruebe que abre la app, descarga una empresa de EE. UU. y una de México, y reabre el Excel antes de distribuir masivamente.

Los paquetes usan firma local ad-hoc, no notarización de Apple. Si Gatekeeper o TI bloquea la app, no deshabiliten protecciones; consulten a TI o usen la futura versión web. El workflow usa runners macOS 15 de GitHub; el soporte de versiones antiguas de macOS requiere verificación separada.

El motor permanece igual que la versión 0.2: se agregó el almacén CA de certifi para HTTPS verificable en el binario y un autodiagnóstico local. Precios de mercado, WACC y valuación no incluidos. Los faltantes de etiquetas no se sustituyen por números inventados. Consulta `RESULTADOS_PRUEBAS.md` para la prueba previa de cobertura de 20 empresas.

Fuentes: https://docs.github.com/en/actions/reference/runners/github-hosted-runners / https://docs.github.com/en/actions/how-tos/manage-workflow-runs/download-workflow-artifacts / https://pyinstaller.org/en/stable/feature-notes.html
