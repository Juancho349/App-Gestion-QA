# Gestor QA — prototipo local

Aplicación local Angular + Node.js. Consulta Azure DevOps en modo de solo lectura para cargar una Feature, sus historias hijas, bugs y Test Cases en tareas de pruebas relacionadas. Los casos se preparan localmente y se descargan como Excel; no se crean ni modifican en Azure DevOps.

## Configurar Azure DevOps

1. Copia `.env.example` como `.env` en esta carpeta.
2. Completa `ADO_PATH` con la URL HTTPS de la organización de Azure DevOps y `ADO_PAT` con el token de lectura.
3. No compartas el `.env`: está excluido de Git. El token solo lo lee el servidor Node.

## Iniciar

Requisitos: Node.js 24 o compatible con `--env-file-if-exists`.

Abre dos terminales en esta carpeta:

```powershell
npm run start:api
```

```powershell
npm start
```

Abre `http://127.0.0.1:4200/`.

## Test cases y Excel

1. Crea o abre un expediente y selecciona una HU.
2. La pestaña **Test cases** muestra los Test Cases existentes en ADO, leídos desde tareas `[TP]` relacionadas con la HU. **Agregar al guion** los copia localmente; no modifica el elemento de ADO.
3. Usa **Nuevo caso** para escribir título, precondiciones y pasos con acción y resultado esperado.
4. Usa **Importar Excel** para cargar un guion externo con las columnas de la plantilla; las hojas deben incluir el ID de HU en el nombre o en los IDs de caso. Si el libro tiene una sola hoja sin HU identificable, se usa la HU seleccionada. Los IDs se conservan cuando siguen el formato `<ID-HU>-<consecutivo de tres dígitos>`; los demás quedan como referencia y reciben un ID local.\r\n5. Usa **Exportar a Excel** para descargar el guion de la Feature. El archivo usa `templates/PlantillaTP.xlsx` y crea una hoja por HU.

Los IDs del Excel siguen el formato `<ID-HU>-<consecutivo de tres dígitos>`. Los borradores se guardan en el navegador actual. Los casos incompletos se omiten al exportar. Desde el tablero se puede eliminar un expediente local; eso borra sus borradores y avance locales, sin tocar Azure DevOps.

## Alcance actual

La consulta de Azure DevOps es de solo lectura. El expediente, avance y casos locales se guardan en el navegador actual. La importación de Excel de test cases ya está disponible; el informe de fin de pruebas, OneDrive, correo, Excel compartido y SVN siguen pendientes.

