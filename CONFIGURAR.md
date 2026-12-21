# Plantas desde SharePoint

El mapa lee `plantas.json`. Cada 15 minutos, la acción **Sincronizar plantas desde SharePoint** lee la lista de SharePoint, ubica las direcciones nuevas o cambiadas (OpenStreetMap), guarda Latitud/Longitud en la lista y actualiza `plantas.json`.

## 1. Lista de SharePoint
Crear la lista desde `Plantas mapa.xlsx` (Nuevo → Lista → Desde Excel) con el nombre **Plantas mapa**. Tipos:
- Planta: texto · Estado: opción (Activa / En ejecución) · kWp, BateriakWh, Latitud, Longitud: número
- Direccion, Municipio, Departamento, OperacionDesde, Monitoreo, DireccionUbicada: texto
- EnOyM, Aproximada: Sí/No (o texto Sí/No)

Para agregar una planta basta con Planta, Estado, kWp, Direccion, Municipio y Departamento. Latitud y Longitud se llenan solas; si quedan mal, se corrigen a mano en la lista.

## 2. Registro de aplicación en Azure (Entra ID de Salva)
Registros de aplicaciones → Nuevo → nombre `mapa-plantas` → Permisos de API → Microsoft Graph → Permisos de aplicación → `Sites.ReadWrite.All` → Conceder consentimiento de administrador. Certificados y secretos → Nuevo secreto.

## 3. GitHub (Settings → Secrets and variables → Actions)
Secretos: `AZ_TENANT_ID`, `AZ_CLIENT_ID`, `AZ_CLIENT_SECRET`
Variables: `SP_SITE` = `TUEMPRESA.sharepoint.com:/sites/NOMBRE-DEL-SITIO`, `SP_LIST` = `Plantas mapa`

Probar: Actions → Sincronizar plantas desde SharePoint → Run workflow.
