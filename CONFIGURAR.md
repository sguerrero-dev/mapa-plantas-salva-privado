# Plantas desde SharePoint

**Lista:** [Plantas mapa](https://salvaenergy.sharepoint.com/sites/SalvaEnergy-FlujodeTrabajo/Lists/Plantas%20mapa), en el sitio Salva Energy – Flujo de Trabajo.

Cada 15 minutos la acción **Sincronizar plantas desde SharePoint** lee la lista, ubica las plantas nuevas o con dirección cambiada, guarda Latitud y Longitud en la lista y actualiza `plantas.json`, que es lo que muestra el mapa. También se puede correr a mano: Actions → Sincronizar plantas desde SharePoint → Run workflow.

## Agregar una planta
Llenar Planta, Estado, kWp, Dirección, Municipio y Departamento. Batería kWh y En O&M si aplican. Latitud, Longitud, Ubicación aproximada y Dirección ubicada se llenan solas.

- Direcciones tipo "Calle 82 # 53-86" se ubican en el cruce de las dos vías (OpenStreetMap).
- Si solo encuentra el barrio, la vía o el municipio, marca **Ubicación aproximada**.
- Para corregir un punto, escribir Latitud y Longitud a mano: no se vuelven a calcular mientras no cambie la dirección.

## Conexión
- App en Entra ID de Salva: `mapa-plantas` (2276e179-9f82-424b-b10e-16d90e34a587), permiso de aplicación Sites.ReadWrite.All con consentimiento de administrador.
- Sin secretos: la app tiene una credencial federada que confía en los flujos de la rama `main` de este repo (GitHub OIDC).
