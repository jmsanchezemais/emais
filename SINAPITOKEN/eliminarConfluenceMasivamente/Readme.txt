"""Elimina páginas de Confluence en el espacio PMO cuyo título empieza por `Backup-`.

El script primero lista las páginas candidatas
y solo las borra si se le indica que lo haga (lo pedirá la terminal de vs code)

Por seguridad:
- limita la búsqueda al espacio `PMO`
- filtra por prefijo exacto de título `Backup-`
- evita borrar páginas que tengan descendientes no coincidentes
- borra de abajo arriba cuando hay jerarquía de páginas coincidentes
"""