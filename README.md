# Costos de obra

App para registrar lo que cuesta una obra: compras de materiales, servicios y honorarios y mano de obra día por día. Calcula el costo total de la casa en pesos, dólar oficial y dólar blue. Los datos quedan en un Google Sheet.

- `index.html`: la app. Se abre desde GitHub Pages en el celular o la compu.
- `ObraCostos.gs`: el script del Google Sheet que guarda los datos y trae la cotización del dólar.

## Armar una obra nueva

1. Creá un Google Sheet vacío.
2. Entrá a Extensiones > Apps Script, borrá lo que haya y pegá el contenido de `ObraCostos.gs`. Guardá.
3. Elegí la función `setup` y tocá Ejecutar. La primera vez pide permisos: Revisar permisos > tu cuenta > Avanzado > Ir a… > Permitir.
4. Implementar > Nueva implementación > Aplicación web. Ejecutar como: Yo. Quién tiene acceso: Cualquier usuario. Copiá el link que termina en `/exec`.
5. Abrí la app, andá a Ajustes, poné el nombre de la obra, la fecha de inicio y los meses, pegá el link `/exec` y guardá.

## Cuando cambia el script

Después de pegar una versión nueva de `ObraCostos.gs`, corré Obra > Preparar hojas y actualizá la implementación: Implementar > Administrar implementaciones > editar > Versión: nueva versión. Si no, el link `/exec` sigue usando el código anterior.

## Datos

Los importes no se guardan en este repositorio. Están en el Google Sheet de cada obra y en el teléfono donde se cargan. El link del Apps Script queda guardado en el teléfono, no en el código.
