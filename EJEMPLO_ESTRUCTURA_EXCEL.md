# Ejemplo de Estructura del Excel

## Columnas Requeridas

Tu archivo Excel (`Entregas.xlsx` o similar) debe tener las siguientes columnas en la primera fila:

### Columnas del Excel:

1. **Alumno** (OBLIGATORIO)
   - Ejemplo: "García, Juan" o "Pérez, María"
   - Es el identificador principal para cada PDF

2. **Nota** (Opcional)
   - Ejemplo: "85/100", "9.5/10", "Aprobado"
   - Se mostrará destacada en el PDF

3. **Resumen por criterios** (Opcional)
   - Ejemplo:
     ```
     Criterio 1 (30 pts): 25/30 - Buena implementación
     Criterio 2 (40 pts): 35/40 - Código limpio
     Criterio 3 (30 pts): 28/30 - Documentación clara
     ```

4. **Fortalezas** (Opcional)
   - Ejemplo:
     ```
     - Código bien estructurado y organizado
     - Buen uso de comentarios
     - Implementación correcta de los patrones solicitados
     ```

5. **Recomendaciones** (Opcional)
   - Ejemplo:
     ```
     - Mejorar el manejo de errores
     - Agregar más casos de prueba
     - Optimizar el algoritmo de búsqueda
     ```

## Ejemplo Visual:

```
| Alumno          | Nota   | Resumen por criterios                    | Fortalezas                           | Recomendaciones                    |
|-----------------|--------|------------------------------------------|--------------------------------------|------------------------------------|
| García, Juan    | 85/100 | Criterio 1: 90/100                       | Código bien estructurado             | Mejorar documentación              |
|                 |        | Criterio 2: 80/100                       | Buena lógica                         | Agregar más tests                  |
| Pérez, María    | 92/100 | Criterio 1: 95/100                       | Excelente uso de patrones            | Optimizar rendimiento              |
|                 |        | Criterio 2: 90/100                       | Código muy limpio                    | Considerar edge cases              |
```

## Notas Importantes:

- ✅ La columna **Alumno** es OBLIGATORIA
- ✅ Las demás columnas son opcionales pero recomendadas
- ✅ Los nombres de las columnas deben ser EXACTOS (respeta mayúsculas/minúsculas)
- ✅ Puedes tener columnas adicionales, el script las ignorará
- ✅ Los saltos de línea dentro de las celdas se respetan en el PDF
- ✅ Si una celda está vacía, esa sección no aparecerá en el PDF

## ¿Qué pasa si mi Excel tiene nombres diferentes?

Si tus columnas se llaman diferente (por ejemplo, "Estudiante" en lugar de "Alumno"), puedes:

1. **Opción 1**: Renombrar las columnas en el Excel para que coincidan
2. **Opción 2**: Modificar el script `generar_pdfs.py` en las líneas donde se leen los datos:
   - Busca: `datos_alumno.get('Alumno'`
   - Reemplaza por: `datos_alumno.get('Estudiante'`
   - (Y así con las demás columnas)

## Verificación Rápida

Antes de ejecutar el script, asegúrate de que:

1. ✓ Tu Excel tiene extensión `.xlsx`
2. ✓ La primera fila contiene los nombres de las columnas
3. ✓ Cada fila subsiguiente representa un alumno
4. ✓ Al menos la columna "Alumno" tiene valores en todas las filas
