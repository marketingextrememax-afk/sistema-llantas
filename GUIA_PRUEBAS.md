# Guía de Pruebas - Sistema de Aplicabilidades Automáticas

## 1. Iniciar el Sistema

### Desde PowerShell:
```powershell
.\iniciar.ps1
```

O si estás en el directorio del proyecto:
```powershell
cd sistema_llantas
python app.py
```

### El sistema iniciará en:
**http://localhost:5000**

---

## 2. Verificar Datos Necesarios

Para que el sistema funcione correctamente, necesitas tener:

### A) Llantas en los catálogos:
- **EXTREME** (tabla: `llantas_extreme`)
- **TIMSUN** (tabla: `llantas_timsun`)

Con campos:
- `medida` (ej: "2.75-18")
- `tipo` (Asfalto, Doble Propósito, Cross, etc.)
- `posicion` (DELANTERA, POSTERIOR, AMBAS)
- `tl_tt` (TT, TL)
- `carga_velocidad` (ej: "48P", "51L")
- `subsegmento` (opcional: Utilitaria, Cub, Naked, etc.)

### B) Aplicabilidades existentes:
- Tabla: `aplicabilidad_llantas`
- Con campos: medida, tipo_neumatico, posicion, li, iv, tt, subsegmento

### C) Motos con subsegmento:
- Tabla: `motos_matriculacion`
- Campo: `subsegmento` (Utilitaria, Cub, Doble Propósito Enduro, etc.)

---

## 3. Probar el Analizador Visual

### Paso 1: Ir al Analizador
1. Abre el navegador en: **http://localhost:5000**
2. Ve a: **"Analizador Visual"** (en el menú de navegación)
3. Selecciona el tab: **"Comparación por Medida"**

### Paso 2: Ver las Aplicabilidades
1. Busca una llanta que tenga aplicabilidades asignadas automáticamente
2. Verás un botón **"Ver Aplicabilidades (X)"** en la tarjeta de la llanta
3. Haz clic en el botón

### Paso 3: Verificar las Reglas de Compatibilidad
El sistema mostrará automáticamente los vehículos que cumplen TODAS estas condiciones:

✅ **Medida coincidente**
✅ **Tipo/Categoría** (Asfalto, Doble Propósito, Cross)
✅ **TT/TL** coincidente
✅ **LI (Load Index)** - la llanta cumple el mínimo
✅ **IV (Speed Index)** - la llanta cumple el mínimo
✅ **Posición** (DELANTERA/POSTERIOR/AMBAS) coincidente
✅ **Subsegmento** coincidente (Utilitaria, Cub, Naked, etc.)

---

## 4. Casos de Prueba Específicos

### Caso 1: Verificar coincidencia por medida
- Busca una llanta con medida específica (ej: "2.75-18")
- El sistema debe mostrar solo vehículos que usan esa medida

### Caso 2: Verificar filtrado por tipo
- Filtra por tipo: "ASFALTO", "DOBLE PROPOSITO", "CROSS"
- Solo deben aparecer aplicabilidades del tipo correspondiente

### Caso 3: Verificar filtrado por subsegmento
- Si una moto tiene subsegmento "Utilitaria"
- Solo debe mostrar llantas que tengan subsegmento "Utilitaria" o compatible

### Caso 4: Verificar posición
- Si una aplicabilidad es para "DELANTERA"
- Solo debe coincidir con llantas marcadas como "DELANTERA" o "AMBAS"

### Caso 5: Verificar carga/velocidad mínima
- Si una aplicabilidad requiere LI: 48 y IV: P
- Una llanta con 47P NO debe aparecer
- Una llanta con 48P, 49P, 50Q, etc. SÍ debe aparecer

---

## 5. Verificar desde la Página de Motos

### Paso 1: Ir a Motos
1. Navega a: **"Motos"** en el menú
2. Ve al tab: **"Aplicabilidad de Llantas por Modelo"**

### Paso 2: Probar Comparación por Medida
1. Busca un vehículo que tenga aplicabilidades
2. Haz clic en el botón **"Comparar por Medida"**
3. Verás todas las medidas aplicables a ese vehículo
4. Verás las llantas disponibles (EXTREME y TIMSUN) para cada medida

### Paso 3: Crear Aplicabilidad Automáticamente
1. En la comparación, haz clic en **"Agregar como Aplicabilidad"** en cualquier llanta
2. El sistema creará automáticamente la aplicabilidad con todos los datos

---

## 6. Verificar en Base de Datos (Opcional)

Si quieres verificar directamente en la base de datos:

```sql
-- Ver aplicabilidades con subsegmento
SELECT * FROM aplicabilidad_llantas WHERE subsegmento IS NOT NULL;

-- Ver llantas con subsegmento
SELECT codigo, medida, tipo, subsegmento FROM llantas_extreme WHERE subsegmento IS NOT NULL;

-- Ver motos con subsegmento
SELECT modelo, marca_modelo, subsegmento FROM motos_matriculacion WHERE subsegmento IS NOT NULL;
```

---

## 7. Qué Buscar para Confirmar que Funciona

### En el Analizador:
✅ Los botones "Ver Aplicabilidades" aparecen solo cuando hay coincidencias
✅ Al hacer clic, se muestra una lista de vehículos
✅ Cada vehículo muestra badges con:
   - Marca y modelo
   - Subsegmento (en morado/violeta)
   - Posición
   - Tipo de neumático
   - LI e IV
   - TT/TL

### Comportamiento esperado:
✅ Las aplicabilidades se asignan automáticamente sin intervención manual
✅ Solo se muestran aplicabilidades que cumplen TODAS las reglas
✅ El subsegmento se normaliza inteligentemente (variaciones reconocidas)
✅ La posición es flexible (AMBAS acepta DELANTERA o POSTERIOR)

---

## 8. Solución de Problemas

### Si no aparecen aplicabilidades:
1. Verifica que existan aplicabilidades en la base de datos con los campos necesarios
2. Verifica que las llantas tengan los campos: medida, tipo, posicion, etc.
3. Verifica que haya coincidencias según las reglas

### Si las aplicabilidades no coinciden:
1. Revisa que la medida sea exacta
2. Verifica que el tipo esté normalizado correctamente
3. Confirma que LI/IV cumplan el mínimo requerido
4. Verifica que el subsegmento esté normalizado

### Para ver logs de depuración:
Agrega `print()` statements en la función `coincide_aplicabilidad()` en `app.py` para ver qué está comparando.

---

## 9. Prueba Rápida Recomendada

1. **Ejecuta el sistema**: `.\iniciar.ps1`
2. **Ve al Analizador**: http://localhost:5000/analizador
3. **Filtra por tipo**: Selecciona "ASFALTO"
4. **Busca una medida común**: Ej: "2.75-18"
5. **Haz clic en "Ver Aplicabilidades"**
6. **Verifica**: Debe mostrar vehículos que cumplen todas las reglas

¡Listo! El sistema está funcionando correctamente si ves las aplicabilidades automáticas.

