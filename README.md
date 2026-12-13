# Mi limonero de tareas 🍋

Organizador visual de tareas de mantenimiento de casa, coche, plantas y del día a día, con puntos, niveles, objetivos y premios. Es una web estática que se publica gratis en GitHub Pages y lee sus datos de un Excel (`data/tareas.xlsx`).

## Estructura

```
index.html          Página
assets/styles.css   Estilos
assets/app.js       Lógica (lee y exporta el Excel con ExcelJS)
data/tareas.xlsx.enc  Datos cifrados con la contraseña (lo único que se sube a GitHub)
tools/cifrar.py       Cifra/descifra el Excel desde la línea de comandos
.gitignore            Impide subir por error un .xlsx sin cifrar
.nojekyll             Evita que GitHub Pages procese el sitio con Jekyll
```

## Publicar en GitHub Pages

1. Crea un repositorio nuevo en GitHub (por ejemplo `tareas`), **público** si tu cuenta es gratuita.
2. Sube todo el contenido de esta carpeta a la raíz del repositorio (botón *Add file → Upload files*, o con git):
   ```bash
   git init
   git add .
   git commit -m "Organizador de tareas"
   git branch -M main
   git remote add origin https://github.com/TU_USUARIO/tareas.git
   git push -u origin main
   ```
3. En el repositorio: *Settings → Pages → Build and deployment → Source: Deploy from a branch*, rama `main`, carpeta `/ (root)` → *Save*.
4. En 1–2 minutos la web estará en `https://TU_USUARIO.github.io/tareas/`.

## Acceso con contraseña

Al abrir la web aparece una pantalla de acceso con **nombre** y **contraseña**. El nombre se guarda como *Responsable* en cada tarea completada y en cada canje, así se sabe quién hizo qué.

La contraseña no está escrita en el código: el Excel se sube **cifrado** (AES-256-GCM, clave derivada con PBKDF2-SHA256 y 250.000 iteraciones). La web solo puede leerlo si la contraseña es correcta. Aunque el repositorio y la URL sean públicos, quien no tenga la contraseña ve la pantalla de acceso y, si descarga `tareas.xlsx.enc`, solo obtiene datos ilegibles.

- «Recordar en este dispositivo» guarda la clave en el navegador para no tener que escribirla cada vez. No lo marques en ordenadores compartidos. «Cerrar sesión» la borra.
- Lo que sí es visible para cualquiera es el código de la web (HTML, CSS y JS), no tus datos.

### Cambiar la contraseña

```bash
pip install cryptography
python3 tools/cifrar.py descifrar data/tareas.xlsx.enc tareas.xlsx   # con la contraseña actual
python3 tools/cifrar.py cifrar   tareas.xlsx data/tareas.xlsx.enc    # con la nueva
```

Sube el nuevo `data/tareas.xlsx.enc`. Quienes tengan la sesión guardada tendrán que volver a entrar con la nueva contraseña.

## Cómo se usa

- **Tablero**: tareas en cuatro columnas (Vencidas, Hoy, Próximos 7 días, Al día). Pulsa el círculo para completar una tarea: suma puntos, hace crecer el árbol y la tarea se reprograma según su frecuencia. Puedes deshacerlo desde el aviso o desde Historial.
- **Objetivos**: metas semanales, mensuales o de racha. Al cumplirse suman su bonus automáticamente (una vez por periodo) y cuelgan un limón del árbol.
- **Premios**: canjea los puntos disponibles. Algunos se desbloquean al subir de nivel.
- **Historial**: calendario de actividad de 20 semanas, puntos por categoría y últimas completadas.

## Dónde se guarda el progreso

GitHub Pages solo sirve archivos: la web no puede escribir en el repositorio. Por eso:

1. Lo que completas se guarda **en tu navegador** al momento.
2. Pulsa **Guardar para GitHub**: descarga `tareas.xlsx.enc` (cifrado) con las nuevas filas en *Registro* y *Canjes* y la columna *Última vez* actualizada.
3. Sube ese archivo a la carpeta `data/` de GitHub, sustituyendo el anterior. Al recargar, la web detecta que esos cambios ya están en el archivo y no los duplica.

Si la usan varias personas o varios dispositivos, guarda y sube el archivo antes de que otro empiece, para no pisar cambios.

## Editar tareas, objetivos y premios

1. En la web, pulsa **Descargar Excel editable (sin cifrar)**, o descífralo con `tools/cifrar.py`.
2. Edítalo en Excel. Las columnas con cabecera verde se rellenan a mano; las de cabecera gris son fórmulas. La hoja *Instrucciones* explica cada columna.
3. En la web, pulsa **Cargar Excel**, elige el archivo editado y después **Guardar para GitHub**. Sube el `.enc` resultante.

**No subas nunca el `.xlsx` sin cifrar al repositorio**: sería visible para cualquiera. El `.gitignore` lo bloquea si usas git.

## Probar en local

El navegador no deja leer los datos si abres `index.html` con doble clic. Lanza un servidor:

```bash
python3 -m http.server 8000
# y abre http://localhost:8000
```
