# PPT en Vivo

Muestra la diapositiva actual de PowerPoint como una página web en vivo, para agregarla como **fuente de navegador**
en OBS, vMix u otro programa de transmisión que corra en otra PC de la red local.

- Sin controles: solo la imagen de lo que se está proyectando.
- Incluye las **animaciones por clic** (cada viñeta u objeto que aparece o desaparece).
- Pantalla negra cuando no hay presentación, al terminar o cuando se pone en negro (tecla B). En blanco con la tecla W.

Funciona en Windows con Microsoft PowerPoint instalado. Hermano de [ppt-remote](https://github.com/johnny-pry/ppt-remote).

## Uso

1. En la computadora del PowerPoint, abrí `PPTenVivo.exe`. No aparece ninguna ventana: queda un ícono rojo junto al reloj.
   La primera vez Windows pide permiso de administrador para crear la regla del firewall (“PPT en Vivo”): decí **Sí**.
2. Clic en el ícono → **Copiar dirección**. Es algo como `http://192.168.1.20:8090/`.
3. En la PC del stream, agregá una fuente de navegador con esa dirección:
   - **OBS:** Fuentes → + → *Navegador* → URL, ancho **1920**, alto **1080**.
   - **vMix:** Add Input → *Web Browser* → la URL, 1920×1080.
4. Iniciá la presentación en PowerPoint como siempre. La fuente muestra lo mismo que el proyector.

### Opciones en la dirección

| Agregá | Efecto |
|---|---|
| `?fundido=0` | Cambio instantáneo entre diapositivas (por defecto, fundido de 300 ms) |
| `?fondo=transparente` | Fondo transparente en lugar de negro (para superponer en OBS) |

Se pueden combinar: `http://192.168.1.20:8090/?fundido=150&fondo=transparente`.

## Cómo funciona y límites

Al abrir una presentación, el programa exporta una imagen 1920 px por cada diapositiva y por cada clic de animación
(en una copia invisible, sin tocar el archivo original). Empieza por la diapositiva actual, así que lo que se ve está listo
en segundos; el resto se completa en segundo plano. Si editás la presentación, se vuelve a exportar sola.

- Se ve el **resultado** de cada clic, no el movimiento de la animación ni las transiciones (se reemplazan por un fundido).
- Videos y GIFs dentro de la diapositiva aparecen como imagen fija.
- Las animaciones automáticas (“después de la anterior”) se agrupan con el clic que las dispara.

## Configuración (variables de entorno, opcional)

| Variable | Por defecto | |
|---|---|---|
| `PPT_EN_VIVO_PUERTO` | `8090` | Puerto web |
| `PPT_EN_VIVO_ANCHO` | `1920` | Ancho de las imágenes exportadas |
| `PPT_EN_VIVO_SIN_FIREWALL` | — | Si está definida, no toca el firewall |

Registro de errores: `%LOCALAPPDATA%\PPTenVivo\registro.txt`.

## Desarrollo

```
pip install -r requirements.txt
python ppt_en_vivo.py
```

`construir.bat` genera `dist\PPTenVivo.exe`. En GitHub, cada push lo construye (GitHub Actions) y los tags `v*` lo publican en Releases.
