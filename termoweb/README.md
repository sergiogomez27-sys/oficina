# Calefacción TermoWeb

Programa cada radiador de la cuenta TermoWeb con el horario y las temperaturas de su habitación, y cada mañana las ajusta con la previsión de Zarautz (Open-Meteo).

## La casa

```
               NORTE
 ┌───────────────┬───────────────┐
 │ Cuarto bici * │ Cuarto Fede   │
 │               │ y Gael *      │
 ├───────────────┼───────────────┤
 │ Pasillo       │ Baño          │
 ├──────────┬────┴─────┬─────────┤
 │ Comedor *│ Cocina   │ C. aitas│
 │          │          │ *       │
 └──────────┴──────────┴─────────┘
                SUR
```

\* con radiador. Hay 4: comedor, cuarto de Fede y Gael, cuarto aitas y cuarto bici. La cocina y el baño no tienen.

Unos 60 m². En una casa así de pequeña el calor pasa de una habitación a otra, por eso entre habitaciones no hay más de 2–3 °C de diferencia.

## Horario y temperaturas

Os levantáis a las 8:00, os acostáis a las 21:30 y entre semana no hay nadie de 9:00 a 12:30. Hacéis vida en el comedor y en el cuarto de Fede y Gael: los dos están en confort todo el tiempo que estáis en casa. El cuarto de los aitas solo calienta para vestirse y para acostarse, y el cuarto bici está siempre fresco. Cada radiador empieza a calentar una hora antes de que se use la habitación.

| Habitación | Orientación | Confort entre semana | Confort fin de semana | Confort | Eco |
|---|---|---|---|---|---|
| Comedor | sur | 7–9 y 12–21 | 7–21 | 20,5 °C | 17,5 °C |
| Cuarto aitas | sur | 7–9 y 20–22 | 7–10 y 20–22 | 19,5 °C | 17 °C |
| Cuarto Fede y Gael | norte | 7–9 y 12–22 | 7–22 | 20,5 °C | 18 °C |
| Cuarto bici | norte | siempre eco | siempre eco | — | 15,5 °C |

- **Cuarto de Fede y Gael**: se usa durante el día y también es dormitorio. De noche pasa a eco (18 °C). Da al norte y no le entra sol, así que va medio grado por encima.
- **Cuarto aitas**: solo para dormir y vestirse, un poco más fresco (19,5 °C / 17 °C).
- **Cocina y baño**: no tienen radiador. La cocina coge calor del comedor; el baño, de los dos dormitorios de al lado.
- **Cuarto bici**: fresco, mejor para entrenar en el rodillo. No baja de 15,5 °C para que no salgan humedades.
- **Antihielo**: 7 °C en todos.

**Tope:** ningún radiador se programa por encima de **22 °C** (`temperatura_maxima` en `config.json`), sumen lo que sumen el tiempo, los sensores o lo que se pida al bot. Por debajo de 22 °C todo funciona igual.

## Ajuste diario según el tiempo

Cada mañana, con la previsión de cada habitación en sus horas de uso:

- **Confort**: +1 °C si la sensación térmica es de menos de 5 °C, +0,5 por debajo de 10, sin cambio hasta 15, −1 hasta 18 y −2 por encima.
- **Eco**: +1 °C si la noche baja de 2 °C y +0,5 si baja de 6.
- **Habitaciones al norte**: +0,5 °C más cuando la sensación baja de 10 °C.
- **Habitaciones al sur**: −0,5 °C en confort los días de sol (más de 200 W/m² de media entre las 10 y las 17), porque el sol ya las calienta.
- Límites: el confort queda siempre entre 16 y 23 °C, y el eco entre 14 y 19 °C, siempre al menos 1 °C por debajo del confort.

## Sensores SwitchBot (temperatura real)

El radiador mide la temperatura cerca de sí mismo, donde suele hacer más calor que en el resto de la habitación. Con los sensores SwitchBot el programa ve la temperatura real y corrige cada radiador:

- Solo corrige cuando la habitación lleva **2 horas en confort**, para dar tiempo a que se caliente.
- Si el sensor marca 0,3 °C o más **por debajo** del confort, sube ese radiador medio grado; si marca 0,3 °C o más **por encima**, lo baja medio grado.
- Como mucho un cambio **cada 2 horas** por habitación, y nunca más de **1 °C** en total (`correccion_maxima`). Solo corrige el confort: el eco de la noche y de las ausencias se queda como está (`corregir_eco: false`), que es donde más se ahorra. Se guarda en `estado.json`.
- Sensores: `termometro` (salón), `Sensor temperatura` (cuarto aitas) y, en el cuarto de Fede y Gael, el que lleve «Fede» o «Gael» en el nombre. Se cambian en el campo `sensor` de cada habitación, en `config.json`.
- **Cuarto bici**: el sensor que lleve «bici» en el nombre (p. ej. «Temp Bici»). Como esa habitación está siempre en eco, no corrige nada: solo avisa si baja 1 °C por debajo del eco (14,5 °C). Si sube mientras entrenáis no avisa.
- **Cocina** (sin radiador): el sensor que lleve «cocina» en el nombre. Solo se ve su temperatura y humedad en «estado» y en `registro.html`. Va en el apartado `solo_sensor` de `config.json`; ahí se pueden añadir más habitaciones sin radiador (por ejemplo el baño).

Para activarlo:
1. En la app SwitchBot, ve a **Perfil › Ajustes › Información de la app** (o «Acerca de»), toca **10 veces** sobre la versión y entra en **Opciones de desarrollador**. Ahí están el **token** y la **clave secreta**.
2. Copia `switchbot.ejemplo.json` como `switchbot.json` y pégalos. Ese archivo no se sube nunca (`.gitignore`).
3. En cada sensor, en la app SwitchBot, activa **Servicio en la nube** (Ajustes del dispositivo).
4. Los sensores nuevos se añaden en la app SwitchBot al mismo hub; no hay que tocar nada más aquí.
5. `python termoweb.py sensores` muestra cada sensor, su temperatura y a qué habitación va.

Para que la corrección funcione, la tarea se repite **cada hora** (a y 5). `aplicar.py` la crea así y usa `pythonw`, así que no se abre ninguna ventana. Solo envía algo a TermoWeb cuando cambia una temperatura.

## Actualizar (sin copiar zips)

Escribe **actualizar** al bot (o doble clic en `actualizar.py`): descarga de GitHub (`sergiogomez27-sys/oficina`, rama `main`) solo los archivos de `termoweb` que hayan cambiado, comprueba que llegan bien y que los `.py` se pueden leer, guarda lo anterior en `copia_anterior/` y el bot se reinicia solo.

- No toca los archivos con claves ni los datos (no están en GitHub).
- `config.json` no se sobrescribe: solo se le añaden los ajustes nuevos que no tenga; los tuyos se quedan como están. Si hay que cambiar uno que ya tienes (como el tope de 22 °C), va en `cambios_config.json` y se aplica una sola vez.

## Consumo del mes (toda la casa y calefacciones)

Escribe **mes** al bot (también va cada mañana dentro del parte): lo gastado este mes por las calefacciones (TermoWeb y enchufe) y, si existe `datadis.json`, el de **toda la casa** con el porcentaje que son las calefacciones, el resto de la casa y una previsión para final de mes.

Toda la casa sale de **Datadis** (gratis, datos oficiales del contador; llegan con 1–2 días de retraso):
1. Date de alta en datadis.es con tu DNI.
2. Copia `datadis.ejemplo.json` como `datadis.json` y pon tu NIF y la contraseña de Datadis. No se sube nunca.
3. Se consulta como mucho cada 6 horas (`casa_cache.json`).

## Parte diario

Cada mañana a las **6:30** (`parte_diario` en `config.json`; `""` para no mandarlo) el bot manda por Telegram el parte del día anterior:
- tiempo de fuera (mínima, máxima y media);
- consumo en kWh y euros, comparado con la media de la semana, y reparto por radiador;
- cada habitación en sus horas de confort: media, mínima y cuántas horas estuvo bien (a menos de 0,5 °C del objetivo); el cuarto bici y la cocina, entre qué temperaturas estuvieron (y la humedad);
- horas que estuvo encendido el radiador del enchufe;
- incidencias del día y cómo va el aprendizaje.

Para tenerlo en cualquier momento: escribe **parte**. Las temperaturas de cada hora se guardan en `temperaturas.csv`.

## Aprendizaje (la herramienta aprende sola)

Cada radiador regula con su propia sonda, pegada a él, que marca más que la habitación. `aprende.py` aprende, habitación por habitación, **cuánto más marca el radiador que el sensor real** según la temperatura de fuera y el sol:

- Cada hora, si la habitación lleva 2 horas en confort y el radiador está en automático, apunta una muestra: temperatura de fuera, sol, lo que mide el radiador, lo que marca el sensor y lo programado. Todas quedan en `datos_aprendizaje.csv` (se abre con Excel).
- Con mínimos cuadrados recursivos ajusta `desfase = a + b·(fuera − 10)/10 + c·sol/500`. Las muestras recientes pesan más (memoria de unas 200 horas), así que se adapta al cambiar el tiempo o la estación. Lo aprendido se guarda en `aprendizaje.json`.
- Con **12 muestras** de una habitación (uno o dos días) empieza a mandar: programa el radiador a **confort de la habitación + desfase previsto** con el tiempo de las 2 próximas horas. Al empezar, la corrección antigua de esa habitación vuelve a 0 y la corrección fina de ±0,5 °C sigue por encima.
- Hasta entonces, y en las habitaciones sin sensor, se sigue con la tabla del tiempo.
- Si a menudo el radiador no llega a lo programado, avisa de que le falta potencia.
- Telegram: **aprendizaje**. PC: `python termoweb.py aprendizaje`.

## Habitaciones como mucho a 20 °C

`temperatura_maxima_habitacion` (20,0 °C): lo máximo que deben marcar los sensores. La corrección con sensores y el radiador del enchufe nunca buscan más; si una habitación pasa de 20,5 °C, su radiador baja medio grado sin esperar las 2 horas. Es distinto de `temperatura_maxima` (22 °C), que es lo más alto que se programa en un radiador.

## Radiador con enchufe SwitchBot (cuarto de Fede)

El cuarto de Fede y Gael tiene, además de su radiador TermoWeb, un **Ecotermi RB 10 de 950 W** que no se conecta a TermoWeb. Está enchufado al enchufe SwitchBot **«enchufe radiador Fede»** y la herramienta hace de termostato:

- Cada **5 minutos** (lo hace el bot) mira el sensor de la habitación.
- Solo en las **horas de confort** de esa habitación: si está **0,3 °C por debajo** del confort, enciende el enchufe; al **llegar al confort**, lo apaga. Entre medias lo deja como está y nunca lo vuelve a encender antes de 10 minutos.
- Fuera de las horas de confort, en modo «fuera», sin sensor o en pausa: **apagado**. Respeta los topes (22 °C el radiador, 20 °C la habitación) y lo que pidas con «sube/baja».
- En el propio radiador está puesto a **18 °C**: su termostato interno corta ahí aunque el enchufe siga encendido. Si con eso no ayuda lo suficiente, súbelo a 21–22 °C.
- Su gasto se calcula por el tiempo encendido × 950 W (aproximado) y sale en «consumo».
- En Telegram: «enchufe apagado» lo para; «enchufe auto» lo vuelve a poner en automático.

Se configura en `enchufes` de `config.json`. Si se enciende o apaga el enchufe a mano desde la app SwitchBot, en 5 minutos la herramienta lo vuelve a dejar como toca: para pararlo, usa «enchufe apagado».

## Bot de Telegram

El bot hace de «servidor»: se queda funcionando siempre, ajusta las temperaturas cada hora (a y 5), te avisa de las incidencias en el momento y entiende mensajes.

| Le escribes | Hace |
|---|---|
| `estado` | cómo está cada habitación: temperatura del sensor, qué le toca y si hay algo raro |
| `sube medio grado al salón`, `tengo frío en el cuarto de Gael`, `baja 1 grado en el de los aitas`, `sube todo 0,5` | sube o baja esa habitación (confort y eco) hasta que digas `normal` |
| `normal salón`, `normal todo` | quita lo que hayas subido o bajado |
| `fuera` / `en casa` | todos en eco todo el día / vuelta al horario normal |
| `registro` | los últimos sucesos |
| `consumo` · `consumo 30` | kWh y euros de cada día y de cada radiador (7 días, o los que digas) |
| `ajustar` | aplica ya el tiempo y los sensores |
| `invitar` | código de 10 minutos para que otra persona use el bot |
| `avisos de cambios sí` / `no` | avisarte también de cada cambio de temperatura (por defecto solo las incidencias) |

Lo que pidas se guarda en `ajustes_bot.json`, encima de las temperaturas de `config.json`, entre −3 y +3 °C.

Para ponerlo en marcha:
1. En Telegram, abre **@BotFather**, escribe `/newbot`, elige un nombre (por ejemplo «Calefacción casa») y un usuario que acabe en `bot`. Te da un **token**.
2. Copia `telegram.ejemplo.json` como `telegram.json` y pega el token. Ese archivo no se sube nunca (`.gitignore`).
3. Doble clic en `aplicar.py`: deja el bot en marcha, hace que arranque solo al iniciar sesión en Windows (carpeta Inicio) y quita la tarea de cada hora, porque ya lo hace el bot.
4. En Telegram, busca tu bot y escríbele `/start`. **La primera persona que lo haga queda como dueña**; las demás necesitan un código de `invitar`.

Si copias una versión nueva de los archivos, el bot se reinicia solo.

**En una Raspberry Pi** (más adelante): copia la carpeta, por ejemplo a `/home/pi/termoweb`, y crea `/etc/systemd/system/termoweb.service`:
```
[Unit]
Description=Bot calefaccion TermoWeb
After=network-online.target
[Service]
WorkingDirectory=/home/pi/termoweb
ExecStart=/usr/bin/python3 /home/pi/termoweb/bot.py
Restart=always
User=pi
[Install]
WantedBy=multi-user.target
```
Después ejecuta `sudo systemctl enable --now termoweb`. Antes, quita el bot del PC: borra «Calefaccion TermoWeb (bot).pyw» de la carpeta Inicio (`Windows + R`, escribe `shell:startup`) y reinicia el PC.

## Consumo

`python termoweb.py consumo` (o `consumo 30`), o escribir `consumo` al bot, muestra los kWh y los euros de cada día y de cada radiador, con la media diaria y una estimación al mes. Los datos son los contadores de energía que guarda TermoWeb, uno por hora. El precio está en `config.json` (`precio_kwh`, 0,15 €/kWh por defecto): pon el de tu factura.

## Registro de incidencias y cambios

Cada hora, el programa apunta lo que pasa en dos archivos de la carpeta:

- **`registro.html`**: ábrelo con doble clic (o `python termoweb.py registro`). Arriba se ve **cómo está cada radiador ahora**: modo, temperatura de su habitación según el sensor, lo que mide el radiador y lo que le toca. Debajo, los sucesos de los últimos 30 días, día a día, con la hora y el radiador, y con colores: rojo para incidencias, naranja para avisos, verde cuando se arregla y azul para cambios de temperatura. La página se recarga sola cada 10 minutos.
- **`eventos.csv`**: el mismo registro completo, para abrirlo con Excel u Oficina.

Qué se apunta (solo cuando cambia algo, no cada hora):

| Suceso | Cuándo |
|---|---|
| Cambio de temperatura | se envían nuevas temperaturas de confort o eco, con el motivo (tiempo o sensor) |
| Apagado / Encendido de nuevo | alguien apaga el radiador o vuelve a funcionar |
| Cambiado a mano / Vuelve al programa | se cambia la temperatura en el radiador o en la app, y cuando vuelve al horario |
| Sin conexión / Conectado de nuevo | la centralita deja de encontrar el radiador (sin corriente, fuera de alcance…) |
| Habitación fría / Demasiado calor / Temperatura normal | el sensor marca 1 °C por debajo del confort tras 2 horas en confort, o 1,5 °C por encima |
| Error / Conexión recuperada | no hay internet o TermoWeb no responde |
| Sensor sin datos | los sensores SwitchBot no responden |

`registro.txt` sigue existiendo con el detalle técnico.

## Cómo se reconoce cada radiador

Por su nombre en la app de TermoWeb. Si el nombre contiene la palabra, va a esa habitación (da igual mayúsculas o tildes):

| Habitación | Palabras |
|---|---|
| Comedor | comedor, salón, sala |
| Cuarto aitas | aita, padres, matrimonio, principal |
| Cuarto Fede y Gael | fede, gael, niños, chicos, crios |
| Cuarto bici | bici, rodillo, gimnasio |

Solo hay radiadores en estas cuatro habitaciones. Si alguno no encaja, usa `por_defecto` y `ver` lo marca como «SIN ESTANCIA». Si en la app tienen otros nombres, cámbialos en la app o añade la palabra en `buscar`, en `config.json`. `python termoweb.py ver` muestra a qué habitación va cada uno.

## Puesta en marcha (Windows)

**Lo más fácil:** con `credenciales.json` ya creado, haz doble clic en `aplicar.py`. Te enseña los radiadores, te pregunta si envía el horario y las temperaturas, y crea la tarea que lo repite cada hora. La ventana no se cierra hasta que pulsas Intro.

Paso a paso:

1. Instala Python desde python.org (marca «Add python.exe to PATH»).
2. Copia `credenciales.ejemplo.json` como `credenciales.json` y pon tu correo y tu contraseña de TermoWeb. Ese archivo no se sube nunca (`.gitignore`).
3. Abre la carpeta, escribe `cmd` en la barra de direcciones y pulsa Intro. En la ventana negra:
   - `python termoweb.py ver`: comprueba que cada radiador va a su habitación y que el horario se lee igual que en la app.
   - `python termoweb.py horario`: envía el horario de cada habitación y pone los radiadores en automático.
   - `python termoweb.py ajustar`: pone las temperaturas de hoy.
4. Tarea cada hora (si no usas `aplicar.py`), en la misma ventana:
   ```
   schtasks /Create /F /SC HOURLY /MO 1 /ST 00:05 /TN "TermoWeb ajustar" /TR "pythonw \"%CD%\termoweb.py\" ajustar"
   ```

`python termoweb.py tiempo` muestra las temperaturas de hoy de cada habitación sin cambiar nada, y con `--prueba` cualquier orden solo muestra lo que haría. Lo que se cambia queda anotado en `registro.txt`.

Si Control inteligente de aplicaciones de Windows bloquea `termoweb.cmd` o `instalar-tarea.cmd`, usa las órdenes `python` de arriba, que hacen lo mismo.

TermoWeb no tiene API oficial: se usa la misma que la app, documentada por la comunidad. Si un día cambian algo y deja de funcionar, la app sigue funcionando como siempre.
