<picture><source media="(max-width: 600px)" srcset="arte/recupera-clientes-portada-cel.webp"><img src="arte/recupera-clientes-portada.webp" width="100%" alt="Recupera clientes, skill gratis de OPR. Encuentra quién te compraba seguido y dejó de venir, y qué escribirle. Una hoja de cálculo muestra las compras de cuatro clientes: tres dejaron de venir y una va a su ritmo."></picture>

<p align="center">
  <a href="#instálala-en-claude"><img src="arte/boton-descargar.webp" height="52" alt="Instalar en Claude"></a>
  <a href="#úsala-en-chatgpt"><img src="arte/boton-copiar.webp" height="52" alt="Usar en ChatGPT"></a>
</p>

<p align="center">Gratis. No necesitas cuenta de GitHub ni saber programar.</p>
<p align="center"><sub>Proyecto independiente de OPR Solutions. No está afiliado a Anthropic ni a OpenAI, ni respaldado por ellos.</sub></p>

Un cliente que deja de venir casi nunca te avisa, y como tú sigues atendiendo, cobrando y resolviendo lo de hoy, te das cuenta meses después. Le das tus ventas a esta skill y te dice quién fue.

<picture><source media="(max-width: 600px)" srcset="arte/recupera-clientes-que-hace-cel.webp"><img src="arte/recupera-clientes-que-hace.webp" width="100%" alt="Antes: un Excel con 189 ventas. Después: Refaccionaria Nava, Lupita Garza y Beto Salinas, que entre los tres compraban unos 9,700 pesos al mes."></picture>

## Instálala en Claude

<picture><source media="(max-width: 600px)" srcset="arte/recupera-clientes-instala-cel.webp"><img src="arte/recupera-clientes-instala.webp" width="100%" alt="Tres pasos: descarga el ZIP, prende Code execution and file creation y súbela en Plugins, Add, Upload plugin."></picture>

1. [Descarga el ZIP](https://github.com/Comunidad-OPR/recupera-clientes/releases/latest/download/recupera-clientes.zip) y no lo descomprimas.
2. Entra a [claude.ai](https://claude.ai) desde tu computadora. En **Settings > Capabilities**, prende **Code execution and file creation** (en algunas cuentas se llama **Create and edit files**).
3. Abre **Plugins > Add > Upload plugin** y sube el ZIP. Si tu menú dice **Customize**, entra a **Skills**, toca **+**, **Create skill** y **Upload a skill**.

Luego abre un chat, sube tus ventas y escribe:

```
Usa la skill recupera-clientes y dime quién dejó de comprarme.
```

Tus ventas necesitan tres datos: **fecha, cliente y total**. Sirve el Excel de tu punto de venta, una lista pegada en el chat o fotos de tu libreta. Quita teléfonos y correos antes de subirlas, porque no hacen falta.

¿Quieres probarla primero? Usa [estas ventas inventadas](ejemplos/ventas-de-ejemplo.csv).

## Úsala en ChatGPT

Ahí no se instala. [Descarga el ZIP](https://github.com/Comunidad-OPR/recupera-clientes/releases/latest/download/recupera-clientes.zip), súbelo a un chat nuevo junto con tus ventas y escribe:

```
Abre este ZIP, lee SKILL.md y sigue sus instrucciones. Dime quién dejó de comprarme.
```

La probamos así en el plan Go el 26 de diciembre de 2026 y dio los mismos clientes y cifras que en Claude.

## Qué te entrega

<picture><source media="(max-width: 600px)" srcset="arte/recupera-clientes-entrega-cel.webp"><img src="arte/recupera-clientes-entrega.webp" width="100%" alt="Una tabla con cada cliente, cada cuánto venía, cuántos días lleva sin venir y cuánto compraba al mes. Abajo, el mensaje para Beto: Qué tal, Beto. ¿Cómo vas de croquetas? ¿Todavía ocupas tu bulto de 20 kg o cambió algo?"></picture>

También te deja [un Excel como este](ejemplos/clientes-por-recuperar.xlsx) para apuntar a quién ya le escribiste. El mes que entra lo subes con tus ventas nuevas y te dice quién regresó.

## Cómo sabe quién se fue

<picture><source media="(max-width: 600px)" srcset="arte/recupera-clientes-decide-cel.webp"><img src="arte/recupera-clientes-decide.webp" width="100%" alt="Beto venía cada 14 días y lleva 71 sin aparecer, así que se fue. Ana va a su ritmo y no hay que escribirle."></picture>

La cuenta la hace un programa incluido en la skill, así que con el mismo archivo sale la misma lista. Toma en cuenta a quien vino por lo menos cuatro días distintos.

## Más formas de pedírsela

<details>
<summary><b>Que los mensajes suenen a ti</b></summary>

```
Usa recupera-clientes con este archivo. Yo les escribo así a mis clientes: "holaa como estas, ya te toca tu café".
```
</details>

<details>
<summary><b>Entender por qué vendiste menos</b></summary>

```
Este mes vendí menos. Usa recupera-clientes y dime si fue porque alguien dejó de venir.
```
</details>

<details>
<summary><b>Empezar desde tu libreta</b></summary>

```
Estas son las fotos de mi libreta de ventas. Usa recupera-clientes y pregúntame lo que no se lea.
```
</details>

<details>
<summary><b>Ver quién regresó</b></summary>

```
Usa recupera-clientes. Aquí están mis ventas nuevas y el Excel del mes pasado.
```
</details>

## Qué no hace

- **No manda mensajes.** Los lees, los ajustas y los mandas tú.
- **No sabe por qué se fue alguien.** Eso te lo tiene que contar esa persona.
- **No promete que regresen.** Lo que compraban al mes es venta, no ganancia.
- **No sirve si no apuntas quién compró.** Empieza a apuntar el nombre hoy y úsala en tres meses.

No la hemos probado en una cuenta gratis de Claude. Usa lo que Claude dice que viene en ese plan.

## Sigue con estas

- [Contesta clientes](https://github.com/Comunidad-OPR/contesta-clientes), para cuando te respondan.
- [Suena a ti](https://github.com/Comunidad-OPR/suena-a-ti), para que los mensajes no parezcan de IA.
- [El plugin Clientes](https://github.com/Comunidad-OPR/clientes), con 5 skills y 2 agentes en una sola descarga.

¿Quieres que GitHub te avise cuando la mejoremos? Con tu cuenta, arriba a la derecha toca **Watch > Custom > Releases**. Y si te sirvió, déjale una **estrella**.

---

<p align="center">Hecho por <a href="https://oprsolutions.mx">OPR Solutions</a> para su comunidad · <a href="https://instagram.com/soyoswaldoopr">@soyoswaldoopr</a><br>Tecnología clara para crecer.</p>
