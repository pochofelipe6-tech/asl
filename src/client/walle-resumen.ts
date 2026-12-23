// El resumen en grande: lo abre Walle (src/client/sora.ts) cuando le piden el resumen de la operación, de Warehouse o de
// Service Level. Es una ventana centrada sobre la página (si Walle está en el chat flotante, va en la página de afuera,
// mismo origen), oscura y con el amarillo de la app. Arriba van las cifras de cómo va todo; después, grupo por grupo
// (primero Warehouse y después Service Level, como el menú), los indicadores clave de cada módulo y lo que Walle
// recomienda; al final, la explicación completa de Walle, una tarjeta por módulo con todo lo que muestra, qué significa y sus
// consejos (y el análisis de Claude cuando hay clave de la API). Todo el texto se pinta con textContent; los íconos son
// trazos fijos de este archivo.
import {
  NOMBRE_ESTADO, NOMBRE_GRUPO, cifraDeLinea, enOrden, estadoModulo, gruposDe, partirCifras, recomendaciones, tipoParrafo, tituloModulo,
  type DetalleResumen, type EstadoModulo, type GrupoModulo, type ModuloResumen, type TipoParrafo,
} from '../shared/sora-explicacion';

export interface DatosResumen { fecha: string; detalle: DetalleResumen; explicacion: string[] }
export interface VentanaResumen {
  /** Cambia la explicación (p. ej. con el análisis de Claude al final, cuando llega). */
  ponerExplicacion(parrafos: string[]): void;
  /** Muestra u oculta el aviso de que la explicación se está pensando con más detalle. */
  pensando(si: boolean): void;
  abierta(): boolean;
  cerrar(): void;
}

const ESTILO = `.wr-ventana{--wr-fondo:#07080b;--wr-borde:#272a35;--wr-texto:#f5f6f8;--wr-suave:#a6abb8;--wr-amarillo:#ffd100;--wr-ambar:#ffb000;--wr-verde:#3ddc84;--wr-azul:#4f8dff;--wr-morado:#b06bff;--wr-vidrio:linear-gradient(180deg,#1b1d25ee,#0f1015f2);
  position:fixed;inset:0;width:min(1400px,calc(100vw - 40px));height:min(calc(100dvh - 40px),1100px);max-width:none;max-height:none;margin:auto;padding:0;border:1px solid #ffd10059;border-radius:28px;color:var(--wr-texto);font-family:inherit;overflow:hidden;box-sizing:border-box;color-scheme:dark;
  background:radial-gradient(70% 55% at 100% 0%,#ffd1001a,transparent 60%),radial-gradient(60% 50% at 0% 100%,#ffd10014,transparent 60%),var(--wr-fondo);box-shadow:0 0 0 1px #000,0 40px 140px #000000c0,0 0 60px #ffd10024}
.wr-ventana::backdrop{background:#030406d9;backdrop-filter:blur(7px);-webkit-backdrop-filter:blur(7px)}
.wr-ventana *{box-sizing:border-box}
.wr-ventana :where(p,h2,h3,h4){color:inherit;font-size:inherit;line-height:1.5;margin:0}
.wr-arco{position:absolute;z-index:1;border-radius:50%;pointer-events:none;border:3px solid var(--wr-amarillo);filter:drop-shadow(0 0 10px #ffd100) drop-shadow(0 0 26px #ffd10099);opacity:.85}
.wr-arco-1{z-index:3;width:640px;height:640px;top:-470px;right:-330px;-webkit-mask:linear-gradient(200deg,transparent 30%,#000 55%,transparent 80%);mask:linear-gradient(200deg,transparent 30%,#000 55%,transparent 80%)}
.wr-arco-2{width:560px;height:560px;bottom:-430px;left:-260px;-webkit-mask:linear-gradient(20deg,transparent 25%,#000 50%,transparent 75%);mask:linear-gradient(20deg,transparent 25%,#000 50%,transparent 75%)}
.wr-arco-3{width:520px;height:520px;bottom:-420px;right:-200px;opacity:.55;-webkit-mask:linear-gradient(-20deg,transparent 30%,#000 52%,transparent 72%);mask:linear-gradient(-20deg,transparent 30%,#000 52%,transparent 72%)}
.wr-marco{position:relative;z-index:2;display:flex;flex-direction:column;height:100%}
.wr-cabeza{position:relative;flex:none;display:flex;align-items:center;gap:clamp(14px,2vw,24px);min-height:clamp(118px,15vh,172px);padding:clamp(16px,2.2vw,26px) clamp(18px,3vw,40px);overflow:hidden;border-bottom:1px solid #ffffff12}
.wr-foto{position:absolute;inset:0 0 0 30%;z-index:0;background:url('/img/comando/portada.jpg') 62% 46%/cover no-repeat;filter:saturate(1.08) brightness(.85)}
.wr-cabeza::after{content:'';position:absolute;inset:0;z-index:0;background:linear-gradient(180deg,transparent 50%,#07080bd9),linear-gradient(90deg,var(--wr-fondo) 33%,#07080b8c 50%,#07080b1f 68%,#07080b33 84%,#07080bb3);pointer-events:none}
.wr-cabeza>:not(.wr-foto){position:relative;z-index:1}
.wr-cara{flex:none;width:clamp(58px,6.4vw,92px);height:clamp(58px,6.4vw,92px);border-radius:50%;object-fit:cover;background:#16171c;border:3px solid var(--wr-amarillo);box-shadow:0 0 0 5px #ffd1001f,0 0 30px #ffd1008c}
.wr-titulos{flex:1;min-width:0}
.wr-antes{display:inline-block;padding:4px 13px;border-radius:999px;background:var(--wr-amarillo);color:#111;font-size:12.5px;font-weight:900;letter-spacing:.1em;text-transform:uppercase;box-shadow:0 0 18px #ffd10066}
.wr-titulos h2{margin-top:6px;font-size:clamp(24px,3.3vw,46px);font-weight:900;line-height:1.05;letter-spacing:-.01em}
.wr-acento{color:var(--wr-amarillo);text-shadow:0 0 22px #ffd10073}
.wr-fecha{display:flex;align-items:center;gap:8px;margin-top:8px!important;color:#d3d6de;font-size:clamp(13px,1.1vw,15.5px);font-weight:600}
.wr-fecha .wr-ico{color:var(--wr-amarillo);width:18px;height:18px}
.wr-botones{display:flex;flex:none;align-items:center;gap:12px;align-self:flex-start}
.wr-boton,.wr-cerrar{display:inline-flex;align-items:center;justify-content:center;gap:9px;min-height:48px;padding:0 22px;border:1px solid #ffffff33;border-radius:999px;background:#0b0c10b3;color:var(--wr-texto);font:inherit;font-size:15px;font-weight:800;cursor:pointer;backdrop-filter:blur(8px);-webkit-backdrop-filter:blur(8px);transition:border-color .2s,box-shadow .2s}
.wr-boton:hover,.wr-cerrar:hover{border-color:var(--wr-amarillo);box-shadow:0 0 18px #ffd10059}
.wr-cerrar{width:48px;padding:0}
.wr-ventana :is(button,a,summary):focus-visible{outline:3px solid var(--wr-amarillo);outline-offset:3px}
.wr-ico{width:20px;height:20px;flex:none;fill:none;stroke:currentColor;stroke-width:2;stroke-linecap:round;stroke-linejoin:round}
.wr-cuerpo{flex:1;min-height:0;overflow-y:auto;padding:clamp(18px,2.4vw,30px) clamp(18px,3vw,40px) 40px;scrollbar-gutter:stable;scrollbar-color:#ffd10066 transparent}
.wr-cifras{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:clamp(10px,1.4vw,18px)}
.wr-cifra{--c:var(--wr-amarillo);position:relative;display:grid;grid-template-columns:auto 1fr auto;align-items:center;gap:clamp(12px,1.2vw,18px);padding:clamp(14px,1.6vw,20px) clamp(14px,1.6vw,22px) clamp(20px,2vw,26px);border:1px solid color-mix(in srgb,var(--c) 38%,#2a2d38);border-radius:20px;background:radial-gradient(80% 120% at 0% 0%,color-mix(in srgb,var(--c) 12%,transparent),transparent 60%),var(--wr-vidrio);color:var(--wr-texto);font:inherit;text-align:left;cursor:pointer;overflow:hidden;transition:transform .2s,box-shadow .2s}
.wr-cifra:hover{transform:translateY(-2px);box-shadow:0 12px 34px -12px color-mix(in srgb,var(--c) 55%,transparent)}
.wr-cifra[aria-disabled="true"]{cursor:default}.wr-cifra[aria-disabled="true"]:hover{transform:none;box-shadow:none}
.wr-c-revisar{--c:var(--wr-amarillo)}.wr-c-bien{--c:var(--wr-verde)}.wr-c-normal{--c:var(--wr-azul)}.wr-c-vacio{--c:var(--wr-morado)}
.wr-cifra-ico{display:grid;place-items:center;width:clamp(46px,4.6vw,64px);height:clamp(46px,4.6vw,64px);border-radius:50%;background:radial-gradient(circle at 35% 30%,color-mix(in srgb,var(--c) 75%,#fff),var(--c) 55%,color-mix(in srgb,var(--c) 70%,#000));box-shadow:0 0 22px color-mix(in srgb,var(--c) 55%,transparent);color:#fff}
.wr-c-revisar .wr-cifra-ico{color:#1a1400}
.wr-cifra-ico .wr-ico{width:46%;height:46%;stroke-width:2.4}
.wr-cifra-txt b{display:block;font-size:clamp(32px,3.4vw,50px);font-weight:900;line-height:1;font-variant-numeric:tabular-nums}
.wr-cifra-txt span{display:block;margin-top:6px;color:#dfe2e8;font-size:clamp(13px,1.05vw,15px);font-weight:700}
.wr-cifra>.wr-ico{color:#ffffff99;width:22px;height:22px}
.wr-barra{position:absolute;left:clamp(14px,1.6vw,22px);right:clamp(14px,1.6vw,22px);bottom:12px;height:5px;border-radius:9px;background:#ffffff14;overflow:hidden}
.wr-barra i{display:block;height:100%;border-radius:inherit;background:var(--c);box-shadow:0 0 12px var(--c)}
.wr-titulo-sec{display:flex;align-items:center;gap:14px;margin:clamp(26px,3vw,38px) 0 16px}
.wr-titulo-sec>.wr-ico{width:30px;height:30px;color:var(--wr-amarillo);filter:drop-shadow(0 0 8px #ffd10080)}
.wr-titulo-sec h3{font-size:clamp(20px,2vw,28px);font-weight:900;white-space:nowrap}
.wr-titulo-sec small{padding-left:14px;border-left:2px solid #ffffff2e;color:var(--wr-suave);font-size:clamp(13px,1.05vw,15px);font-weight:600;white-space:nowrap}
.wr-titulo-sec::after{content:'';flex:1;height:1px;background:linear-gradient(90deg,#ffffff2e,transparent)}
.wr-indicadores{display:grid;grid-template-columns:repeat(auto-fill,minmax(min(100%,300px),1fr));gap:clamp(12px,1.4vw,18px)}
.wr-tile{--m:var(--wr-amarillo);position:relative;display:flex;flex-direction:column;gap:12px;padding:20px 22px 22px;border:1px solid #2a2d38;border-radius:20px;background:var(--wr-vidrio);overflow:hidden;scroll-margin-top:12px}
.wr-t-revisar{border-color:#ffd1008c;box-shadow:0 0 0 1px #ffd10026,0 14px 40px -16px #ffd10066,inset 0 1px 0 #ffd10026}
.wr-t-bien{border-color:#3ddc8459}
.wr-tile.wr-destello{animation:wr-destello 1.2s ease-out}
@keyframes wr-destello{0%{box-shadow:0 0 0 3px var(--wr-amarillo),0 0 40px #ffd100aa}100%{box-shadow:0 0 0 1px #ffd10026}}
.wr-deco{position:absolute;right:-6px;bottom:-6px;width:58%;max-width:210px;height:auto;color:var(--m);opacity:.13;pointer-events:none}
.wr-tile>*:not(.wr-deco){position:relative}
.wr-tile header{display:flex;align-items:center;gap:12px}
.wr-mod-ico{display:grid;place-items:center;flex:none;width:40px;height:40px;border-radius:12px;background:color-mix(in srgb,var(--m) 16%,transparent);color:var(--m);box-shadow:inset 0 0 0 1px color-mix(in srgb,var(--m) 35%,transparent)}
.wr-mod-ico .wr-ico{width:22px;height:22px}
.wr-tile header>div{flex:1;min-width:0}
.wr-tile h4{font-size:17px;font-weight:900;line-height:1.25}
.wr-dato{display:flex;align-items:center;gap:7px;margin-top:-4px!important;color:var(--wr-suave);font-size:13px;font-weight:600}
.wr-dato .wr-ico{width:15px;height:15px}
.wr-pill{flex:none;display:inline-flex;align-items:center;gap:7px;padding:5px 11px;border-radius:999px;border:1px solid color-mix(in srgb,var(--c) 55%,transparent);background:color-mix(in srgb,var(--c) 13%,#0b0c10);color:#fff;font-size:12px;font-weight:800;white-space:nowrap}
.wr-pill::before{content:'';width:8px;height:8px;border-radius:50%;background:var(--c);box-shadow:0 0 8px var(--c)}
.wr-etiqueta{display:block;color:#d9dce3;font-size:12.5px;font-weight:900;letter-spacing:.07em;text-transform:uppercase}
.wr-valor{display:flex;align-items:baseline;flex-wrap:wrap;gap:8px;margin-top:4px}
.wr-valor b{font-size:clamp(32px,3vw,44px);font-weight:900;line-height:1.05;font-variant-numeric:tabular-nums;letter-spacing:-.01em}
.wr-valor em{font-style:normal;font-size:17px;font-weight:800;color:#d9dce3}
.wr-resto{margin-top:6px!important;color:#e3e5ea;font-size:14.5px;line-height:1.45}
.wr-resto .wr-ico{display:inline-block;width:16px;height:16px;margin-right:5px;vertical-align:-3px;stroke-width:2.6}
.wr-baja{color:var(--wr-ambar)}.wr-sube{color:var(--wr-verde)}
.wr-tile ul{margin:0;padding:0;list-style:none}
.wr-tile li{position:relative;margin:0 0 8px;padding-left:18px;color:#e8eaef;font-size:14.5px;line-height:1.5}
.wr-tile li::before{content:'';position:absolute;left:0;top:.5em;width:8px;height:8px;border-radius:50%;background:#7d8290}
.wr-l-alerta::before{background:var(--wr-amarillo)!important;box-shadow:0 0 8px #ffd100aa}
.wr-l-bien::before{background:var(--wr-verde)!important;box-shadow:0 0 8px #3ddc8488}
.wr-principal{font-weight:700}
.wr-num{color:#fff;font-weight:800;font-variant-numeric:tabular-nums}
.wr-abrir{display:inline-flex;align-items:center;gap:9px;margin-top:auto;align-self:flex-start;padding:10px 18px;border:1.5px solid var(--wr-amarillo);border-radius:999px;background:#0b0c10cc;color:#fff;font-size:14px;font-weight:800;text-decoration:none;box-shadow:0 0 14px #ffd10040;transition:background .2s,box-shadow .2s}
.wr-abrir .wr-ico{width:17px;height:17px;color:var(--wr-amarillo)}
.wr-abrir:hover{background:#ffd1001f;box-shadow:0 0 22px #ffd10080}
.wr-recos{margin-top:clamp(14px,1.6vw,20px);padding:clamp(18px,2vw,26px);border:1px solid #ffd10040;border-radius:20px;background:radial-gradient(60% 140% at 0% 0%,#ffd10014,transparent 60%),var(--wr-vidrio)}
.wr-recos h4{display:flex;align-items:center;gap:10px;margin-bottom:14px!important;font-size:clamp(16px,1.4vw,19px);font-weight:900}
.wr-recos h4 .wr-ico{width:24px;height:24px;color:var(--wr-amarillo);filter:drop-shadow(0 0 6px #ffd10099)}
.wr-recos ol{display:grid;grid-template-columns:repeat(auto-fill,minmax(min(100%,420px),1fr));gap:12px;margin:0;padding:0;list-style:none}
.wr-reco{display:grid;grid-template-columns:auto 1fr;align-items:start;gap:0 14px;padding:14px 16px;border:1px solid #ffffff14;border-radius:16px;background:#0b0c1099}
.wr-reco .wr-mod-ico{width:36px;height:36px}
.wr-reco-txt{display:flex;flex-direction:column;gap:4px;min-width:0}
.wr-reco-accion{display:flex;flex-direction:column;gap:3px}
.wr-reco-accion+.wr-reco-accion{margin-top:8px;padding-top:8px;border-top:1px dashed #ffffff1f}
.wr-reco-mod{color:var(--wr-amarillo);font-size:13px;font-weight:900;letter-spacing:.04em;text-transform:uppercase}
.wr-reco-hacer{color:#fff;font-size:15px;font-weight:800;line-height:1.45}
.wr-reco-porque{color:var(--wr-suave);font-size:13.5px;line-height:1.45}
.wr-reco-porque .wr-num{color:#e8eaef}
.wr-reco a{align-self:flex-start;margin-top:6px;color:var(--wr-amarillo);font-size:13.5px;font-weight:800;text-decoration:none}
.wr-reco a:hover{text-decoration:underline}
.wr-ok{display:flex;align-items:center;gap:10px;color:#dfe2e8;font-size:15px}
.wr-ok .wr-ico{color:var(--wr-verde)}
.wr-vacio-grupo{margin-top:12px!important;color:var(--wr-suave);font-size:14px}
.wr-explica{margin-top:clamp(26px,3vw,38px);padding:clamp(18px,2.2vw,28px);border:1px solid #2a2d38;border-left:4px solid var(--wr-amarillo);border-radius:20px;background:var(--wr-vidrio)}
.wr-explica h3{display:flex;align-items:center;gap:10px;font-size:19px;font-weight:900}
.wr-explica h3 .wr-ico{color:var(--wr-amarillo)}
.wr-explica-nota{margin:2px 0 6px;color:var(--wr-suave);font-size:14px}
.wr-parrafos p{margin:0 0 9px;font-size:clamp(15px,1.15vw,16.5px);line-height:1.6;color:#e3e5ea}
.wr-parrafos>.wr-vineta{padding-left:18px;text-indent:-14px}
.wr-exp-grupo{display:flex;align-items:center;gap:12px;margin:22px 0 12px!important;color:var(--wr-amarillo)!important;font-size:14.5px!important;font-weight:900;letter-spacing:.06em;text-transform:uppercase}
.wr-exp-grupo::after{content:'';flex:1;height:1px;background:linear-gradient(90deg,#ffd10059,transparent)}
.wr-parrafos .wr-modulo-t{margin-top:14px;color:#fff;font-weight:900}
.wr-exp-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(min(100%,460px),1fr));gap:14px;align-items:start;margin:4px 0 16px}
.wr-exp-mod{padding:16px 18px 6px;border:1px solid #2a2d38;border-radius:16px;background:#0b0c1099}
.wr-exp-mod.wr-e-revisar{border-color:#ffd10059}
.wr-exp-cab{display:flex;align-items:center;gap:12px;margin-bottom:10px}
.wr-exp-cab h4{flex:1;min-width:0;font-size:16.5px;font-weight:900;color:#fff}
.wr-exp-cab .wr-mod-ico{width:34px;height:34px;border-radius:10px}
.wr-exp-cab .wr-mod-ico .wr-ico{width:19px;height:19px}
.wr-exp-mod p{font-size:15px;line-height:1.55}
.wr-exp-mod .wr-mide{color:var(--wr-suave);font-size:14px}
.wr-exp-mod .wr-vineta{position:relative;padding-left:18px}
.wr-exp-mod .wr-el-dato{color:#fff;font-weight:700}
.wr-exp-mod .wr-que-es{color:#c3c7d0}
.wr-exp-mod .wr-que-es .wr-num{color:#e8eaef}
.wr-exp-mod .wr-vineta::before{content:'';position:absolute;left:0;top:.62em;width:8px;height:8px;border-radius:50%;background:#7d8290}
.wr-parrafos .wr-consejo{margin:0 0 12px 18px;padding:8px 12px;border-left:3px solid var(--wr-amarillo);border-radius:0 10px 10px 0;background:#ffd1000f;color:#fff}
.wr-consejo b{color:var(--wr-amarillo);font-weight:900}
.wr-pensando{display:flex;align-items:center;gap:10px;margin:12px 0 0;color:var(--wr-suave);font-size:14px;font-weight:700}
.wr-pensando[hidden]{display:none}
.wr-puntos{display:inline-flex;gap:4px}.wr-puntos i{width:7px;height:7px;border-radius:50%;background:var(--wr-amarillo);animation:wr-punto 1s infinite ease-in-out}
.wr-puntos i:nth-child(2){animation-delay:.15s}.wr-puntos i:nth-child(3){animation-delay:.3s}
@keyframes wr-punto{0%,80%,100%{opacity:.25}40%{opacity:1}}
.wr-pie{margin-top:26px!important;color:var(--wr-suave);font-size:14px}
@media(max-width:1100px){.wr-cifras{grid-template-columns:repeat(2,minmax(0,1fr))}}
@media(max-width:760px){.wr-ventana{width:100vw;height:100dvh;border:0;border-radius:0}.wr-foto{inset:0;opacity:.35}.wr-boton span{display:none}.wr-boton{width:48px;padding:0}.wr-titulo-sec small{display:none}.wr-arco{display:none}}
@media(max-width:480px){.wr-cifras{grid-template-columns:1fr 1fr}.wr-cifra{grid-template-columns:1fr;gap:8px}.wr-cifra>.wr-ico{display:none}}
@media(prefers-reduced-motion:no-preference){.wr-ventana[open]{animation:wr-entrar .45s cubic-bezier(.16,1,.3,1)}.wr-ventana[open]::backdrop{animation:wr-fondo .3s ease-out}
  .wr-tile,.wr-cifra,.wr-recos{animation:wr-subir .55s cubic-bezier(.16,1,.3,1) backwards;animation-delay:calc(var(--i,0) * 45ms + 90ms)}
  .wr-arco{animation:wr-brillo 5s ease-in-out infinite alternate}}
@keyframes wr-entrar{from{opacity:0;transform:translateY(16px) scale(.98)}}
@keyframes wr-fondo{from{opacity:0}}
@keyframes wr-subir{from{opacity:0;transform:translateY(12px)}}
@keyframes wr-brillo{from{opacity:.55}to{opacity:.95}}
@media print{.wr-ventana{display:none}}`;

// ---------- Íconos (trazos de 24 × 24) ----------
const I = {
  voz: '<path d="M4 9.5h3.5L12 5.5v13l-4.5-4H4z"/><path d="M15.5 9a4 4 0 0 1 0 6M18 6.5a7.5 7.5 0 0 1 0 11"/>',
  cerrar: '<path d="M6 6l12 12M18 6 6 18"/>',
  calendario: '<rect x="3.5" y="5" width="17" height="15.5" rx="2.5"/><path d="M3.5 10h17M8 3v4M16 3v4"/>',
  barras: '<path d="M5 20V12M10 20V6M15 20v-9M20 20V9"/>',
  flecha: '<path d="M5 12h14M13 6l6 6-6 6"/>',
  derecha: '<path d="m9 6 6 6-6 6"/>',
  baja: '<path d="M12 5v14M6 13l6 6 6-6"/>',
  sube: '<path d="M12 19V5M6 11l6-6 6 6"/>',
  idea: '<path d="M9 18h6M10 21h4"/><path d="M12 3a6 6 0 0 0-3.6 10.8c.6.5 1 1.2 1.1 2.2h5c.1-1 .5-1.7 1.1-2.2A6 6 0 0 0 12 3z"/>',
  explica: '<path d="M4 5h16v11H9l-5 4z"/><path d="M8 9h8M8 12.5h5"/>',
  revisar: '<rect x="5" y="3.5" width="14" height="17" rx="2.5"/><path d="M9 8.5h6M9 12h6M9 15.5h4"/>',
  bien: '<path d="m5 12.5 4.5 4.5L19 7.5"/>',
  normal: '<path d="M20 12a8 8 0 0 1-14.3 4.9M4 12A8 8 0 0 1 18.3 7.1"/><path d="M18.5 3v4.3h-4.3M5.5 21v-4.3h4.3"/>',
  vacio: '<path d="M7 18a4.5 4.5 0 0 1-.4-9A6 6 0 0 1 18 8.5a4.3 4.3 0 0 1-.5 9.5"/><path d="M12 12v8M9 15l3-3 3 3"/>',
  ok: '<circle cx="12" cy="12" r="9"/><path d="m8 12.5 3 3 5-6"/>',
};
const ICONO_GRUPO: Record<GrupoModulo, string> = {
  warehouse: '<path d="M3 21V9.5L12 4l9 5.5V21"/><path d="M7 21v-7.5h10V21M7 17.2h10"/>',
  'service-level': '<circle cx="12" cy="12" r="9"/><circle cx="12" cy="12" r="5"/><circle cx="12" cy="12" r="1.4"/>',
};
/** Ícono y color de cada módulo (por su página). */
const MODULO: Record<string, { trazo: string; color: string }> = {
  '/inventario': { trazo: '<path d="M12 21s-7-6.2-7-11.5a7 7 0 0 1 14 0C19 14.8 12 21 12 21z"/><circle cx="12" cy="9.5" r="2.6"/>', color: '#ffd100' },
  '/estibas': { trazo: '<rect x="3" y="13" width="8" height="7" rx="1"/><rect x="13" y="13" width="8" height="7" rx="1"/><rect x="8" y="4" width="8" height="7" rx="1"/>', color: '#f3f4f6' },
  '/estibas-certificadas': { trazo: '<path d="M3 16h18M3 20h18M5 16v4M12 16v4M19 16v4"/><rect x="6" y="5" width="12" height="8" rx="1.5"/><path d="m9.5 9 1.8 1.8L15 7.2"/>', color: '#22c55e' },
  '/bloqueados': { trazo: '<rect x="5" y="10.5" width="14" height="10" rx="2"/><path d="M8.5 10.5V7.5a3.5 3.5 0 0 1 7 0v3"/>', color: '#ef4444' },
  '/bajas': { trazo: '<circle cx="12" cy="12" r="9"/><path d="M12 7v10M7.5 12.5 12 17l4.5-4.5"/>', color: '#ff9f1a' },
  '/wip': { trazo: '<rect x="5" y="4" width="14" height="17" rx="2"/><path d="M9 4V2.8h6V4M9 13l2 2 4-4"/>', color: '#b06bff' },
  '/ofe': { trazo: '<path d="M4 17a8 8 0 1 1 16 0"/><path d="m12 17 4-5"/><circle cx="12" cy="17" r="1.3"/>', color: '#22d3ee' },
  '/t1': { trazo: '<path d="M2 6.5h11v10H2zM13 10h4.2l3.3 3.4v3.1H13z"/><circle cx="6" cy="17.5" r="1.8"/><circle cx="17" cy="17.5" r="1.8"/>', color: '#4f8dff' },
  '/activos': { trazo: '<path d="M10 6h10M10 12h10M10 18h10"/><path d="m3.5 6 1.2 1.2L7.2 5M3.5 12l1.2 1.2L7.2 11M3.5 18l1.2 1.2L7.2 17"/>', color: '#3ddc84' },
  '/formularios': { trazo: '<path d="M10 6h10M10 12h10M10 18h10"/><path d="m3.5 6 1.2 1.2L7.2 5M3.5 12l1.2 1.2L7.2 11M3.5 18l1.2 1.2L7.2 17"/>', color: '#3ddc84' },
  '/solicitudes': { trazo: '<path d="M3 7.5 12 3l9 4.5v9L12 21l-9-4.5z"/><path d="M3 7.5 12 12l9-4.5M12 12v9"/>', color: '#f472b6' },
  '/panel': { trazo: '<path d="M5 19c0-8 5-13 14-14-1 9-6 14-14 14z"/><path d="m5 19 7-7"/>', color: '#a3e635' },
  '/preventas': { trazo: '<path d="M3 4h2l2.4 10.5h10.2L20 7H6.2"/><circle cx="9" cy="19" r="1.5"/><circle cx="17" cy="19" r="1.5"/>', color: '#22d3ee' },
  '/if': { trazo: '<path d="M12 3 5 6v5c0 4.5 3 8 7 10 4-2 7-5.5 7-10V6z"/><path d="m9 12 2 2 4-4"/>', color: '#a3e635' },
  '/forecast': { trazo: '<path d="M3 17l6-6 4 4 8-8"/><path d="M15 7h6v6"/>', color: '#ffd100' },
};
const MODULO_OTRO = { trazo: '<rect x="4" y="4" width="7" height="7" rx="1.5"/><rect x="13" y="4" width="7" height="7" rx="1.5"/><rect x="4" y="13" width="7" height="7" rx="1.5"/><rect x="13" y="13" width="7" height="7" rx="1.5"/>', color: '#ffd100' };
const deModulo = (ruta: string) => MODULO[ruta.split(/[?#]/)[0]] ?? MODULO_OTRO;
/** El adorno del fondo de cada tarjeta: barras y una línea que sube. */
const DECO = '<g fill="currentColor"><rect x="20" y="70" width="16" height="50" rx="3"/><rect x="46" y="58" width="16" height="62" rx="3"/><rect x="72" y="76" width="16" height="44" rx="3"/><rect x="98" y="44" width="16" height="76" rx="3"/><rect x="124" y="30" width="16" height="90" rx="3"/><rect x="150" y="14" width="16" height="106" rx="3"/></g><path d="M10 62 54 40l26 14 48-30 40-14" fill="none" stroke="currentColor" stroke-width="4" stroke-linecap="round" stroke-linejoin="round"/>';

/** Abre la ventana del resumen en "doc" (la página de afuera si Walle está en el chat flotante). Solo hay una a la vez. */
export function abrirResumen(doc: Document, datos: DatosResumen, al: { escuchar: (texto: string) => void; callar: () => void }): VentanaResumen {
  const estilo = doc.getElementById('wrEstilo') ?? doc.head.appendChild(Object.assign(doc.createElement('style'), { id: 'wrEstilo' }));
  estilo.textContent = ESTILO;
  const anterior = doc.getElementById('wrResumen') as HTMLDialogElement | null;
  if (anterior?.open) anterior.close();
  anterior?.remove();
  const el = <K extends keyof HTMLElementTagNameMap>(etiqueta: K, clase?: string, texto?: string): HTMLElementTagNameMap[K] => {
    const e = doc.createElement(etiqueta);
    if (clase) e.className = clase;
    if (texto !== undefined) e.textContent = texto;
    return e;
  };
  const svg = (trazos: string, clase = 'wr-ico', caja = '0 0 24 24') => {
    const s = doc.createElementNS('http://www.w3.org/2000/svg', 'svg');
    s.setAttribute('viewBox', caja);
    s.setAttribute('class', clase);
    s.setAttribute('aria-hidden', 'true');
    s.innerHTML = trazos;
    return s;
  };
  /** El texto con sus cifras resaltadas. */
  const conCifras = <T extends HTMLElement>(destino: T, texto: string): T => {
    for (const p of partirCifras(texto)) destino.append(p.cifra ? el('strong', 'wr-num', p.texto) : p.texto);
    return destino;
  };
  const claseLinea = (l: ModuloResumen['lineas'][number]) =>
    [l.nivel === 'alerta' ? 'wr-l-alerta' : l.nivel === 'bien' ? 'wr-l-bien' : '', l.principal ? 'wr-principal' : ''].filter(Boolean).join(' ') || undefined;
  const iconoModulo = (ruta: string) => {
    const m = deModulo(ruta);
    const caja = el('span', 'wr-mod-ico');
    caja.style.setProperty('--m', m.color);
    caja.append(svg(m.trazo));
    return caja;
  };
  const enlace = (m: ModuloResumen) => {
    const a = el('a', 'wr-abrir');
    a.href = m.ruta;
    a.target = '_top';
    a.append(svg(deModulo(m.ruta).trazo), el('span', undefined, `Abrir ${m.modulo}`), svg(I.flecha));
    return a;
  };
  const pill = (e: EstadoModulo) => el('span', `wr-pill wr-c-${e}`, NOMBRE_ESTADO[e]);
  const titulo = (icono: string, texto: string, nota?: string) => {
    const h = el('div', 'wr-titulo-sec');
    h.append(svg(icono), el('h3', undefined, texto));
    if (nota) h.append(el('small', undefined, nota));
    return h;
  };

  const v = el('dialog', 'wr-ventana');
  v.id = 'wrResumen';
  v.setAttribute('aria-labelledby', 'wrTitulo');
  for (const n of [1, 2, 3]) v.append(el('div', `wr-arco wr-arco-${n}`));
  const marco = el('div', 'wr-marco');
  const d = datos.detalle;
  const { modulos, sinDatos } = d;
  const grupos = gruposDe(d);
  const cuantos = (n: number, uno: string, varios: string) => (n === 1 ? uno : varios.replace('#', String(n)));

  // Encabezado: Walle, el título, la fecha, la foto del camión y los botones (queda fijo arriba).
  const cabeza = el('header', 'wr-cabeza');
  const foto = el('div', 'wr-foto');
  const cara = el('img', 'wr-cara');
  cara.src = '/img/wall-e/cara.png?v=walle2';
  cara.alt = '';
  const titulos = el('div', 'wr-titulos');
  const h2 = el('h2');
  h2.id = 'wrTitulo';
  h2.append(d.grupo ? 'Resumen de ' : 'Resumen de la ', el('span', 'wr-acento', d.grupo ? NOMBRE_GRUPO[d.grupo] : 'operación'));
  const fecha = el('p', 'wr-fecha');
  fecha.append(svg(I.calendario), `${datos.fecha} · con los últimos datos de ${cuantos(modulos.length, '1 módulo', '# módulos')}${d.grupo ? ` de ${NOMBRE_GRUPO[d.grupo]}` : ''}`);
  titulos.append(el('p', 'wr-antes', 'Walle te explica'), h2, fecha);
  const escuchar = el('button', 'wr-boton');
  escuchar.type = 'button';
  escuchar.setAttribute('aria-label', 'Escuchar la explicación');
  escuchar.append(svg(I.voz), el('span', undefined, 'Escuchar'));
  const cerrar = el('button', 'wr-cerrar');
  cerrar.type = 'button';
  cerrar.setAttribute('aria-label', 'Cerrar el resumen');
  cerrar.append(svg(I.cerrar));
  const botones = el('div', 'wr-botones');
  botones.append(escuchar, cerrar);
  cabeza.append(foto, cara, titulos, botones);

  const cuerpo = el('div', 'wr-cuerpo');

  // Cómo va todo, en cuatro cifras: un clic lleva a la primera tarjeta de ese estado.
  const cuenta = { revisar: 0, bien: 0, normal: 0 } as Record<EstadoModulo, number>;
  for (const m of modulos) cuenta[estadoModulo(m)]++;
  const total = Math.max(1, modulos.length + sinDatos.length);
  const cifras = el('section', 'wr-cifras');
  cifras.setAttribute('aria-label', 'Cómo va');
  const tarjetas = new Map<ModuloResumen, HTMLElement>();
  let pie: HTMLElement | null = null;
  ([
    ['revisar', cuenta.revisar, cuenta.revisar === 1 ? 'Módulo para revisar' : 'Módulos para revisar'],
    ['bien', cuenta.bien, cuenta.bien === 1 ? 'Va bien' : 'Van bien'],
    ['normal', cuenta.normal, 'Sin novedad'],
    ['vacio', sinDatos.length, 'Sin datos cargados'],
  ] as const).forEach(([estado, n, texto], i) => {
    const c = el('button', `wr-cifra wr-c-${estado}`);
    c.type = 'button';
    c.style.setProperty('--i', String(i));
    if (!n) c.setAttribute('aria-disabled', 'true');
    const ico = el('span', 'wr-cifra-ico');
    ico.append(svg(I[estado]));
    const textos = el('div', 'wr-cifra-txt');
    textos.append(el('b', undefined, String(n)), el('span', undefined, texto));
    const barra = el('span', 'wr-barra');
    const relleno = el('i');
    relleno.style.width = `${n ? Math.max(8, Math.round((n / total) * 100)) : 0}%`;
    barra.append(relleno);
    c.append(ico, textos, svg(I.derecha), barra);
    c.addEventListener('click', () => {
      if (!n) return;
      const destino = estado === 'vacio' ? pie : [...tarjetas].find(([m]) => estadoModulo(m) === estado)?.[1];
      if (!destino) return;
      destino.scrollIntoView({ behavior: 'smooth', block: 'start' });
      destino.classList.remove('wr-destello');
      void destino.offsetWidth;
      destino.classList.add('wr-destello');
    });
    cifras.append(c);
  });
  cuerpo.append(cifras);

  // Grupo por grupo (primero Warehouse): sus indicadores clave y lo que Walle recomienda.
  let k = 4;
  for (const g of grupos) {
    const revisar = g.modulos.filter(m => estadoModulo(m) === 'revisar').length;
    const nota = [cuantos(g.modulos.length, '1 módulo', '# módulos'), revisar ? cuantos(revisar, '1 para revisar', '# para revisar') : 'nada urgente'].join(' · ');
    cuerpo.append(titulo(ICONO_GRUPO[g.id], grupos.length > 1 || d.grupo ? g.nombre : 'Indicadores clave', nota));
    if (!g.modulos.length) { cuerpo.append(el('p', 'wr-vacio-grupo', `Sin datos cargados todavía: ${g.sinDatos.join(', ')}.`)); continue; }
    const indicadores = el('section', 'wr-indicadores');
    indicadores.setAttribute('aria-label', `Indicadores clave de ${g.nombre}`);
    for (const m of enOrden(g.modulos)) {
      const e = estadoModulo(m);
      const tile = el('article', `wr-tile wr-t-${e}`);
      tile.style.setProperty('--i', String(k++));
      tile.style.setProperty('--m', deModulo(m.ruta).color);
      tarjetas.set(m, tile);
      tile.append(svg(DECO, 'wr-deco', '0 0 180 124'));
      const cab = el('header');
      const nombre = el('div');
      nombre.append(el('h4', undefined, m.modulo));
      const conCifra = [...m.lineas.filter(l => l.principal), ...m.lineas].map(l => ({ l, c: cifraDeLinea(l.texto) })).find(x => x.c);
      cab.append(iconoModulo(m.ruta), nombre, pill(e));
      tile.append(cab);
      // La fecha de los datos va debajo, a todo lo ancho (al lado del título no cabe).
      if (conCifra?.c?.fecha) { const f = el('p', 'wr-dato'); f.append(svg(I.calendario), `Datos del ${conCifra.c.fecha}`); tile.append(f); }
      if (conCifra?.c) {
        const { etiqueta, cifra, unidad, resto } = conCifra.c;
        const grande = el('div');
        // La etiqueta solo si dice algo más que el nombre del módulo («OFE» en la tarjeta de OFE sobra).
        if (etiqueta.toLowerCase() !== m.modulo.toLowerCase()) grande.append(el('span', 'wr-etiqueta', etiqueta));
        const valor = el('p', 'wr-valor');
        valor.append(el('b', undefined, cifra));
        if (unidad) valor.append(el('em', undefined, unidad));
        grande.append(valor);
        if (resto) {
          const r = el('p', 'wr-resto');
          // «(−2,6 % vs. el día anterior)»: con la flecha de si sube o baja.
          const signo = /^\(?\s*([−+-])/.exec(resto)?.[1];
          if (signo) r.append(svg(signo === '+' ? I.sube : I.baja, `wr-ico ${signo === '+' ? 'wr-sube' : 'wr-baja'}`));
          grande.append(conCifras(r, resto));
        }
        tile.append(grande);
      }
      // Además de la cifra: lo que hay que revisar primero, luego lo principal y lo que va bien (máximo tres líneas).
      const usada = conCifra?.l;
      const extra = [
        ...m.lineas.filter(l => l.nivel === 'alerta'),
        ...m.lineas.filter(l => l.principal && l.nivel !== 'alerta'),
        ...m.lineas.filter(l => l.nivel === 'bien' && !l.principal),
        ...(usada ? [] : m.lineas.slice(0, 1)),
      ].filter((l, j, todas) => l !== usada && todas.indexOf(l) === j).slice(0, 3);
      if (extra.length) {
        const ul = el('ul');
        for (const l of extra) ul.append(conCifras(el('li', claseLinea(l)), l.texto));
        tile.append(ul);
      }
      tile.append(enlace(m));
      indicadores.append(tile);
    }
    cuerpo.append(indicadores);

    // Lo que Walle recomienda en este grupo: en cada módulo con algo para revisar, qué hacer con cada alerta y por qué.
    const recos = el('section', 'wr-recos');
    recos.style.setProperty('--i', String(k++));
    const h = el('h4');
    h.append(svg(I.idea), `Walle recomienda en ${g.nombre}`);
    recos.append(h);
    const lista = recomendaciones(g.modulos);
    if (!lista.length) {
      const ok = el('p', 'wr-ok');
      ok.append(svg(I.ok), `Todo en orden: ningún módulo de ${g.nombre} tiene algo para revisar. Sigue con la operación normal.`);
      recos.append(ok);
    } else {
      const ol = el('ol');
      for (const r of lista) {
        const li = el('li', 'wr-reco');
        const txt = el('div', 'wr-reco-txt');
        txt.append(el('span', 'wr-reco-mod', r.modulo));
        for (const x of r.acciones) {
          const accion = el('div', 'wr-reco-accion');
          accion.append(el('span', 'wr-reco-hacer', x.hacer), conCifras(el('span', 'wr-reco-porque', 'Por qué: '), `${x.porque}.`));
          txt.append(accion);
        }
        const abrir = el('a', undefined, `Abrir ${r.modulo} →`);
        abrir.href = r.ruta;
        abrir.target = '_top';
        txt.append(abrir);
        li.append(iconoModulo(r.ruta), txt);
        ol.append(li);
      }
      recos.append(ol);
    }
    if (g.sinDatos.length) recos.append(el('p', 'wr-vacio-grupo', `Sin datos cargados todavía: ${g.sinDatos.join(', ')}.`));
    cuerpo.append(recos);
  }

  // La explicación de Walle, a lo ancho: grupo por grupo, una tarjeta por módulo con todo lo que muestra, qué significa
  // cada dato y sus consejos; al final, por dónde empezar (y el análisis de Claude cuando llega).
  const explica = el('section', 'wr-explica');
  explica.setAttribute('aria-live', 'polite');
  const parrafos = el('div', 'wr-parrafos');
  const aviso = el('p', 'wr-pensando');
  const puntos = el('span', 'wr-puntos');
  puntos.append(el('i'), el('i'), el('i'));
  aviso.append(puntos, el('span', undefined, 'Lo estoy pensando con más detalle…'));
  aviso.hidden = true;
  const hExplica = el('h3');
  hExplica.append(svg(I.explica), 'Lo que te explico');
  explica.append(hExplica, el('p', 'wr-explica-nota', 'Módulo por módulo: qué mide, qué significa cada dato y qué hacer.'), parrafos, aviso);
  const porTitulo = new Map(modulos.map(m => [tituloModulo(m), m]));
  const CLASE: Partial<Record<TipoParrafo, string>> = { vineta: 'wr-vineta', mide: 'wr-mide', modulo: 'wr-modulo-t' };
  let explicacion: string[] = [];
  const ponerExplicacion = (lista: string[]) => {
    explicacion = lista;
    parrafos.replaceChildren();
    let rejilla: HTMLElement | null = null, tarjeta: HTMLElement | null = null, modulo: ModuloResumen | null = null;
    for (const t of lista.map(x => x.trim())) {
      const tipo = tipoParrafo(t);
      if (tipo === 'grupo') { rejilla = tarjeta = modulo = null; parrafos.append(el('p', 'wr-exp-grupo', t.replace(/:$/, ''))); continue; }
      const m = tipo === 'modulo' ? porTitulo.get(t) : undefined;
      if (m) {
        const e = estadoModulo(m);
        modulo = m;
        rejilla ??= parrafos.appendChild(el('div', 'wr-exp-grid'));
        tarjeta = rejilla.appendChild(el('article', `wr-exp-mod wr-e-${e}`));
        const cab = el('div', 'wr-exp-cab');
        cab.append(iconoModulo(m.ruta), el('h4', undefined, m.modulo), pill(e));
        tarjeta.append(cab);
        continue;
      }
      // Un texto suelto (o un título que no es de un módulo) cierra la tarjeta.
      if (tipo === 'texto' || tipo === 'modulo') rejilla = tarjeta = modulo = null;
      const destino = tarjeta ?? parrafos;
      if (tipo === 'consejo') {
        const p = el('p', 'wr-consejo');
        p.append(el('b', undefined, 'Consejo: '));
        destino.append(conCifras(p, t.slice('Consejo:'.length).trim()));
      } else if (tipo === 'vineta' && modulo) {
        // Dentro de la tarjeta: el dato en blanco y lo que significa más suave; el punto lleva el color de la línea (amarillo
        // si es para revisar, verde si va bien).
        const texto = t.slice(2);
        const dato = modulo.lineas.map(x => ({ l: x, sin: x.texto.replace(/[.:;\s]+$/, '') })).find(x => texto.startsWith(x.sin));
        const p = el('p', ['wr-vineta', dato?.l.nivel === 'alerta' ? 'wr-l-alerta' : dato?.l.nivel === 'bien' ? 'wr-l-bien' : ''].filter(Boolean).join(' '));
        const corte = dato ? dato.sin.length + 1 : texto.length;
        p.append(conCifras(el('span', 'wr-el-dato'), texto.slice(0, corte)));
        if (corte < texto.length) p.append(conCifras(el('span', 'wr-que-es'), texto.slice(corte)));
        destino.append(p);
      } else destino.append(conCifras(el('p', CLASE[tipo]), t));
    }
  };
  ponerExplicacion(datos.explicacion);
  cuerpo.append(explica);
  if (sinDatos.length) { pie = el('p', 'wr-pie', `Sin datos cargados todavía: ${sinDatos.join(', ')}.`); cuerpo.append(pie); }
  marco.append(cabeza, cuerpo);
  v.append(marco);
  doc.body.append(v);

  escuchar.addEventListener('click', () => al.escuchar(explicacion.join(' ').replace(/•\s*/g, '')));
  cerrar.addEventListener('click', () => v.close());
  // Clic en el fondo oscuro (fuera de la ventana): se cierra.
  v.addEventListener('click', ev => {
    if (ev.target !== v) return;
    const r = v.getBoundingClientRect();
    if (ev.clientX < r.left || ev.clientX > r.right || ev.clientY < r.top || ev.clientY > r.bottom) v.close();
  });
  v.addEventListener('close', () => { al.callar(); v.remove(); });
  v.showModal();
  cerrar.focus();
  return {
    ponerExplicacion,
    pensando: si => { aviso.hidden = !si; },
    abierta: () => v.isConnected && v.open,
    cerrar: () => { if (v.open) v.close(); },
  };
}
