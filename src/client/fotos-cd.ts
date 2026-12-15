// Fotos de fondo de cada CD en el panel «CD del IF»: una foto de su ciudad, de Wikimedia Commons (licencias libres;
// los créditos salen al final del panel). Los archivos están en public/img/cd/, con el nombre del CD sin tildes.

export interface FotoCd { archivo: string; lugar: string; autor: string; licencia: string; fuente: string }

const FOTOS: Record<string, Omit<FotoCd, 'archivo'>> = {
  'apartado': { lugar: "Apartadó pictures", autor: "MateoPuertaLopez", licencia: "CC BY-SA 4.0", fuente: "https://commons.wikimedia.org/wiki/File:Apartad%C3%B3_pictures.jpg" },
  'atlantico': { lugar: "Barranquilla panoramica", autor: "Hsolp", licencia: "CC0", fuente: "https://commons.wikimedia.org/wiki/File:Barranquilla_panoramica.jpg" },
  'cartagena-ka': { lugar: "Atardecer en Cartagena de Indias desde La Popa.", autor: "Norma Gòmez", licencia: "CC BY 2.0", fuente: "https://commons.wikimedia.org/wiki/File:Atardecer_en_Cartagena_de_Indias_desde_La_Popa..jpg" },
  'caucasia': { lugar: "El río Cauca", autor: "corazon de melon", licencia: "CC BY-SA 2.0", fuente: "https://commons.wikimedia.org/wiki/File:El_r%C3%ADo_Cauca.jpg" },
  'corozal': { lugar: "Iglesia de San Onofre", autor: "Danlon001", licencia: "CC BY-SA 3.0", fuente: "https://commons.wikimedia.org/wiki/File:Iglesia_de_San_Onofre.jpg" },
  'cucuta': { lugar: "Panoramica de San José de Cúcuta.", autor: "EEIM", licencia: "CC BY-SA 3.0", fuente: "https://commons.wikimedia.org/wiki/File:Panoramica_de_San_Jos%C3%A9_de_C%C3%BAcuta..JPG" },
  'curumani': { lugar: "Curumaní CS - Col feb 2021", autor: "EEIM", licencia: "CC BY-SA 4.0", fuente: "https://commons.wikimedia.org/wiki/File:Curuman%C3%AD_CS_-_Col_feb_2021.jpg" },
  'fonseca': { lugar: "Bahia hondita", autor: "Uhkabu", licencia: "CC BY-SA 3.0", fuente: "https://commons.wikimedia.org/wiki/File:Bahia_hondita.JPG" },
  'galapa': { lugar: "Iglesiacandelariagalapa", autor: "Jdvillalobos", licencia: "CC BY-SA 4.0", fuente: "https://commons.wikimedia.org/wiki/File:Iglesiacandelariagalapa.jpg" },
  'la-arenosa': { lugar: "CaimandelRioGranMaleconBarranquilla", autor: "Jdvillalobos", licencia: "CC BY-SA 4.0", fuente: "https://commons.wikimedia.org/wiki/File:CaimandelRioGranMaleconBarranquilla.jpg" },
  'magangue': { lugar: "Puente-Rio Magdalena", autor: "Jhon Hegel Gutierrez", licencia: "CC BY-SA 2.0", fuente: "https://commons.wikimedia.org/wiki/File:Puente-Rio_Magdalena.jpg" },
  'monteria': { lugar: "Puente Segundo Centenario", autor: "Vgallego66", licencia: "CC BY-SA 4.0", fuente: "https://commons.wikimedia.org/wiki/File:Puente_Segundo_Centenario.jpg" },
  'riohacha': { lugar: "Muelle de Riohacha-20240826", autor: "Jdvillalobos", licencia: "CC BY-SA 4.0", fuente: "https://commons.wikimedia.org/wiki/File:Muelle_de_Riohacha-20240826.jpg" },
  'san-andres': { lugar: "Panorámica de San Andres", autor: "Mr.Jhosimar", licencia: "CC BY-SA 3.0", fuente: "https://commons.wikimedia.org/wiki/File:Panor%C3%A1mica_de_San_Andres.JPG" },
  'santa-marta': { lugar: "090 Irotama Santa Marta Colombia Sunset", autor: "David Shankbone", licencia: "CC BY-SA 3.0", fuente: "https://commons.wikimedia.org/wiki/File:090_Irotama_Santa_Marta_Colombia_Sunset.JPG" },
  'turbaco': { lugar: "Turbaco, Bolívar, Colombia", autor: "luis diaz", licencia: "CC BY 3.0", fuente: "https://commons.wikimedia.org/wiki/File:Turbaco,_Bol%C3%ADvar,_Colombia_-_panoramio.jpg" },
  'valledupar': { lugar: "Río Guatapurí, Valledupar", autor: "Jdvillalobos", licencia: "CC BY-SA 3.0", fuente: "https://commons.wikimedia.org/wiki/File:R%C3%ADo_Guatapur%C3%AD,_Valledupar.JPG" },
};

const clave = (nombre: string) => nombre.normalize('NFD').replace(/[̀-ͯ]/g, '').trim().toLowerCase().replace(/[^a-z0-9]+/g, '-');

/** La foto del CD (por su nombre, sin tildes), o null si no tiene. */
export function fotoDeCd(nombre: string): FotoCd | null {
  const k = clave(nombre);
  const f = FOTOS[k];
  return f ? { archivo: `/img/cd/${k}.jpg`, ...f } : null;
}
