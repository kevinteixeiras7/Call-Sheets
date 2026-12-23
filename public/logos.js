// Client logos for the top right of the call sheet, picked by the client's name in WorkBook.
// To add one: crop it to the artwork, save it as a PNG in assets/logos, and add a line here with its size in pixels.
export const LOGOS = [
  { client: /\bann summers\b/i, file: 'ann-summers.png', w: 750, h: 106 },
  { client: /\barsenal\b/i, file: 'arsenal.png', w: 441, h: 520 },
  { client: /\baspinal\b/i, file: 'aspinal.png', w: 900, h: 254 },
  { client: /\basprey\b/i, file: 'asprey.png', w: 262, h: 225 },
  { client: /\bboodles\b/i, file: 'boodles.png', w: 750, h: 202 },
  { client: /\bderek rose\b/i, file: 'derek-rose.png', w: 733, h: 150 },
  { client: /\bhayley menzies\b/i, file: 'hayley-menzies.png', w: 750, h: 105 },
  { client: /\bjimmy choo\b/i, file: 'jimmy-choo.png', w: 547, h: 77 },
  { client: /\bkurt geiger\b/i, file: 'kurt-geiger.png', w: 750, h: 58 },
  { client: /\block (&|and) co\b/i, file: 'lock-and-co.png', w: 800, h: 780 },
  { client: /\bmori\b/i, file: 'mori.png', w: 750, h: 295 },
  { client: /\boner( active)?\b/i, file: 'oner-active.png', w: 750, h: 214 },
  { client: /\bpolomi\b/i, file: 'polomi.png', w: 750, h: 100 },
  { client: /\bscarlett (&|and) jo\b/i, file: 'scarlett-and-jo.png', w: 750, h: 243 },
  { client: /\b(green sheep|snuz)\b/i, file: 'snuz.png', w: 750, h: 274 }, // Snuz is the Green Sheep Group brand
  { client: /\bstephen webster\b/i, file: 'stephen-webster.png', w: 750, h: 114 },
  { client: /\btala\b/i, file: 'tala.png', w: 750, h: 188 },
  { client: /\bwaterford\b/i, file: 'waterford.png', w: 750, h: 162 },
];
export const logoFor = client => LOGOS.find(l => l.client.test(client || '')) || null;

// "James Lock & Co Ltd" reads as "James Lock & Co" on a call sheet, and "Mileta Sports Ltd t/a TOG24" as "TOG24".
export const clientName = name => String(name || '').replace(/^.*\bt\/a\s+/i, '').replace(/\s*\(\d+\)\s*$/, '').replace(/[\s,]+(ltd|limited|llp|plc)\.?$/i, '').replace(/\s+/g, ' ').trim();
