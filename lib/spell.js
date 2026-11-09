'use strict';
// Autocorrect: common typing mistakes, fixed as a word is finished. Shared by
// the browser (as you type) and the tests.
//
// Deliberately a list of known misspellings, not a guess at the "nearest"
// word: guessing would "correct" names, places and words it doesn't know.
// Each entry here is never a real word in its own right.

(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.Spell = factory();
})(typeof self !== 'undefined' ? self : this, function () {

  const FIXES = {
    // everyday English
    teh: 'the', adn: 'and', nad: 'and', taht: 'that', hte: 'the', fo: 'of', ot: 'to', yuo: 'you', waht: 'what',
    recieve: 'receive', recieved: 'received', reciept: 'receipt', recipt: 'receipt',
    seperate: 'separate', seperately: 'separately', definately: 'definitely', defintely: 'definitely',
    accomodation: 'accommodation', accomodate: 'accommodate', acommodation: 'accommodation',
    occured: 'occurred', occuring: 'occurring', untill: 'until', wich: 'which', whcih: 'which', thier: 'their',
    beleive: 'believe', begining: 'beginning', calender: 'calendar', comming: 'coming', commited: 'committed',
    enviroment: 'environment', foward: 'forward', freind: 'friend', immediatly: 'immediately',
    independant: 'independent', knowlege: 'knowledge', noticable: 'noticeable', neccessary: 'necessary',
    nessesary: 'necessary', necesary: 'necessary', ocassion: 'occasion', occassion: 'occasion', ocasion: 'occasion',
    oppurtunity: 'opportunity', posession: 'possession', prefered: 'preferred', realy: 'really',
    recomend: 'recommend', recomended: 'recommended', refered: 'referred', relevent: 'relevant',
    resturant: 'restaurant', restaraunt: 'restaurant', similiar: 'similar', sucessful: 'successful',
    succesful: 'successful', tommorow: 'tomorrow', tomorow: 'tomorrow', tommorrow: 'tomorrow',
    truely: 'truly', wierd: 'weird', writting: 'writing', alot: 'a lot', aswell: 'as well', infront: 'in front',
    thankyou: 'thank you', thnaks: 'thanks', thansk: 'thanks', regrds: 'regards', reagrds: 'regards',
    ect: 'etc', dont: "don't", doesnt: "doesn't", didnt: "didn't", isnt: "isn't", wasnt: "wasn't",
    availabe: 'available', avaliable: 'available', availible: 'available', avialable: 'available',
    goverment: 'government', arrangment: 'arrangement', arrangments: 'arrangements', managment: 'management',
    maintainance: 'maintenance', maintanance: 'maintenance', mantainance: 'maintenance',
    guarentee: 'guarantee', gaurantee: 'guarantee', greatful: 'grateful', excercise: 'exercise',
    // events, stage and sound
    auditorim: 'auditorium', auditoruim: 'auditorium', aduitorium: 'auditorium', auditoium: 'auditorium',
    satge: 'stage', stgae: 'stage', chiars: 'chairs', cahirs: 'chairs', chiar: 'chair',
    tabel: 'table', tabels: 'tables', talbe: 'table', talbes: 'tables',
    sytem: 'system', systme: 'system', sysytem: 'system', soudn: 'sound', sonud: 'sound',
    speeker: 'speaker', speekers: 'speakers', speakres: 'speakers', microphne: 'microphone', mircophone: 'microphone',
    micorphone: 'microphone', ligthing: 'lighting', lighitng: 'lighting', ligting: 'lighting', ligths: 'lights',
    lihgts: 'lights', genrator: 'generator', generater: 'generator', gennerator: 'generator', genarator: 'generator',
    transportaion: 'transportation', transporation: 'transportation', trasportation: 'transportation',
    transportion: 'transportation', decoraton: 'decoration', decoartion: 'decoration', decration: 'decoration',
    decortion: 'decoration', backdorp: 'backdrop', bakdrop: 'backdrop', photograpy: 'photography',
    photographey: 'photography', videograpy: 'videography', vidoegraphy: 'videography', cateirng: 'catering',
    catring: 'catering', refreshmnets: 'refreshments', refrehsments: 'refreshments', invitaion: 'invitation',
    ancoring: 'anchoring', techincian: 'technician', technicain: 'technician', technican: 'technician',
    techician: 'technician', profesional: 'professional', professinal: 'professional', proffesional: 'professional',
    platfrom: 'platform', paltform: 'platform', barricdes: 'barricades', barricads: 'barricades', carpte: 'carpet',
    projecter: 'projector', proejctor: 'projector', screeen: 'screen', scren: 'screen', ledwall: 'LED wall',
    truse: 'truss', inaguration: 'inauguration', inaugration: 'inauguration', felicitaion: 'felicitation',
    // money and documents
    quotaion: 'quotation', quatation: 'quotation', qoutation: 'quotation', quoation: 'quotation',
    estimte: 'estimate', estimaton: 'estimation', invocie: 'invoice', invoive: 'invoice', invioce: 'invoice',
    paymnet: 'payment', paymet: 'payment', pyament: 'payment', advnace: 'advance', advace: 'advance',
    balence: 'balance', balanace: 'balance', complimentry: 'complimentary', complementry: 'complimentary',
    accesories: 'accessories', accessores: 'accessories', charegs: 'charges', chrages: 'charges',
    transpotation: 'transportation', inclusing: 'including', includng: 'including', exclusing: 'excluding',
  };

  /** Keep the shape the word was typed in: "Chiars" -> "Chairs", "CHIARS" -> "CHAIRS". */
  function matchCase(typed, fix) {
    if (typed.length > 1 && typed === typed.toUpperCase()) return fix.toUpperCase();
    if (typed[0] === typed[0].toUpperCase() && typed[0] !== typed[0].toLowerCase()) {
      return fix[0].toUpperCase() + fix.slice(1);
    }
    return fix;
  }

  /** The corrected word, or null when there's nothing to change. */
  function correct(word, ignore) {
    const w = String(word || '');
    const key = w.toLowerCase();
    if (!Object.prototype.hasOwnProperty.call(FIXES, key)) return null;
    if (ignore && ignore.has && ignore.has(key)) return null;
    const out = matchCase(w, FIXES[key]);
    return out === w ? null : out;
  }

  return { correct, FIXES };
});
