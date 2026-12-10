'use strict';
/* Standard-Sportarten und Startstand (68 Einträge aus Tourenbericht.xlsx) */

const DEFAULT_SPORTS = [
  {
    id: 'klettern',
    name: 'Klettern',
    sheet: 'Klettern',
    kind: 'routes',
    scaleFamily: 'rope',
    scale: 'uiaa',
    tags: ['Sportklettern', 'Alpin', 'Trad', 'Indoor'],
    styles: ['Onsight', 'Flash', 'Rotpunkt', 'Vorstieg', 'Toprope', 'Projekt'],
    showChart: true,
    created: '2014-09-28',
    fields: [
      { key: 'gebiet', label: 'Gebiet', type: 'text', placeholder: 'z. B. Albtal, Kochel' },
      { key: 'land', label: 'Land', type: 'text', placeholder: 'z. B. Deutschland' },
      { key: 'hoehe', label: 'Höhe', type: 'number', unit: 'm', placeholder: 'optional' },
      { key: 'partner', label: 'Partner', type: 'text', placeholder: 'z. B. Papa, Elif' },
      { key: 'verhaeltnisse', label: 'Verhältnisse', type: 'text', placeholder: 'optional' },
      { key: 'bemerkung', label: 'Bemerkung', type: 'textarea', placeholder: 'Notizen zur Session' },
    ],
  },
  {
    id: 'bouldern',
    name: 'Bouldern',
    sheet: 'Bouldern',
    kind: 'routes',
    scaleFamily: 'boulder',
    scale: 'fb',
    tags: ['Outdoor', 'Indoor', 'Fels', 'Board'],
    styles: ['Flash', 'Top', 'Projekt'],
    showChart: true,
    created: '2025-09-13',
    fields: [
      { key: 'gebiet', label: 'Gebiet / Halle', type: 'text', placeholder: 'z. B. Turtagro, Boulderraum' },
      { key: 'land', label: 'Land', type: 'text', placeholder: 'optional' },
      { key: 'partner', label: 'Partner', type: 'text', placeholder: 'optional' },
      { key: 'bemerkung', label: 'Bemerkung', type: 'textarea', placeholder: 'Notizen' },
    ],
  },
  {
    id: 'eisklettern',
    name: 'Eisklettern',
    sheet: 'Eisklettern',
    kind: 'routes',
    scaleFamily: 'ice',
    scale: 'wi',
    tags: [],
    styles: ['Vorstieg', 'Toprope', 'Nachstieg'],
    showChart: true,
    created: '2026-01-07',
    fields: [
      { key: 'gebiet', label: 'Gebiet', type: 'text', placeholder: 'z. B. Todtnau' },
      { key: 'land', label: 'Land', type: 'text', placeholder: 'optional' },
      { key: 'partner', label: 'Partner', type: 'text', placeholder: 'optional' },
      { key: 'verhaeltnisse', label: 'Eisverhältnisse', type: 'text', placeholder: 'z. B. Nass, spröde, kompakt' },
      { key: 'bemerkung', label: 'Bemerkung', type: 'textarea', placeholder: 'Notizen' },
    ],
  },
  {
    id: 'skitour',
    name: 'Skitour',
    sheet: 'Skitour',
    kind: 'tour',
    scaleFamily: null,
    scale: '',
    tags: [],
    styles: [],
    showChart: false,
    created: '2018-01-01',
    fields: [
      { key: 'berg', label: 'Berg / Route', type: 'text', placeholder: 'z. B. Clariden' },
      { key: 'land', label: 'Land', type: 'text', placeholder: 'optional' },
      { key: 'hoehe', label: 'Gipfelhöhe', type: 'number', unit: 'm' },
      { key: 'hm', label: 'Höhenmeter', type: 'number', unit: 'hm' },
      { key: 'lws', label: 'LWS', type: 'chips', options: ['1', '2', '3', '4', '5'] },
      { key: 'verhaeltnisse', label: 'Schnee & Verhältnisse', type: 'text', placeholder: 'z. B. Powder, Harsch, Firn' },
      { key: 'partner', label: 'Partner', type: 'text', placeholder: 'optional' },
      { key: 'bemerkung', label: 'Bemerkung', type: 'textarea', placeholder: 'Verlauf, Abfahrt, Besonderes' },
    ],
  },
  {
    id: 'splitboard',
    name: 'Splitboard',
    sheet: 'Splitboard',
    kind: 'tour',
    scaleFamily: null,
    scale: '',
    tags: [],
    styles: [],
    showChart: false,
    created: '2015-02-20',
    fields: [
      { key: 'berg', label: 'Berg / Route', type: 'text', placeholder: 'z. B. Valle Maira' },
      { key: 'land', label: 'Land', type: 'text', placeholder: 'optional' },
      { key: 'hoehe', label: 'Gipfelhöhe', type: 'number', unit: 'm' },
      { key: 'hm', label: 'Höhenmeter', type: 'number', unit: 'hm' },
      { key: 'lws', label: 'LWS', type: 'chips', options: ['1', '2', '3', '4', '5'] },
      { key: 'verhaeltnisse', label: 'Schnee & Verhältnisse', type: 'text', placeholder: 'optional' },
      { key: 'partner', label: 'Partner', type: 'text', placeholder: 'optional' },
      { key: 'bemerkung', label: 'Bemerkung', type: 'textarea', placeholder: 'Notizen' },
    ],
  },
  {
    id: 'hochtour',
    name: 'Hochtour',
    sheet: 'Hochtour',
    kind: 'tour',
    scaleFamily: null,
    scale: '',
    tags: [],
    styles: [],
    showChart: false,
    created: '2014-09-28',
    fields: [
      { key: 'berg', label: 'Berg / Route', type: 'text', placeholder: 'z. B. Gran Paradiso' },
      { key: 'land', label: 'Land', type: 'text', placeholder: 'optional' },
      { key: 'hoehe', label: 'Gipfelhöhe', type: 'number', unit: 'm' },
      { key: 'hm', label: 'Höhenmeter', type: 'number', unit: 'hm' },
      { key: 'verhaeltnisse', label: 'Verhältnisse', type: 'text', placeholder: 'Gletscher, Firn, Wetter' },
      { key: 'partner', label: 'Partner', type: 'text', placeholder: 'optional' },
      { key: 'bemerkung', label: 'Bemerkung', type: 'textarea', placeholder: 'Biwak, Hütte, Besonderes' },
    ],
  },
  {
    id: 'wandern',
    name: 'Wandern',
    sheet: 'Wandern',
    kind: 'tour',
    scaleFamily: null,
    scale: '',
    tags: [],
    styles: [],
    showChart: false,
    created: '2015-08-15',
    fields: [
      { key: 'berg', label: 'Berg / Route', type: 'text', placeholder: 'z. B. Kreuzeck' },
      { key: 'land', label: 'Land', type: 'text', placeholder: 'optional' },
      { key: 'hoehe', label: 'Gipfelhöhe', type: 'number', unit: 'm' },
      { key: 'hm', label: 'Höhenmeter', type: 'number', unit: 'hm' },
      { key: 'verhaeltnisse', label: 'Verhältnisse', type: 'text', placeholder: 'Wetter, Wegzustand' },
      { key: 'partner', label: 'Partner', type: 'text', placeholder: 'optional' },
      { key: 'bemerkung', label: 'Bemerkung', type: 'textarea', placeholder: 'Notizen' },
    ],
  },
];

const SEED_ENTRIES = [
    {
        "id":  "seed_1",
        "sportId":  "hochtour",
        "date":  "2014-09-28",
        "createdAt":  "2014-09-28T12:00",
        "data":  {
                     "berg":  "Galenstock",
                     "land":  "",
                     "hoehe":  3586,
                     "hm":  null,
                     "verhaeltnisse":  "Sonnig",
                     "partner":  "Ole, Papa",
                     "bemerkung":  "2. ter Versuch"
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_2",
        "sportId":  "splitboard",
        "date":  "2015-02-20",
        "createdAt":  "2015-02-20T12:00",
        "data":  {
                     "berg":  "",
                     "land":  "",
                     "hoehe":  null,
                     "hm":  null,
                     "verhaeltnisse":  "",
                     "partner":  "Pater, Papa, Lars, Ole, Ernst Göttler",
                     "bemerkung":  "Skitouren Valle Maira",
                     "lws":  ""
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_3",
        "sportId":  "wandern",
        "date":  "2015-08-15",
        "createdAt":  "2015-08-15T12:00",
        "data":  {
                     "berg":  "Glitertind",
                     "land":  "",
                     "hoehe":  2452,
                     "hm":  null,
                     "verhaeltnisse":  "Altschneefeld am Gipfel",
                     "partner":  "Peter, Papa",
                     "bemerkung":  "Rundtour 2Tage mit Zelt"
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_4",
        "sportId":  "hochtour",
        "date":  "2016-01-01",
        "createdAt":  "2016-01-01T12:00",
        "data":  {
                     "berg":  "Sustenhorn",
                     "land":  "",
                     "hoehe":  3502,
                     "hm":  null,
                     "verhaeltnisse":  "Winter, Kalt, zu wneig schnee zum Skitouren. Deswegen aufstieg mit Schneeschuhe",
                     "partner":  "Simon, Lukas, Papa",
                     "bemerkung":  "2Tage mit Biwak in Sustenhütte"
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_5",
        "sportId":  "hochtour",
        "date":  "2016-08-02",
        "createdAt":  "2016-08-02T12:00",
        "data":  {
                     "berg":  "Gran Paradiso",
                     "land":  "",
                     "hoehe":  4061,
                     "hm":  null,
                     "verhaeltnisse":  "Sonnig",
                     "partner":  "Simon, Papa",
                     "bemerkung":  ""
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_6",
        "sportId":  "hochtour",
        "date":  "2016-08-30",
        "createdAt":  "2016-08-30T12:00",
        "data":  {
                     "berg":  "Oberaarhorn",
                     "land":  "",
                     "hoehe":  3631,
                     "hm":  null,
                     "verhaeltnisse":  "Bewölkt",
                     "partner":  "Simon,Papa",
                     "bemerkung":  ""
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_7",
        "sportId":  "skitour",
        "date":  "2018-01-01",
        "createdAt":  "2018-01-01T12:00",
        "data":  {
                     "berg":  "Clariden",
                     "land":  "Schweiz",
                     "hoehe":  3267,
                     "hm":  null,
                     "verhaeltnisse":  "",
                     "partner":  "Lars, Papa",
                     "bemerkung":  "Im Winter Ski verloren bei Abfahrt. Im sommer nochmal auf den Gipfel zum suchen",
                     "lws":  ""
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_9",
        "sportId":  "skitour",
        "date":  "2019-01-01",
        "createdAt":  "2019-01-01T12:00",
        "data":  {
                     "berg":  "Gulderturm",
                     "land":  "",
                     "hoehe":  2511,
                     "hm":  null,
                     "verhaeltnisse":  "gut",
                     "partner":  "Noah Huber, Papa",
                     "bemerkung":  "",
                     "lws":  ""
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_10",
        "sportId":  "wandern",
        "date":  "2022-08-01",
        "createdAt":  "2022-08-01T12:00",
        "data":  {
                     "berg":  "Kreuzeck",
                     "land":  "",
                     "hoehe":  2376,
                     "hm":  null,
                     "verhaeltnisse":  "Sonnig",
                     "partner":  "Elif",
                     "bemerkung":  "2 Tage mit Zelt. Abstieg über steile Grasfelder, Sketchy"
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_11",
        "sportId":  "wandern",
        "date":  "2022-10-23",
        "createdAt":  "2022-10-23T12:00",
        "data":  {
                     "berg":  "Schafreuter",
                     "land":  "",
                     "hoehe":  2102,
                     "hm":  null,
                     "verhaeltnisse":  "Bewölkt",
                     "partner":  "",
                     "bemerkung":  "Forstweg mit Fahrrad"
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_12",
        "sportId":  "skitour",
        "date":  "2023-03-31",
        "createdAt":  "2023-03-31T12:00",
        "data":  {
                     "berg":  "Ätna",
                     "land":  "",
                     "hoehe":  3403,
                     "hm":  null,
                     "verhaeltnisse":  "Sehr wenig schnee",
                     "partner":  "Elif",
                     "bemerkung":  "Aufstieg bis auf 2200 und etwas Skifahren im Schneefeld",
                     "lws":  ""
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_13",
        "sportId":  "skitour",
        "date":  "2024-01-02",
        "createdAt":  "2024-01-02T12:00",
        "data":  {
                     "berg":  "San Giacomo",
                     "land":  "",
                     "hoehe":  2255,
                     "hm":  680,
                     "verhaeltnisse":  "gut",
                     "partner":  "Lukas, Magdalena, Papa",
                     "bemerkung":  "Auf dem Weg zum Ernst",
                     "lws":  ""
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_14",
        "sportId":  "skitour",
        "date":  "2024-01-06",
        "createdAt":  "2024-01-06T12:00",
        "data":  {
                     "berg":  "Punta Ciarmetta",
                     "land":  "",
                     "hoehe":  2310,
                     "hm":  705,
                     "verhaeltnisse":  "Wenig schnee",
                     "partner":  "Lukas, Magdalena, Papa",
                     "bemerkung":  "",
                     "lws":  ""
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_15",
        "sportId":  "skitour",
        "date":  "2024-01-14",
        "createdAt":  "2024-01-14T12:00",
        "data":  {
                     "berg":  "Gaishorn",
                     "land":  "",
                     "hoehe":  2247,
                     "hm":  null,
                     "verhaeltnisse":  "Sonnig",
                     "partner":  "Luizius, Luzius Eltern",
                     "bemerkung":  "Harsch am Gipfelhang. Dann Ostseitig ausgerichtete Rinnen gefahren ohne auf den Gipfel aufzusteigen",
                     "lws":  ""
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_16",
        "sportId":  "skitour",
        "date":  "2024-01-21",
        "createdAt":  "2024-01-21T12:00",
        "data":  {
                     "berg":  "Heißenplatte",
                     "land":  "",
                     "hoehe":  1593,
                     "hm":  833,
                     "verhaeltnisse":  "Sonnig",
                     "partner":  "",
                     "bemerkung":  "Erst genug schnee oberhalb von Baumgrenze",
                     "lws":  ""
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_17",
        "sportId":  "wandern",
        "date":  "2024-11-09",
        "createdAt":  "2024-11-09T12:00",
        "data":  {
                     "berg":  "Jägerkamp",
                     "land":  "",
                     "hoehe":  1746,
                     "hm":  null,
                     "verhaeltnisse":  "Sonnig",
                     "partner":  "Elif",
                     "bemerkung":  ""
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_18",
        "sportId":  "wandern",
        "date":  "2024-11-15",
        "createdAt":  "2024-11-15T12:00",
        "data":  {
                     "berg":  "Monte Chersogno",
                     "land":  "",
                     "hoehe":  3026,
                     "hm":  null,
                     "verhaeltnisse":  "Sonnig, schnee ab 2500",
                     "partner":  "Papa",
                     "bemerkung":  "Wennig schnee zu dieser Jahreszeit gehabt. Ab 2500 jedoch soviel, dass man spuren musste um Schatten. Steigeisen wären gut gewesen"
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_19",
        "sportId":  "skitour",
        "date":  "2024-12-09",
        "createdAt":  "2024-12-09T12:00",
        "data":  {
                     "berg":  "Taubenstein, Tanzeck",
                     "land":  "",
                     "hoehe":  1703,
                     "hm":  null,
                     "verhaeltnisse":  "nebelig",
                     "partner":  "Tobi",
                     "bemerkung":  "Umkehren leicht unter gipfel wegen zu wenig sicht",
                     "lws":  ""
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_20",
        "sportId":  "skitour",
        "date":  "2024-12-17",
        "createdAt":  "2024-12-17T12:00",
        "data":  {
                     "berg":  "Brauneck",
                     "land":  "",
                     "hoehe":  1555,
                     "hm":  864,
                     "verhaeltnisse":  "Sonnig, wenig schnee",
                     "partner":  "zhs",
                     "bemerkung":  "",
                     "lws":  ""
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_21",
        "sportId":  "skitour",
        "date":  "2025-01-11",
        "createdAt":  "2025-01-11T12:00",
        "data":  {
                     "berg":  "Hochtennscharte",
                     "land":  "",
                     "hoehe":  2500,
                     "hm":  null,
                     "verhaeltnisse":  "Vereinzelt alte Lawinenabgänge zu sehen",
                     "partner":  "Maximlian Rathgeb",
                     "bemerkung":  "Querung von Liftstatin Hoadl, Maxi hatte keine Felle. Er ist dann mit den Prototyp Holz Plates aufgestiegen (nach 100Hm gebrochen) deswegen nicht bis ganz ans ende der Rinne aufgestiegen.",
                     "lws":  ""
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_22",
        "sportId":  "skitour",
        "date":  "2025-01-18",
        "createdAt":  "2025-01-18T12:00",
        "data":  {
                     "berg":  "vorderes Dammkar",
                     "land":  "",
                     "hoehe":  2000,
                     "hm":  1700,
                     "verhaeltnisse":  "Harsch, Sonnig",
                     "partner":  "",
                     "bemerkung":  "",
                     "lws":  ""
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_23",
        "sportId":  "skitour",
        "date":  "2025-02-04",
        "createdAt":  "2025-02-04T12:00",
        "data":  {
                     "berg":  "Kreuzeck",
                     "land":  "",
                     "hoehe":  1640,
                     "hm":  944,
                     "verhaeltnisse":  "sonnig",
                     "partner":  "zhs",
                     "bemerkung":  "",
                     "lws":  ""
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_24",
        "sportId":  "skitour",
        "date":  "2025-03-17",
        "createdAt":  "2025-03-17T12:00",
        "data":  {
                     "berg":  "Roter Stein",
                     "land":  "",
                     "hoehe":  2366,
                     "hm":  418,
                     "verhaeltnisse":  "nebelig",
                     "partner":  "Papa",
                     "bemerkung":  "Umkehren ohne Gipfe, wegen nebel und Lawinenabgängen",
                     "lws":  ""
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_25",
        "sportId":  "skitour",
        "date":  "2025-03-18",
        "createdAt":  "2025-03-18T12:00",
        "data":  {
                     "berg":  "Rotspitz",
                     "land":  "",
                     "hoehe":  2517,
                     "hm":  1165,
                     "verhaeltnisse":  "Sonnig",
                     "partner":  "Papa",
                     "bemerkung":  "Nur bis Sattel 2500",
                     "lws":  ""
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_26",
        "sportId":  "skitour",
        "date":  "2025-03-19",
        "createdAt":  "2025-03-19T12:00",
        "data":  {
                     "berg":  "Eishora",
                     "land":  "",
                     "hoehe":  2457,
                     "hm":  1077,
                     "verhaeltnisse":  "Sonnig, LWS 3",
                     "partner":  "Papa",
                     "bemerkung":  "",
                     "lws":  "3"
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_27",
        "sportId":  "skitour",
        "date":  "2025-03-20",
        "createdAt":  "2025-03-20T12:00",
        "data":  {
                     "berg":  "Capanna Cristallina CAS",
                     "land":  "",
                     "hoehe":  2577,
                     "hm":  1244,
                     "verhaeltnisse":  "LWS 3 oder 4",
                     "partner":  "Papa",
                     "bemerkung":  "",
                     "lws":  ""
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_28",
        "sportId":  "skitour",
        "date":  "2025-03-21",
        "createdAt":  "2025-03-21T12:00",
        "data":  {
                     "berg":  "Cima die Lago",
                     "land":  "",
                     "hoehe":  2800,
                     "hm":  935,
                     "verhaeltnisse":  "LWS 3 oder 4",
                     "partner":  "Papa",
                     "bemerkung":  "eigentlich wollten wir christallina machen. LWS zu hoch, deswegen etwas flaches und abfahrt ins Tal über Gletscher und Poncione Val Piana",
                     "lws":  ""
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_29",
        "sportId":  "skitour",
        "date":  "2025-03-24",
        "createdAt":  "2025-03-24T12:00",
        "data":  {
                     "berg":  "Cabane de Tracuit CAS",
                     "land":  "",
                     "hoehe":  3255,
                     "hm":  1634,
                     "verhaeltnisse":  "LWS 2",
                     "partner":  "Papa",
                     "bemerkung":  "nicht Akklimatisiert, Koffeintablette hilft",
                     "lws":  "2"
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_30",
        "sportId":  "skitour",
        "date":  "2025-03-25",
        "createdAt":  "2025-03-25T12:00",
        "data":  {
                     "berg":  "Bishorn",
                     "land":  "",
                     "hoehe":  4149,
                     "hm":  1027,
                     "verhaeltnisse":  "LWS 2, im Laufe des Tages wurde es glaube ich höher",
                     "partner":  "Papa",
                     "bemerkung":  "Papas Board bei Abfahrt gebrochen, dann ablaufen. Hat ziemlich Lange gedaurt.",
                     "lws":  "2"
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_52",
        "sportId":  "eisklettern",
        "date":  "2026-01-07",
        "createdAt":  "2026-01-07T12:00",
        "data":  {
                     "gebiet":  "Todtnau",
                     "land":  "Deutschland",
                     "partner":  "Papa",
                     "verhaeltnisse":  "",
                     "bemerkung":  ""
                 },
        "tags":  [

                 ],
        "routes":  [
                       {
                           "grade":  "",
                           "scale":  "wi",
                           "name":  "",
                           "style":  "Toprope"
                       }
                   ]
    },
    {
        "id":  "seed_53",
        "sportId":  "eisklettern",
        "date":  "2026-01-23",
        "createdAt":  "2026-01-23T12:00",
        "data":  {
                     "gebiet":  "Todtnau",
                     "land":  "Deutschland",
                     "partner":  "Papa",
                     "verhaeltnisse":  "",
                     "bemerkung":  ""
                 },
        "tags":  [

                 ],
        "routes":  [
                       {
                           "grade":  "",
                           "scale":  "wi",
                           "name":  "",
                           "style":  "Toprope"
                       }
                   ]
    },
    {
        "id":  "seed_54",
        "sportId":  "skitour",
        "date":  "2026-03-08",
        "createdAt":  "2026-03-08T12:00",
        "data":  {
                     "berg":  "Alpspitze",
                     "land":  "",
                     "hoehe":  2628,
                     "hm":  1915,
                     "verhaeltnisse":  "Klettersteig gespurt, Seile teilweise frei, Crystalpowder - nicht gut abseits von Spur. Kalt in der der Nordwand, sehr warm außerhalb. Abfahrt: Ein Firnriss war zu sehen aber sonst schnee hart.",
                     "partner":  "Miximilian Rathgeb",
                     "bemerkung":  "Nordwandklettersteig im Winter. Mit Splitboard aus dem Tal aufgestiegen über das Skiegebiet (Leicht verlaufen auf einen Nebengipfel, dann abfahrt und 200hm mitder Bahn. Weiter über Klettersteig. Seil nicht notwendig, Shclinge schon (3h), Abfahrt über Ostwand und dann Skigebiet. Am ende kurz Lift genutzt",
                     "lws":  ""
                 },
        "tags":  [

                 ],
        "routes":  [

                   ]
    },
    {
        "id":  "seed_8",
        "sportId":  "klettern",
        "date":  "2018-08-27",
        "createdAt":  "2018-08-27T12:00",
        "data":  {
                     "gebiet":  "Bergseeschijen",
                     "land":  "",
                     "partner":  "Papa",
                     "hoehe":  2819,
                     "verhaeltnisse":  "Sonnig",
                     "bemerkung":  "Nur Nachstieg"
                 },
        "tags":  [
                     "Alpin"
                 ],
        "routes":  [
                       {
                           "grade":  "5+",
                           "scale":  "uiaa",
                           "name":  "",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_31",
        "sportId":  "klettern",
        "date":  "2025-04-04",
        "createdAt":  "2025-04-04T12:00",
        "data":  {
                     "gebiet":  "Paklenica",
                     "land":  "Kroatien",
                     "partner":  "Elif",
                     "hoehe":  null,
                     "verhaeltnisse":  "",
                     "bemerkung":  "Paklenica Schlucht anschauen und etwas klettern"
                 },
        "tags":  [
                     "Sportklettern"
                 ],
        "routes":  [
                       {
                           "grade":  "5",
                           "scale":  "uiaa",
                           "name":  "",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_32",
        "sportId":  "klettern",
        "date":  "2025-04-05",
        "createdAt":  "2025-04-05T12:00",
        "data":  {
                     "gebiet":  "Blagaj",
                     "land":  "Bosnien Herzogownia",
                     "partner":  "Elif",
                     "hoehe":  null,
                     "verhaeltnisse":  "",
                     "bemerkung":  ""
                 },
        "tags":  [
                     "Sportklettern"
                 ],
        "routes":  [
                       {
                           "grade":  "6",
                           "scale":  "uiaa",
                           "name":  "",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_33",
        "sportId":  "klettern",
        "date":  "2025-04-15",
        "createdAt":  "2025-04-15T12:00",
        "data":  {
                     "gebiet":  "Vikos",
                     "land":  "Griechenland",
                     "partner":  "Elif",
                     "hoehe":  null,
                     "verhaeltnisse":  "",
                     "bemerkung":  ""
                 },
        "tags":  [
                     "Sportklettern"
                 ],
        "routes":  [
                       {
                           "grade":  "7-",
                           "scale":  "uiaa",
                           "name":  "Filandiko Monopati",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_34",
        "sportId":  "klettern",
        "date":  "2025-04-22",
        "createdAt":  "2025-04-22T12:00",
        "data":  {
                     "gebiet":  "Loutra",
                     "land":  "Griechenland",
                     "partner":  "Elif",
                     "hoehe":  null,
                     "verhaeltnisse":  "",
                     "bemerkung":  ""
                 },
        "tags":  [
                     "Sportklettern"
                 ],
        "routes":  [
                       {
                           "grade":  "7",
                           "scale":  "uiaa",
                           "name":  "Kai",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_35",
        "sportId":  "klettern",
        "date":  "2025-04-25",
        "createdAt":  "2025-04-25T12:00",
        "data":  {
                     "gebiet":  "Jelasnica",
                     "land":  "Serbien",
                     "partner":  "Elif",
                     "hoehe":  null,
                     "verhaeltnisse":  "",
                     "bemerkung":  ""
                 },
        "tags":  [
                     "Sportklettern"
                 ],
        "routes":  [
                       {
                           "grade":  "6",
                           "scale":  "uiaa",
                           "name":  "Prvak",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_36",
        "sportId":  "klettern",
        "date":  "2025-07-13",
        "createdAt":  "2025-07-13T12:00",
        "data":  {
                     "gebiet":  "Oberreintal, Berggeistturm",
                     "land":  "Deutschland",
                     "partner":  "Papa",
                     "hoehe":  null,
                     "verhaeltnisse":  "",
                     "bemerkung":  "Regen hin und wieder. Deswegen einmal abseilen und dann wieder rein"
                 },
        "tags":  [
                     "Alpin"
                 ],
        "routes":  [
                       {
                           "grade":  "5",
                           "scale":  "uiaa",
                           "name":  "Altherrenpartie",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_37",
        "sportId":  "klettern",
        "date":  "2025-08-16",
        "createdAt":  "2025-08-16T12:00",
        "data":  {
                     "gebiet":  "As",
                     "land":  "Norwegen",
                     "partner":  "Elif",
                     "hoehe":  null,
                     "verhaeltnisse":  "",
                     "bemerkung":  "Norwegen 7+"
                 },
        "tags":  [
                     "Sportklettern"
                 ],
        "routes":  [
                       {
                           "grade":  "8",
                           "scale":  "uiaa",
                           "name":  "Wandkletterung",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_38",
        "sportId":  "bouldern",
        "date":  "2025-09-13",
        "createdAt":  "2025-09-13T12:00",
        "data":  {
                     "gebiet":  "Turtagro",
                     "land":  "Norwegen",
                     "partner":  "",
                     "bemerkung":  ""
                 },
        "tags":  [
                     "Outdoor",
                     "Fels"
                 ],
        "routes":  [
                       {
                           "grade":  "6A",
                           "scale":  "fb",
                           "name":  "Anders 30",
                           "style":  ""
                       },
                       {
                           "grade":  "6C",
                           "scale":  "fb",
                           "name":  "Ekskeriment",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_39",
        "sportId":  "bouldern",
        "date":  "2025-09-14",
        "createdAt":  "2025-09-14T12:00",
        "data":  {
                     "gebiet":  "As",
                     "land":  "Norwegen",
                     "partner":  "",
                     "bemerkung":  ""
                 },
        "tags":  [
                     "Outdoor",
                     "Fels"
                 ],
        "routes":  [
                       {
                           "grade":  "6A",
                           "scale":  "fb",
                           "name":  "Risset (Wounded Knee)",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_40",
        "sportId":  "klettern",
        "date":  "2025-09-19",
        "createdAt":  "2025-09-19T12:00",
        "data":  {
                     "gebiet":  "Albtal",
                     "land":  "Deutschland",
                     "partner":  "Papa",
                     "hoehe":  null,
                     "verhaeltnisse":  "",
                     "bemerkung":  "Hab ich glaube ich mit 15 das erste mal Rotpunkt begangen"
                 },
        "tags":  [
                     "Sportklettern"
                 ],
        "routes":  [
                       {
                           "grade":  "6",
                           "scale":  "uiaa",
                           "name":  "Ausstiegsvariante",
                           "style":  ""
                       },
                       {
                           "grade":  "6+",
                           "scale":  "uiaa",
                           "name":  "Silbermond",
                           "style":  "Rotpunkt"
                       },
                       {
                           "grade":  "7-",
                           "scale":  "uiaa",
                           "name":  "Kurz Meister Eder",
                           "style":  ""
                       },
                       {
                           "grade":  "7-",
                           "scale":  "uiaa",
                           "name":  "Kurz und Furz",
                           "style":  ""
                       },
                       {
                           "grade":  "7+",
                           "scale":  "uiaa",
                           "name":  "Kein Land in Sicht",
                           "style":  "Onsight"
                       },
                       {
                           "grade":  "7+",
                           "scale":  "uiaa",
                           "name":  "Schleicher",
                           "style":  "Onsight"
                       }
                   ]
    },
    {
        "id":  "seed_41",
        "sportId":  "klettern",
        "date":  "2025-09-24",
        "createdAt":  "2025-09-24T12:00",
        "data":  {
                     "gebiet":  "Drammen, Bera",
                     "land":  "Norwegen",
                     "partner":  "Lukas, Magdalena",
                     "hoehe":  null,
                     "verhaeltnisse":  "",
                     "bemerkung":  ""
                 },
        "tags":  [
                     "Sportklettern"
                 ],
        "routes":  [
                       {
                           "grade":  "5+",
                           "scale":  "uiaa",
                           "name":  "Sommerfugen",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_42",
        "sportId":  "klettern",
        "date":  "2025-09-27",
        "createdAt":  "2025-09-27T12:00",
        "data":  {
                     "gebiet":  "Beitostolen",
                     "land":  "Norwegen",
                     "partner":  "Lukas, Magdalena",
                     "hoehe":  null,
                     "verhaeltnisse":  "",
                     "bemerkung":  ""
                 },
        "tags":  [
                     "Sportklettern"
                 ],
        "routes":  [
                       {
                           "grade":  "7-/7",
                           "scale":  "uiaa",
                           "name":  "",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_43",
        "sportId":  "klettern",
        "date":  "2025-10-01",
        "createdAt":  "2025-10-01T12:00",
        "data":  {
                     "gebiet":  "Natten",
                     "land":  "Norwegen",
                     "partner":  "Lukas Magdalena",
                     "hoehe":  null,
                     "verhaeltnisse":  "",
                     "bemerkung":  "Durchgehender Handriss, garnicht so einfach"
                 },
        "tags":  [
                     "Trad"
                 ],
        "routes":  [
                       {
                           "grade":  "5+",
                           "scale":  "uiaa",
                           "name":  "Solstikk",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_44",
        "sportId":  "klettern",
        "date":  "2025-10-01",
        "createdAt":  "2025-10-01T12:00",
        "data":  {
                     "gebiet":  "Sperrebotn",
                     "land":  "Norwegen",
                     "partner":  "",
                     "hoehe":  null,
                     "verhaeltnisse":  "",
                     "bemerkung":  "Paar Hacken vorhanden"
                 },
        "tags":  [
                     "Trad"
                 ],
        "routes":  [
                       {
                           "grade":  "6+",
                           "scale":  "uiaa",
                           "name":  "Klubbruta",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_45",
        "sportId":  "klettern",
        "date":  "2025-10-01",
        "createdAt":  "2025-10-01T12:00",
        "data":  {
                     "gebiet":  "Sperrebotn",
                     "land":  "Norwegen",
                     "partner":  "",
                     "hoehe":  null,
                     "verhaeltnisse":  "",
                     "bemerkung":  ""
                 },
        "tags":  [
                     "Sportklettern"
                 ],
        "routes":  [
                       {
                           "grade":  "7-",
                           "scale":  "uiaa",
                           "name":  "Ufullkommenhetens rytter",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_46",
        "sportId":  "klettern",
        "date":  "2025-10-17",
        "createdAt":  "2025-10-17T12:00",
        "data":  {
                     "gebiet":  "Tofte",
                     "land":  "Norwegen",
                     "partner":  "Sonja Lechner",
                     "hoehe":  null,
                     "verhaeltnisse":  "",
                     "bemerkung":  "Keine gebhrten Standplätz. Sehr schön"
                 },
        "tags":  [
                     "Alpin"
                 ],
        "routes":  [
                       {
                           "grade":  "3",
                           "scale":  "uiaa",
                           "name":  "Diagonalmenningen",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_47",
        "sportId":  "klettern",
        "date":  "2025-10-17",
        "createdAt":  "2025-10-17T12:00",
        "data":  {
                     "gebiet":  "Tofte",
                     "land":  "Norwegen",
                     "partner":  "Sonja Lechner",
                     "hoehe":  null,
                     "verhaeltnisse":  "",
                     "bemerkung":  "Nur Handriss, sehr harte 5-"
                 },
        "tags":  [
                     "Trad"
                 ],
        "routes":  [
                       {
                           "grade":  "5-",
                           "scale":  "uiaa",
                           "name":  "Mejestix",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_48",
        "sportId":  "klettern",
        "date":  "2025-10-23",
        "createdAt":  "2025-10-23T12:00",
        "data":  {
                     "gebiet":  "Bohuslän",
                     "land":  "Schweden",
                     "partner":  "Papa",
                     "hoehe":  null,
                     "verhaeltnisse":  "",
                     "bemerkung":  "Keine Borhaken, wir haben irgendwas in dem Schwierigkeitsgrad gemacht. Dann regen"
                 },
        "tags":  [
                     "Trad"
                 ],
        "routes":  [
                       {
                           "grade":  "5",
                           "scale":  "uiaa",
                           "name":  "",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_49",
        "sportId":  "klettern",
        "date":  "2025-10-29",
        "createdAt":  "2025-10-29T12:00",
        "data":  {
                     "gebiet":  "Hyggen",
                     "land":  "Norwegen",
                     "partner":  "Papa",
                     "hoehe":  null,
                     "verhaeltnisse":  "",
                     "bemerkung":  "Diverse Routen, Schwierigste war glaub ich 6"
                 },
        "tags":  [
                     "Sportklettern"
                 ],
        "routes":  [
                       {
                           "grade":  "6",
                           "scale":  "uiaa",
                           "name":  "",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_50",
        "sportId":  "klettern",
        "date":  "2025-10-29",
        "createdAt":  "2025-10-29T12:00",
        "data":  {
                     "gebiet":  "Tofte",
                     "land":  "Norwegen",
                     "partner":  "Papa",
                     "hoehe":  null,
                     "verhaeltnisse":  "",
                     "bemerkung":  "Kein gebohrten Standplätze, ziemlich sketchy"
                 },
        "tags":  [
                     "Alpin"
                 ],
        "routes":  [
                       {
                           "grade":  "5+",
                           "scale":  "uiaa",
                           "name":  "",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_51",
        "sportId":  "klettern",
        "date":  "2025-10-31",
        "createdAt":  "2025-10-31T12:00",
        "data":  {
                     "gebiet":  "Sperrebotn",
                     "land":  "Norwegen",
                     "partner":  "",
                     "hoehe":  null,
                     "verhaeltnisse":  "",
                     "bemerkung":  ""
                 },
        "tags":  [
                     "Sportklettern"
                 ],
        "routes":  [
                       {
                           "grade":  "6+",
                           "scale":  "uiaa",
                           "name":  "Stay on these roads",
                           "style":  ""
                       },
                       {
                           "grade":  "7-",
                           "scale":  "uiaa",
                           "name":  "Symaskin",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_55",
        "sportId":  "klettern",
        "date":  "2026-05-21",
        "createdAt":  "2026-05-21T12:00",
        "data":  {
                     "gebiet":  "Albtal",
                     "land":  "Deutschland",
                     "partner":  "Peter, Papa",
                     "hoehe":  null,
                     "verhaeltnisse":  "",
                     "bemerkung":  ""
                 },
        "tags":  [
                     "Sportklettern"
                 ],
        "routes":  [
                       {
                           "grade":  "8-",
                           "scale":  "uiaa",
                           "name":  "Finger Killer",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_56",
        "sportId":  "klettern",
        "date":  "2026-05-22",
        "createdAt":  "2026-05-22T12:00",
        "data":  {
                     "gebiet":  "Pfriedler",
                     "land":  "Schweiz",
                     "partner":  "Papa",
                     "hoehe":  2514,
                     "verhaeltnisse":  "",
                     "bemerkung":  ""
                 },
        "tags":  [
                     "Alpin"
                 ],
        "routes":  [
                       {
                           "grade":  "6",
                           "scale":  "uiaa",
                           "name":  "",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_57",
        "sportId":  "klettern",
        "date":  "2026-05-23",
        "createdAt":  "2026-05-23T12:00",
        "data":  {
                     "gebiet":  "Schlüchttal, Tannholzwand",
                     "land":  "Deutschland",
                     "partner":  "Peter",
                     "hoehe":  null,
                     "verhaeltnisse":  "",
                     "bemerkung":  ""
                 },
        "tags":  [
                     "Alpin"
                 ],
        "routes":  [
                       {
                           "grade":  "5",
                           "scale":  "uiaa",
                           "name":  "Affenschaukel",
                           "style":  ""
                       }
                   ]
    },
    {
        "id":  "seed_58",
        "sportId":  "klettern",
        "date":  "2026-05-30",
        "createdAt":  "2026-05-30T12:00",
        "data":  {
                     "gebiet":  "Kochel, Traumfängerwand",
                     "land":  "Deutschland",
                     "partner":  "Maximlian Rathgeb",
                     "hoehe":  null,
                     "verhaeltnisse":  "",
                     "bemerkung":  "2.te Exe vorgeklippt wegen Sturzgefahr im Überhang"
                 },
        "tags":  [
                     "Sportklettern"
                 ],
        "routes":  [
                       {
                           "grade":  "6",
                           "scale":  "uiaa",
                           "name":  "Übertritt (trotz)",
                           "style":  ""
                       },
                       {
                           "grade":  "8",
                           "scale":  "uiaa",
                           "name":  "White Russian",
                           "style":  ""
                       },
                       {
                           "grade":  "6+/7-",
                           "scale":  "uiaa",
                           "name":  "Dirk Bach Memorial",
                           "style":  ""
                       },
                       {
                           "grade":  "6+/7-",
                           "scale":  "uiaa",
                           "name":  "Kati Maxi",
                           "style":  ""
                       }
                   ]
    }
];