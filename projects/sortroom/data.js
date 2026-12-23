/*
 * Demo data. Every company, person, number and letter here is invented.
 * Texts in three languages are objects { en, pl, ru }.
 * The big tables are generated from a fixed seed, so everyone sees the same numbers.
 */
(function () {
  "use strict";

  function L(en, pl, ru) {
    return { en: en, pl: pl, ru: ru };
  }
  function ean(id, prefix) {
    var twelve = (prefix || "2900000") + id; // 20-29: numbers for internal use, no real product has them
    return twelve + Checks.eanDigit(twelve);
  }
  var seed = 41;
  function rnd() {
    seed = (seed + 0x6d2b79f5) | 0;
    var t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  }

  var clients = {
    zielnik: { name: "Zielnik Dolny", person: "Hanna Wilk", mail: "biuro@zielnik-dolny.example", what: L("Tea and herb shop", "Sklep z herbatą i ziołami", "Магазин чая и трав") },
    mglisto: { name: "Café Mglisto", person: "Oskar Lis", mail: "hej@mglisto.example", what: L("Coffee bar", "Kawiarnia", "Кофейня") },
    rowerownia: { name: "Rowerownia Osiem", person: "Iga Sowa", mail: "sklep@rowerownia-osiem.example", what: L("Bike shop", "Sklep rowerowy", "Веломагазин") },
    latarnia: { name: "Hotel Stara Latarnia", person: "Marek Zięba", mail: "recepcja@stara-latarnia.example", what: L("Hotel", "Hotel", "Отель") },
    okruchy: { name: "Trzy Okruchy", person: "Lena Broda", mail: "zamowienia@trzy-okruchy.example", what: L("Bakery", "Piekarnia", "Пекарня") },
    morena: { name: "Kafle Morena", person: "Tomasz Gil", mail: "biuro@kafle-morena.example", what: L("Tile showroom", "Salon płytek", "Салон плитки") },
  };

  // ---- Products in the system ------------------------------------------------
  function P(id, client, name, price, vat) {
    return { id: String(id), client: client, name: name, price: price, vat: vat, ean: ean(id) };
  }
  var known = [
    P(20411, "zielnik", L("Rooibos with vanilla 100 g", "Rooibos z wanilią 100 g", "Ройбуш с ванилью 100 г"), 18.9, 23),
    P(20412, "zielnik", L("Chamomile flowers 50 g", "Kwiat rumianku 50 g", "Цветки ромашки 50 г"), 9.4, 8),
    P(20413, "zielnik", L("Peppermint 50 g", "Mięta pieprzowa 50 g", "Мята перечная 50 г"), 8.9, 8),
    P(20414, "zielnik", L("Earl Grey, blue flower 100 g", "Earl Grey z bławatkiem 100 g", "Эрл Грей с васильком 100 г"), 21.5, 23),
    P(20415, "zielnik", L("Sencha 100 g", "Sencha 100 g", "Сенча 100 г"), 26, 23),
    P(20416, "zielnik", L("Linden blossom 50 g", "Kwiat lipy 50 g", "Липовый цвет 50 г"), 11.2, 8),
    P(20417, "zielnik", L("Rosehip 200 g", "Dzika róża 200 g", "Шиповник 200 г"), 13.8, 8),
    P(20418, "zielnik", L("Ginger and lemon 100 g", "Imbir z cytryną 100 g", "Имбирь с лимоном 100 г"), 17.6, 23),
    P(20419, "zielnik", L("Assam 100 g", "Assam 100 g", "Ассам 100 г"), 22.4, 23),
    P(20420, "zielnik", L("Fennel seeds 100 g", "Nasiona kopru włoskiego 100 g", "Семена фенхеля 100 г"), 7.9, 8),
    P(20421, "zielnik", L("Nettle 50 g", "Pokrzywa 50 g", "Крапива 50 г"), 7.2, 8),
    P(20422, "zielnik", L("Hibiscus petals 100 g", "Płatki hibiskusa 100 g", "Лепестки гибискуса 100 г"), 12.3, 8),
    P(30121, "rowerownia", L("Inner tube 28 in", "Dętka 28 cali", "Камера 28 дюймов"), 19.9, 23),
    P(30122, "rowerownia", L("Chain, 9-speed", "Łańcuch 9-rzędowy", "Цепь на 9 скоростей"), 74, 23),
    P(30123, "rowerownia", L("Brake pads, pair", "Klocki hamulcowe, para", "Тормозные колодки, пара"), 29, 23),
    P(30124, "rowerownia", L("Front light", "Lampka przednia", "Передний фонарь"), 59, 23),
    P(30125, "rowerownia", L("Handlebar tape", "Owijka na kierownicę", "Обмотка руля"), 45, 23),
    P(30126, "rowerownia", L("Bottle cage", "Koszyk na bidon", "Флягодержатель"), 24.5, 23),
    P(30127, "rowerownia", L("Saddle bag", "Torba podsiodłowa", "Подседельная сумка"), 69, 23),
    P(30128, "rowerownia", L("Flat pedals, pair", "Pedały platformowe, para", "Педали-платформы, пара"), 89, 23),
    P(41051, "morena", L("Dune tile 20×20", "Płytka Dune 20×20", "Плитка Dune 20×20"), 129, 23),
    P(41052, "morena", L("Dune tile 30×60", "Płytka Dune 30×60", "Плитка Dune 30×60"), 149, 23),
    P(41053, "morena", L("Dune tile 60×60", "Płytka Dune 60×60", "Плитка Dune 60×60"), 169, 23),
    P(41054, "morena", L("Dune skirting", "Cokół Dune", "Плинтус Dune"), 39, 23),
    P(41055, "morena", L("Dune mosaic", "Mozaika Dune", "Мозаика Dune"), 219, 23),
    P(41056, "morena", L("Dune step tile", "Stopnica Dune", "Ступень Dune"), 98, 23),
    P(52011, "okruchy", L("Rye bread 800 g", "Chleb żytni 800 g", "Ржаной хлеб 800 г"), 14.5, 5),
    P(52012, "okruchy", L("Wheat sourdough 700 g", "Chleb pszenny na zakwasie 700 g", "Пшеничный на закваске 700 г"), 13.2, 5),
    P(52013, "okruchy", L("Challah 400 g", "Chałka 400 g", "Хала 400 г"), 11.9, 5),
    P(52014, "okruchy", L("Butter croissant", "Croissant maślany", "Круассан на масле"), 7.5, 5),
    P(52015, "okruchy", L("Cinnamon roll", "Bułka cynamonowa", "Булочка с корицей"), 8.9, 5),
  ];

  var types = [
    ["mglisto", 18, L("Mug", "Kubek", "Кружка")], ["mglisto", 9, L("Saucer", "Spodek", "Блюдце")],
    ["mglisto", 14, L("Glass", "Szklanka", "Стакан")], ["mglisto", 32, L("Milk jug", "Dzbanek do mleka", "Молочник")],
    ["zielnik", 21, L("Tea tin", "Puszka na herbatę", "Банка для чая")], ["zielnik", 16, L("Tea infuser", "Zaparzacz", "Ситечко для чая")],
    ["zielnik", 12, L("Herb jar", "Słoik na zioła", "Банка для трав")], ["rowerownia", 28, L("Grips", "Chwyty", "Грипсы")],
    ["rowerownia", 19, L("Bell", "Dzwonek", "Звонок")], ["rowerownia", 64, L("Bike lock", "Zapięcie rowerowe", "Велозамок")],
    ["rowerownia", 78, L("Basket", "Kosz na rower", "Корзина")], ["okruchy", 34, L("Bread tin", "Forma do chleba", "Форма для хлеба")],
    ["okruchy", 29, L("Proofing basket", "Koszyk rozrostowy", "Корзина для расстойки")], ["okruchy", 8, L("Paper bags", "Torby papierowe", "Бумажные пакеты")],
    ["morena", 84, L("Wall tile", "Płytka ścienna", "Плитка для стен")], ["morena", 96, L("Floor tile", "Płytka podłogowa", "Плитка для пола")],
    ["morena", 27, L("Grout", "Fuga", "Затирка")], ["latarnia", 38, L("Towel", "Ręcznik", "Полотенце")],
    ["latarnia", 44, L("Bath mat", "Dywanik łazienkowy", "Коврик для ванной")], ["latarnia", 72, L("Bed sheet", "Prześcieradło", "Простыня")],
  ];
  var lines = ["Fog", "Clay", "Moss", "Ink", "Salt", "Amber", "Oak", "Linen", "Slate"];
  var sizes = ["XS", "S", "M", "L", "XL", "×2", "×6"];

  var made = [];
  var nextId = 10001;
  for (var i = 0; made.length < 1217; i++) {
    var ty = types[i % types.length];
    var tail = " " + lines[Math.floor(i / types.length) % lines.length] + " " + sizes[Math.floor(i / (types.length * lines.length)) % sizes.length];
    made.push(P(nextId, ty[0], L(ty[2].en + tail, ty[2].pl + tail, ty[2].ru + tail), Math.round(ty[1] * (0.7 + rnd() * 0.9) * 10) / 10, 23));
    nextId += 1 + Math.floor(rnd() * 3);
  }
  var clean = made.map(function (p) { return Object.assign({}, p); });

  // Mistakes a real export has
  made[212].id = made[211].id;
  [97, 98, 431, 760, 1103].forEach(function (k) { made[k].vat = ""; });
  [150, 588, 589, 902].forEach(function (k) { made[k].ean = ""; });
  [333, 677, 1012].forEach(function (k) { made[k].ean = made[k].ean.slice(0, 12) + ((Number(made[k].ean[12]) + 3) % 10); });
  made[520].price = 0;
  made[845].price = made[845].price.toFixed(2).replace(".", ",") + " zł";
  made[274].name = L("RÄ™cznik Moss M", "RÄ™cznik Moss M", "RÄ™cznik Moss M");
  made[1130].name = L("PÅ‚ytka Oak XL", "PÅ‚ytka Oak XL", "PÅ‚ytka Oak XL");

  // Yesterday's export of the same table
  var before = clean.filter(function (p, k) { return k < 1170; }).map(function (p, k) {
    var q = Object.assign({}, p);
    if (k % 53 === 7) q.price = Math.round(p.price * 9.6) / 10;
    if (k === 640) q.price = Math.round(p.price * 4) / 10;
    return q;
  });
  [["9811", 0], ["9812", 4], ["9840", 9]].forEach(function (x) {
    before.push(Object.assign({}, clean[x[1]], { id: x[0] }));
  });

  // ---- Customers and invoices ------------------------------------------------
  var kindsOf = ["Sklep", "Studio", "Pracownia", "Hurt", "Bistro", "Galeria"];
  var words = ["Pod Lipą", "Czwórka", "Nad Rzeką", "Kolorowa", "Północ", "Mała Brama", "Zakątek", "Bursztyn", "Na Rogu", "Stary Młyn", "Dwa Światy", "Zielona", "Kamyk"];
  var cities = ["Gdańsk", "Poznań", "Lublin", "Kraków", "Toruń", "Wrocław", "Łódź", "Opole", "Gdynia"];
  var customers = [];
  for (i = 0; i < 312; i++) {
    customers.push([String(7001 + i), kindsOf[i % 6] + " " + words[(i * 5 + Math.floor(i / 6)) % 13], cities[Math.floor(rnd() * 9)], "biuro@klient-" + (7001 + i) + ".example", [7, 14, 14, 30][Math.floor(rnd() * 4)]]);
  }
  var customersBefore = customers.slice(0, 309);

  var invoices = [];
  for (i = 0; i < 486; i++) {
    var net = Math.round((120 + rnd() * rnd() * 4200) * 100) / 100;
    var vat = Math.round(net * 23) / 100;
    var day = 1 + Math.floor(i / 17.4);
    invoices.push([String(88001 + i), "FV/" + String(i + 1).padStart(4, "0"), String(7001 + Math.floor(rnd() * 312)), "2026-11-" + String(day).padStart(2, "0"), net, vat, Math.round((net + vat) * 100) / 100]);
  }
  invoices[133][6] = Math.round((invoices[133][6] + 10) * 100) / 100;
  invoices[402][6] = Math.round((invoices[402][6] - 0.9) * 100) / 100;
  var invoicesBefore = invoices.slice(0, 471);
  var netTotal = Math.round(invoices.reduce(function (s, r) { return s + r[4]; }, 0) * 100) / 100;

  // ---- Files from clients ----------------------------------------------------
  function R(id, name, price, vat, code) {
    return { id: id, name: name, price: price, vat: vat, ean: code };
  }
  function K(id) {
    return known.filter(function (p) { return p.id === String(id); })[0];
  }
  function same(id, change) {
    var p = K(id);
    var r = R(p.id, p.name, p.price, p.vat, p.ean);
    return Object.assign(r, change || {});
  }
  var badEan = ean(30122, "2910000");
  badEan = badEan.slice(0, 12) + ((Number(badEan[12]) + 1) % 10);

  var files = {
    zielnik: {
      name: "zielnik_cennik.xlsx", client: "zielnik",
      rows: [
        same(20411, { price: 19.9 }), same(20412, { price: 9.9 }), same(20413), same(20414, { price: 22.9 }), same(20415, { price: 260 }),
        same(20416, { price: 11.9, vat: "" }), same(20417), same(20418, { price: 18.4 }),
        same(20419, { name: L("Assam Gold 100 g", "Assam Gold 100 g", "Ассам Голд 100 г") }),
        same(20420, { price: 8.4 }), same(20420, { price: 8.9 }), same(20421, { price: 7.6 }),
        same(20422, { id: "24022", price: 12.9 }),
        R("", L("Lemon verbena 50 g", "Werbena cytrynowa 50 g", "Лимонная вербена 50 г"), 12.5, 8, ean(20423)),
      ],
    },
    rowerownia: {
      name: "kody_kreskowe.xlsx", client: "rowerownia",
      rows: [
        same(30121, { ean: ean(30121, "2910000") }), same(30122, { ean: badEan }), same(30123, { ean: ean(30123, "2910000") }), same(30124),
        same(30125, { ean: ean(30125, "2910000"), price: 47 }), same(30126, { vat: 32 }), same(30127), same(30128, { price: 92 }),
      ],
    },
    morena: {
      name: "dune_ceny.xlsx", client: "morena",
      rows: [
        same(41051, { price: 135 }), same(41052, { price: 156 }), same(41053, { price: 17.7 }), same(41054, { price: 41 }), same(41055), same(41056, { price: 104 }),
      ],
    },
    okruchy: {
      name: "pieczywo.xlsx", client: "okruchy",
      rows: [same(52011, { price: 14.9 }), same(52012, { price: 13.8 }), same(52013), same(52014, { price: 7.9 }), same(52015, { price: 9.4 })],
    },
  };
  Object.keys(files).forEach(function (k) {
    files[k].rows.forEach(function (r, n) { r.row = n + 2; }); // row 1 is the header
  });

  var bills = {
    mglisto: {
      name: "FV_118.pdf", no: "FV 118/11", client: "mglisto", seller: "Palarnia Cień", days: -3, due: 11,
      lines: [
        [L("Coffee beans, Brazil 1 kg", "Kawa ziarnista Brazylia 1 kg", "Кофе в зёрнах, Бразилия 1 кг"), 8, 80],
        [L("Coffee beans, Ethiopia 1 kg", "Kawa ziarnista Etiopia 1 kg", "Кофе в зёрнах, Эфиопия 1 кг"), 4, 103],
        [L("Paper filters, 100 pcs", "Filtry papierowe, 100 szt.", "Бумажные фильтры, 100 шт."), 14, 14],
      ],
      net: 1284, vat: 287.04, gross: 1571.04, // the lines give 1248: two digits are swapped
    },
    morena: {
      name: "FV_64B.pdf", no: "FV 64/B", client: "morena", seller: "Glina i Szkło", days: -2, due: 12,
      lines: [
        [L("Grout Fog 2 kg", "Fuga Fog 2 kg", "Затирка Fog 2 кг"), 24, 38.5],
        [L("Spacers 2 mm, pack", "Krzyżyki 2 mm, paczka", "Крестики 2 мм, упаковка"), 10, 12.9],
      ],
      net: 1053, vat: 242.19, gross: 1295.19,
    },
  };

  // ---- Mail ------------------------------------------------------------------
  // sort: quick (minutes), long (stages), data (a table to check). why: the rule that decided.
  var mails = [
    {
      id: "m1", client: "zielnik", day: 0, time: "08:42", unread: true, file: "zielnik", sort: "data", why: "table", due: 1,
      subject: L("New price list", "Nowy cennik", "Новый прайс-лист"),
      task: L("Check the new price list", "Sprawdzić nowy cennik", "Проверить новый прайс-лист"),
      body: L(
        "Good morning,\n\nthe new prices are attached, valid from the first of the month. The last tea on the list is new and has no number yet.\n\nPlease write if anything looks wrong.",
        "Dzień dobry,\n\nw załączniku nowe ceny, obowiązują od pierwszego dnia miesiąca. Ostatnia herbata na liście jest nowa i nie ma jeszcze numeru.\n\nProszę napisać, jeśli coś się nie zgadza.",
        "Доброе утро,\n\nво вложении новые цены, действуют с первого числа. Последний чай в списке новый, номера у него пока нет.\n\nНапишите, если что-то не сходится."
      ),
    },
    {
      id: "m2", client: "mglisto", day: 0, time: "08:15", unread: true, bill: "mglisto", sort: "quick", why: "bill", due: 0,
      subject: L("Invoice for the coffee", "Faktura za kawę", "Фактура за кофе"),
      task: L("Enter invoice FV 118/11", "Wprowadzić fakturę FV 118/11", "Внести фактуру FV 118/11"),
      steps: [L("Compare the total with the lines", "Porównać sumę z pozycjami", "Сверить сумму с позициями"), L("Enter the invoice in the system", "Wprowadzić fakturę do systemu", "Внести фактуру в систему")],
      body: L(
        "Hi,\n\nhere is the invoice from the roastery. Could you enter it today?",
        "Hej,\n\nprzesyłam fakturę z palarni. Da się wprowadzić ją dzisiaj?",
        "Привет,\n\nотправляю фактуру от обжарщика. Получится внести её сегодня?"
      ),
    },
    {
      id: "m3", client: "rowerownia", day: 0, time: "07:58", unread: true, file: "rowerownia", sort: "data", why: "table", due: 2,
      subject: L("Corrected barcodes", "Poprawione kody kreskowe", "Исправленные штрихкоды"),
      task: L("Check the corrected barcodes", "Sprawdzić poprawione kody", "Проверить исправленные штрихкоды"),
      body: L(
        "Hello,\n\nthe scanner did not read some of our products, so we printed new codes. The list is attached. Two prices changed as well.",
        "Dzień dobry,\n\nskaner nie czytał części naszych produktów, więc wydrukowaliśmy nowe kody. Lista w załączniku. Zmieniły się też dwie ceny.",
        "Здравствуйте,\n\nсканер не читал часть наших товаров, поэтому мы напечатали новые коды. Список во вложении. Ещё поменялись две цены."
      ),
    },
    {
      id: "m4", client: "latarnia", day: 0, time: "07:30", unread: false, sort: "long", why: "stages", due: 38,
      subject: L("Moving the whole hotel catalogue", "Przeniesienie całego katalogu hotelu", "Перенос всего каталога отеля"),
      task: L("Move the hotel catalogue", "Przenieść katalog hotelu", "Перенести каталог отеля"),
      steps: [L("Bed linen", "Pościel", "Постельное бельё"), L("Towels and bathroom", "Ręczniki i łazienka", "Полотенца и ванная"), L("Minibar", "Minibar", "Мини-бар"), L("Final check with the hotel", "Końcowe sprawdzenie z hotelem", "Итоговая проверка с отелем")],
      done: 1,
      body: L(
        "Good morning,\n\nwe would like to move our whole catalogue to the new structure: bed linen first, then towels, then the minibar. We want to finish by the end of next month.\n\nThe linen is ready on our side.",
        "Dzień dobry,\n\nchcemy przenieść cały katalog do nowej struktury: najpierw pościel, potem ręczniki, na końcu minibar. Chcielibyśmy skończyć do końca przyszłego miesiąca.\n\nPościel mamy już gotową.",
        "Доброе утро,\n\nхотим перенести весь каталог в новую структуру: сначала постельное бельё, потом полотенца, в конце мини-бар. Закончить хотелось бы до конца следующего месяца.\n\nБельё с нашей стороны готово."
      ),
    },
    {
      id: "m5", client: "okruchy", day: -1, time: "16:20", unread: false, sort: "quick", why: "question", due: 0,
      subject: L("New delivery address", "Nowy adres dostawy", "Новый адрес доставки"),
      task: L("Change the delivery address", "Zmienić adres dostawy", "Изменить адрес доставки"),
      steps: [L("Change the address in the system", "Zmienić adres w systemie", "Изменить адрес в системе"), L("Confirm to the client", "Potwierdzić klientowi", "Подтвердить клиенту")],
      body: L(
        "Hello,\n\nfrom Monday please deliver to ul. Przykładowa 12, entrance from the yard. The old address is closed.",
        "Dzień dobry,\n\nod poniedziałku prosimy o dostawy na ul. Przykładową 12, wejście od podwórka. Stary adres jest nieaktualny.",
        "Здравствуйте,\n\nс понедельника доставляйте, пожалуйста, на ul. Przykładowa 12, вход со двора. Старый адрес больше не действует."
      ),
    },
    {
      id: "m6", client: "morena", day: -1, time: "15:05", unread: false, file: "morena", sort: "data", why: "table", due: 1,
      subject: L("Prices of the Dune series", "Ceny serii Dune", "Цены на серию Dune"),
      task: L("Check the Dune prices", "Sprawdzić ceny serii Dune", "Проверить цены серии Dune"),
      body: L(
        "Good afternoon,\n\nnew prices for the Dune series are in the table. The mosaic stays as it is.",
        "Dzień dobry,\n\nw tabeli są nowe ceny serii Dune. Mozaika zostaje bez zmian.",
        "Добрый день,\n\nв таблице новые цены на серию Dune. Мозаика остаётся без изменений."
      ),
    },
    {
      id: "m7", client: "mglisto", day: -1, time: "13:40", unread: false, sort: "long", why: "stages", due: 75,
      subject: L("Second café in spring", "Druga kawiarnia wiosną", "Вторая кофейня весной"),
      task: L("Prepare the second café", "Przygotować drugą kawiarnię", "Подготовить вторую кофейню"),
      steps: [L("Get the list of products", "Dostać listę produktów", "Получить список товаров"), L("Set up a separate price list", "Założyć osobny cennik", "Завести отдельный прайс"), L("Test import", "Import próbny", "Пробный импорт"), L("Go live before the opening", "Start przed otwarciem", "Запуск до открытия")],
      done: 2,
      body: L(
        "Hi,\n\nwe are opening a second place in spring. The products will be mostly the same, but with their own prices. The product list is ready, more details to follow.",
        "Hej,\n\nwiosną otwieramy drugi lokal. Produkty będą w większości te same, ale z osobnymi cenami. Lista produktów jest gotowa, resztę szczegółów doślemy.",
        "Привет,\n\nвесной открываем вторую точку. Товары в основном те же, но с отдельными ценами. Список товаров готов, остальное пришлём позже."
      ),
    },
    {
      id: "m8", client: "morena", day: -1, time: "11:12", unread: false, bill: "morena", sort: "quick", why: "bill", due: 0,
      subject: L("Invoice FV 64/B", "Faktura FV 64/B", "Фактура FV 64/B"),
      task: L("Enter invoice FV 64/B", "Wprowadzić fakturę FV 64/B", "Внести фактуру FV 64/B"),
      steps: [L("Compare the total with the lines", "Porównać sumę z pozycjami", "Сверить сумму с позициями"), L("Enter the invoice in the system", "Wprowadzić fakturę do systemu", "Внести фактуру в систему")],
      done: 1,
      body: L("Good morning,\n\nthe invoice for grout and spacers is attached.", "Dzień dobry,\n\nw załączniku faktura za fugę i krzyżyki.", "Доброе утро,\n\nво вложении фактура за затирку и крестики."),
    },
    {
      id: "m9", client: "latarnia", day: -1, time: "09:50", unread: false, sort: "quick", why: "question", due: 1,
      subject: L("Re: VAT on towels", "Re: VAT na ręczniki", "Re: НДС на полотенца"),
      task: L("Set 23% VAT on towels", "Ustawić VAT 23% na ręczniki", "Поставить НДС 23% на полотенца"),
      steps: [L("Set the rate in the system", "Ustawić stawkę w systemie", "Поставить ставку в системе")],
      body: L("Hello,\n\nyou asked about the towels without a rate. All of them are 23%.", "Dzień dobry,\n\npytali Państwo o ręczniki bez stawki. Wszystkie mają 23%.", "Здравствуйте,\n\nвы спрашивали про полотенца без ставки. У всех 23%."),
    },
  ];

  // Letters that arrive when the visitor presses "Check mail"
  var queue = [
    {
      id: "q1", client: "okruchy", day: 0, time: "", unread: true, file: "okruchy", sort: "data", why: "table", due: 2,
      subject: L("Bread prices", "Ceny pieczywa", "Цены на хлеб"),
      task: L("Check the bread prices", "Sprawdzić ceny pieczywa", "Проверить цены на хлеб"),
      body: L("Hello,\n\na short table today: four new prices, the challah stays the same.", "Dzień dobry,\n\ndziś krótka tabela: cztery nowe ceny, chałka bez zmian.", "Здравствуйте,\n\nсегодня короткая таблица: четыре новые цены, хала без изменений."),
    },
    {
      id: "q2", client: "zielnik", day: 0, time: "", unread: true, sort: "quick", why: "question", due: 0,
      subject: L("One more question", "Jeszcze jedno pytanie", "Ещё один вопрос"),
      task: L("Send the current price list", "Wysłać aktualny cennik", "Отправить текущий прайс"),
      steps: [L("Send the price list", "Wysłać cennik", "Отправить прайс")],
      body: L("Hi,\n\ncould you send me the price list that is in the system right now? I want to compare it on my side.", "Hej,\n\nczy możecie wysłać mi cennik, który jest teraz w systemie? Chcę porównać u siebie.", "Привет,\n\nможете прислать прайс, который сейчас в системе? Хочу сверить у себя."),
    },
  ];

  window.DATA = {
    L: L, clients: clients, files: files, bills: bills, mails: mails, queue: queue,
    products: made.concat(known), productsBefore: before.concat(known),
    customers: customers, customersBefore: customersBefore,
    invoices: invoices, invoicesBefore: invoicesBefore,
    invoiceTotal: Math.round((netTotal + 1640) * 100) / 100, // the system says there is one more invoice
    todos: [
      { id: "a", text: L("Call the hotel about the minibar", "Zadzwonić do hotelu w sprawie minibaru", "Позвонить в отель насчёт мини-бара"), done: false },
      { id: "b", text: L("Export invoices again", "Ponowić eksport faktur", "Выгрузить фактуры ещё раз"), done: false },
      { id: "c", text: L("Archive last year's templates", "Zarchiwizować szablony z zeszłego roku", "Убрать в архив прошлогодние шаблоны"), done: true },
    ],
  };
})();
