function normalize(text) {
  return String(text || "")
    .toLowerCase()
    .replace(/ё/g, "е")
    .replace(/\s+/g, " ")
    .trim();
}

function normalizeFio(text) {
  return normalize(text).replace(/[^a-zа-я0-9 ]/gi, "");
}

function hasRibsMarker(value) {
  const text = String(value || "").toLowerCase().replace(/ё/g, "е");
  return text.includes("ribs") || text.includes("рибс") || /[rр][iи][bб][sс]/i.test(text);
}

export function canonicalRestaurantName(value) {
  const original = String(value || "").trim();
  const key = revenueNameKey(original);
  if (!key) return "";
  if (key.includes("фабрик") && (key.includes("кухн") || key.includes("белинского"))) {
    return "Фабрика кухни";
  }
  if (key.includes("жюль верн") || key.includes("жюльверн") || key.includes("ударник")
    || (key.includes("ленина") && key.includes("64"))) {
    return "Ленина, 64 Ударник";
  }
  if (key.includes("октября") && key.includes("2")) {
    return "Октября, 2 Самурай";
  }
  if ((key.includes("б покровская") || key.includes("большая покровская") || key.includes("бп")) && key.includes("59")) {
    return "Б. Покровская, 59 Самурай";
  }
  if ((key.includes("б покровская") || key.includes("большая покровская") || key.includes("бп")) && key.includes("63")) {
    return "Б. Покровская, 63 Самурай";
  }
  if ((key.includes("верхнепечер") || key.includes("верхне печер") || key.includes("вп")) && key.includes("14")) {
    return "Верхне-Печерская, 14Б Самурай";
  }
  if (key.includes("каспарус") || (key.includes("циолковского") && key.includes("19"))) {
    return "Циолковского, 19А Самурай";
  }
  if (key.includes("геологов") || key.includes("кварц") || (key.includes("гагарина") && key.includes("224"))) {
    return "Кварц, Гагарина, 224А";
  }
  if (key.includes("ошар") || key.includes("ресторан 19") || key.includes("ресторан xix")) {
    return "Ошарская, 8А 19";
  }
  if ((key.includes("гагарина") && key.includes("35")) || key.includes("парк швейцария")) {
    return "Парк Швейцария Самурай";
  }
  if (key.includes("моторн") && (key.includes("2к1") || key.includes("2 1"))) {
    return "Моторный, 2/1 доставка Самурай";
  }
  if (key.includes("коминтерн") && key.includes("166")) {
    return "Коминтерна 166 CALL CENTRE";
  }
  if (key.includes("коминтерн") && key.includes("115")) {
    return "Коминтерна, 115 Самурай";
  }
  if (key.includes("волжская") && key.includes("13")) {
    return "Волжская, 13 Самурай";
  }
  if (key.includes("веденяпина") && key.includes("1а")) {
    return "Веденяпина, 1А Самурай";
  }
  if (key.includes("ленина") && key.includes("36")) {
    return "Ленина, 36 Самурай";
  }
  if (key.includes("белинского") && key.includes("61") && hasRibsMarker(original)) {
    return "Белинского, 61 Рибс";
  }
  if (key.includes("белинского") && key.includes("61") && key.includes("достав")) {
    return "Белинского, 61 Самурай";
  }
  if ((key.includes("б покровская") || key.includes("большая покровская") || key.includes("бп")) && key.includes("63")) {
    return "Б. Покровская, 63 Самурай";
  }
  if ((key.includes("б покровская") || key.includes("большая покровская") || key.includes("бп")) && key.includes("59")) {
    return "Б. Покровская, 59 Самурай";
  }
  if (key.includes("винедо") || key.includes("vinedo")) {
    return "Октябрьская, 1 Винедо";
  }
  if (key.includes("белинского") && key.includes("61") && !key.includes("фабрик")) {
    return "Белинского, 61 Самурай";
  }
  return original;
}

function isNonRestaurantDepartment(value) {
  const key = revenueNameKey(value);
  return !key
    || key === "не определен в списке сотрудников"
    || key === "подразделение не определено"
    || key === "основной зал"
    || key === "технический персонал"
    || (key.includes("фабрика") && key !== "фабрика кухни")
    || key.includes("сотрудники сторонних организаций")
    || key.includes("сдача отчетности");
}

function classifyRole(roleText) {
  const role = normalize(roleText);
  if (/ремонтно[ -]?техническ/.test(role)) return null;
  if (/мойщ|мойк|гардеробщ/.test(role)) return "Мойщики и гардеробщики";
  if (/повар|шеф/.test(role)) return "Кухня";
  if (/барменедж|барбэк|барбек|бармен|сомелье/.test(role)) return "Бар";
  if (/официант|менеджер зала|администратор|кассир|оператор|раннер|ранер|аниматор|хостес/.test(role) || /^менеджер(?:\s|[.(]|$)/.test(role)) return "Зал";
  if (/логист|курьер|водител/.test(role)) return "Доставка";
  return null;
}

function splitRevenueWarehouseName(name) {
  const original = String(name || "").trim();
  const key = revenueNameKey(original);
  let restaurant = original;

  if ((key.includes("бп") || key.includes("б покровская") || key.includes("большая покровская")) && key.includes("59")) {
    restaurant = "Б. Покровская, 59 Самурай";
  } else if ((key.includes("бп") || key.includes("б покровская") || key.includes("большая покровская")) && key.includes("63")) {
    restaurant = "Б. Покровская, 63 Самурай";
  } else if (key.includes("вп 14")) {
    restaurant = "Верхне-Печерская, 14Б Самурай";
  } else if (key.includes("каспарус") || (key.includes("циолковского") && key.includes("19"))) {
    restaurant = "Циолковского, 19А Самурай";
  } else if (key.includes("геологов")) {
    restaurant = "Геологов 7А Самурай";
  } else if ((key.includes("ленина") && key.includes("64")) || key.includes("ударник")) {
    restaurant = "Ленина, 64 Ударник";
  } else if (key.includes("ошар") || key.includes("ресторан xix")) {
    restaurant = "Ошарская, 8А 19";
  } else if (key.includes("винедо") || key.includes("vinedo")) {
    restaurant = "Октябрьская, 1 Винедо";
  } else if (key.includes("белинского") && key.includes("61") && key.includes("достав")) {
    restaurant = "Белинского, 61 доставка Самурай";
  } else if ((key.includes("белинского") && key.includes("61") && hasRibsMarker(original)) || /^RIBS\b/i.test(original) || hasRibsMarker(original)) {
    restaurant = "Белинского, 61 Рибс";
  } else if (key.includes("белинского") && key.includes("61")) {
    restaurant = "Белинского, 61 Самурай";
  } else if ((key.includes("гагарина") && key.includes("35")) || key.includes("парк швейцария")) {
    restaurant = "Парк Швейцария Самурай";
  } else if (key.includes("моторн") && (key.includes("пер") || key.includes("2к1") || key.includes("2 1"))) {
    restaurant = "Моторный, 2/1 доставка Самурай";
  } else if (key.includes("коминтерн") && key.includes("166")) {
    restaurant = "Коминтерна 166 CALL CENTRE";
  } else if (key.includes("коминтерн") && key.includes("115")) {
    restaurant = "Коминтерна, 115 Самурай";
  } else if (key.includes("волжская") && key.includes("13")) {
    restaurant = "Волжская, 13 Самурай";
  } else if (key.includes("веденяпина") && key.includes("1а")) {
    restaurant = "Веденяпина, 1А Самурай";
  } else if (key.includes("октября") && key.includes("2")) {
    restaurant = "Октября, 2 Самурай";
  } else if (key.includes("ленина") && key.includes("36")) {
    restaurant = "Ленина, 36 Самурай";
  } else if (key.includes("детский центр жюль верн")) {
    restaurant = "Ленина, 64 Ударник";
  } else if (/^Самурай,\s*/i.test(original)) {
    restaurant = original.replace(/\s*\([^)]*\)\s*$/g, "").replace(/^Самурай,\s*/i, "").trim();
    restaurant = restaurant + " Самурай";
  } else {
    restaurant = original.replace(/\s*\([^)]*\)\s*$/g, "").trim();
  }

  return { restaurant: canonicalRestaurantName(restaurant || original), warehouse: original };
}

function revenueNameKey(value) {
  return String(value || "")
    .toLowerCase()
    .replaceAll("ё", "е")
    .replace(/\u00a0/g, " ")
    .replace(/[.,;:()\-_/]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function restaurantMatchKey(value) {
  let key = revenueNameKey(value);
  key = key
    .replace(/\bсамурай\b/g, "")
    .replace(/\bcall\b|\bcentre\b|\bcenter\b/g, "")
    .replace(/\bд\b/g, "")
    .replace(/\s+/g, " ")
    .trim();
  if (key.includes("коминтерна") && key.includes("166")) key = key.replace(/\bдоставка\b/g, "").trim();
  return key;
}

function isBlockedRevenueName(value) {
  const key = revenueNameKey(value);
  return DEFAULT_REVENUE_EXCLUSIONS.some((rule) => rule && key.includes(rule));
}

function getRevenueWarehouseKind(name) {
  const key = revenueNameKey(name);
  if (key.includes("кухня")) return "kitchen";
  if (key.includes("бар")) return "bar";
  return "single";
}

const DEFAULT_REVENUE_EXCLUSIONS = [
  "Онлайн оплата, СБП",
  "Основной склад",
  "БУРГЕР БИК ООО Чайка",
  "Бургер Бик",
  "Фабрика разделка",
  "Шале №15",
  "Совнаркомовская 13",
  "НТО ООО Приспех пр-кт Гагарина, д. 35",
  "Юность ул. Зеленский Съезд, д. 8/10",
  "ИП Амельченко Евгений Андреевич",
  "Фудтрак Амельченко пл. Маркина, д. 12А",
  "Фабрика кондитерка",
  "ул. Большая Покровская, д. 13",
  "Швейцария БИК \"ПРИСПЕХ\"",
  "Фабрика пекарня",
  "Рождественская",
  "ВЕНУСТО"
].map(revenueNameKey);

function calcWorkedSeconds(events) {
  const sorted = [...events].sort((a, b) => a.absSec - b.absSec);
  let total = 0;
  let inWork = false;
  let startSec = 0;

  sorted.forEach((e) => {
    if (e.direction === "Вход") {
      // Repeated entry without an exit must not erase the beginning of the shift.
      if (inWork) return;
      inWork = true;
      startSec = e.absSec;
      return;
    }
    if (e.direction === "Выход" && inWork && e.absSec >= startSec) {
      total += e.absSec - startSec;
      inWork = false;
    }
  });

  if (total === 0 && sorted.length >= 2) {
    const fallback = sorted[sorted.length - 1].absSec - sorted[0].absSec;
    if (fallback > 0) total = fallback;
  }

  return total;
}

function workedSecondsToShift(workedSeconds) {
  if (workedSeconds <= 0) return 0;
  return workedSeconds > 8 * 3600 ? 1 : 0.5;
}


export const roleKeys = ["kitchen","hall","delivery","bar","operators","support"];
const groups = {"Кухня":"kitchen","Зал":"hall","Доставка":"delivery","Бар":"bar","Мойщики и гардеробщики":"support"};

export function staffRoleKey(position, restaurant) {
  const role = groups[classifyRole(position)];
  return restaurant === 'Коминтерна 166 CALL CENTRE' && role === 'hall' ? 'operators' : role;
}

export function summarizeAttendance(days, revenues, deliveryOrders = [], network = [], completeDates = []) {
  const result = new Map();
  const get = (dateIso,restaurant) => {
    const key = dateIso+"|"+restaurant;
    if (!result.has(key)) result.set(key,{dateIso,restaurant,kitchen:0,hall:0,delivery:0,bar:0,operators:0,support:0,total:0,revenue:null,kitchenRevenue:null,barRevenue:null,unifiedRevenue:null,kitchenRevenueSource:"kitchen",hasConflict:false,unclassified:[],deliveryRevenue:null,deliveryOrders:null,hallRevenue:null,operatorsRevenue:null,operatorsOrders:null,details:{kitchen:[],hall:[],delivery:[],bar:[],operators:[],support:[]}});
    return result.get(key);
  };
  for (const day of days) {
    const people = new Map();
    for (const event of day.rows || []) {
      const key = String(event.personId || normalizeFio(event.person));
      if (!key) continue;
      if (!people.has(key)) people.set(key,[]);
      people.get(key).push(event);
    }
    for (const events of people.values()) {
      events.sort((a,b)=>a.dateTime.localeCompare(b.dateTime));
      const exits = events.filter(e=>Number(e.actionType)===0);
      const place = e=>canonicalRestaurantName([e.department,e.address,e.accessPoint].filter(Boolean).join(" "));
      const locations = new Set(events.map(place));
      const exit = exits.at(-1);
      const location = exit ? place(exit) : locations.size===1 ? [...locations][0] : "";
      const restaurant = location && !isNonRestaurantDepartment(location) ? location : "Подразделение не определено";
      const event = {...(exit || events.at(-1))};
      event.group=staffRoleKey(event.position,restaurant);
      const worked = calcWorkedSeconds(events.map(e=>({direction:Number(e.actionType)===1?"Вход":"Выход",absSec:Date.parse(e.dateTime.replace(" ","T")+"+03:00")/1000})));
      const shift = events.length===1 ? 1 : workedSecondsToShift(worked);
      const row = get(day.work_date,restaurant);
      // Owner-confirmed service staff: preserve marks outside restaurant productivity.
      if(["кислицын сергей александрович","старков александр сергеевич","богаткин сергей вячеславович"].includes(normalizeFio(event.person))){
        row.unclassified.push({person:event.person,position:event.position||"Должность не указана",shift,hasConflict:true,excludedFromDelivery:true,excludedFromCalculations:true,reviewReason:"Служебный персонал — вне расчётов смен и выработки ресторанов",marks:events.map(e=>({dateTime:e.dateTime,actionType:e.actionType,location:place(e)}))});
        row.hasConflict=true;
        continue;
      }
      if (!event.group) {
        row.unclassified.push({person:event.person,position:event.position||"Должность не указана",shift,hasConflict:true,reviewReason:"должность не отнесена ни к одной категории",marks:events.map(e=>({dateTime:e.dateTime,actionType:e.actionType}))});
        row.hasConflict=true;
        continue;
      }
      const hasEntry=events.some(e=>Number(e.actionType)===1);
      const reviewReason = [!hasEntry?"нет отметки входа":"",!exit?"нет отметки выхода":"",restaurant==="Подразделение не определено"?"точка не определена":""].filter(Boolean).join("; ");
      if (!shift && !reviewReason) continue;
      row[event.group]+=shift; row.total+=shift;
      row.hasConflict ||= !!reviewReason;
      row.details[event.group].push({person:event.person,position:event.position||"Должность не указана",shift,hasConflict:!!reviewReason,reviewReason});
    }
  }
  for (const sale of revenues) {
    if (isBlockedRevenueName(sale.restaurant)) continue;
    const restaurant = splitRevenueWarehouseName(sale.restaurant).restaurant;
    const row = get(sale.sale_date,restaurant);
    const value = Number(sale.revenue);
    if (!Number.isFinite(value)) continue;
    row.revenue = (row.revenue ?? 0)+value;
    const kind = getRevenueWarehouseKind(sale.restaurant);
    if (kind==="kitchen") row.kitchenRevenue=(row.kitchenRevenue??0)+value;
    if (kind==="bar") row.barRevenue=(row.barRevenue??0)+value;
    if (kind==="single") row.unifiedRevenue=(row.unifiedRevenue??0)+value;
  }
  for (const metric of deliveryOrders) {
    const row=get(metric.dateIso,splitRevenueWarehouseName(metric.restaurant).restaurant);
    const first=row.deliveryOrders===null;
    row.deliveryOrders=(row.deliveryOrders??0)+metric.orders;
    row.deliveryRevenue=first?metric.revenue:row.deliveryRevenue===null||metric.revenue===null?null:row.deliveryRevenue+metric.revenue;
  }
  for(const row of result.values()){
    if(completeDates.includes(row.dateIso)&&row.deliveryOrders===null){row.deliveryOrders=0;row.deliveryRevenue=0;}
    if(row.restaurant!=="Коминтерна 166 CALL CENTRE"){
      row.hallRevenue=Number.isFinite(row.revenue)&&Number.isFinite(row.deliveryRevenue)&&row.revenue>=row.deliveryRevenue?Math.round((row.revenue-row.deliveryRevenue)*100)/100:null;
    }else{
      const total=network.find(day=>day.dateIso===row.dateIso);
      row.operatorsRevenue=total?.revenue??null;row.operatorsOrders=total?.orders??null;
    }
  }
  const unifiedKitchen=new Set(["Кварц, Гагарина, 224А","Моторный, 2/1 доставка Самурай","Коминтерна 166 CALL CENTRE"]);
  for(const row of result.values()) if(unifiedKitchen.has(row.restaurant)&&row.kitchenRevenue===null&&Number.isFinite(row.unifiedRevenue)){
    row.kitchenRevenue=row.unifiedRevenue;row.kitchenRevenueSource="unified";
  }
  return [...result.values()];
}
export function restrictRows(rows, grants, admin) {
  grants=grants.map(g=>({...g,restaurant:canonicalRestaurantName(g.restaurant)}));
  return rows.filter(row=>admin || grants.some(g=>g.restaurant===row.restaurant)).map(row=>{
    const callCentre=row.restaurant==="Коминтерна 166 CALL CENTRE";
    const allowedRoles=(admin?roleKeys:grants.filter(g=>g.restaurant===row.restaurant).flatMap(g=>g.roles).map(role=>callCentre&&role==="hall"?"operators":role)).filter(role=>callCentre?role!=="hall":role!=="operators");
    const copy={dateIso:row.dateIso,restaurant:row.restaurant,allowedRoles,details:{},total:0,hasConflict:false};
    for(const key of roleKeys) if(allowedRoles.includes(key)) {
      copy[key]=row[key]??0; copy.total+=copy[key]; copy.details[key]=row.details[key]??[];
      copy.hasConflict ||= copy.details[key].some(p=>p.hasConflict);
    }
    if(allowedRoles.includes("kitchen")) {copy.kitchenRevenue=row.kitchenRevenue;copy.kitchenRevenueSource=row.kitchenRevenueSource;}
    if(allowedRoles.includes("bar")) copy.barRevenue=row.barRevenue;
    if(allowedRoles.includes("hall")){copy.revenue=row.revenue;copy.hallRevenue=row.hallRevenue;}
    if(allowedRoles.includes("operators")){copy.operatorsRevenue=row.operatorsRevenue;copy.operatorsOrders=row.operatorsOrders;}
    if(allowedRoles.includes("delivery")){copy.deliveryRevenue=row.deliveryRevenue;copy.deliveryOrders=row.deliveryOrders;}
    if(admin){copy.revenue=row.revenue;copy.unclassified=row.unclassified||[];copy.hasConflict ||= copy.unclassified.length>0;}
    return copy;
  });
}

