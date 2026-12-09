const professionLabels = {
    blacksmithing: ['Кузнечное дело', 'Blacksmithing'],
    alchemy: ['Алхимия', 'Alchemy'],
    engineering: ['Инженерное дело', 'Engineering'],
    enchanting: ['Наложение чар', 'Enchanting'],
    tailoring: ['Портняжное дело', 'Tailoring'],
    leatherworking: ['Кожевничество', 'Leatherworking'],
    cooking: ['Кулинария', 'Cooking'],
    firstaid: ['Первая помощь', 'First Aid'],
    mining: ['Горное дело', 'Mining'],
    fishing: ['Рыбная ловля', 'Fishing'],
    skinning: ['Снятие шкур', 'Skinning'],
    herbalism: ['Травничество', 'Herbalism']
};

function populateProfessions() {
    const select = document.getElementById('professionSelect');
    const previous = select.value;
    select.replaceChildren();
    for (const [id, names] of Object.entries(professionLabels)) {
        select.add(new Option(names[currentLang === 'ru' ? 0 : 1], id));
    }
    select.value = previous || 'blacksmithing';
}

function skillChance(recipe, skill) {
    if (skill < recipe.required_skill || skill >= recipe.gray_at) return 0;
    if (skill <= recipe.orange_end) return 1;
    return (recipe.gray_at - skill) / (recipe.gray_at - recipe.orange_end);
}

// Mooncloth and the three alchemy transmutes present in this recipe database.
const cooldownSpells = new Set([18560, 11479, 11480, 17187]);

function planRoute(recipes, prices, start, target) {
    const candidates = recipes.filter(r => !cooldownSpells.has(r.spell_id) && !r.cooldown).map(recipe => {
        let cost = 0;
        for (const [id, count] of Object.entries(recipe.materials)) {
            if (!(prices[id] > 0)) return {recipe, cost: null};
            cost += prices[id] * count;
        }
        return {recipe, cost};
    });
    const steps = [];
    let incompletePrices = false;
    let skill = start;

    for (; skill < target; skill++) {
        let best;
        let lowest = Infinity;
        let attempts;
        let unitCost;
        for (const {recipe, cost} of candidates) {
            const chance = skillChance(recipe, skill);
            if (!chance) continue;
            if (cost === null) {
                incompletePrices = true;
                continue;
            }
            if (cost / chance < lowest) {
                lowest = cost / chance;
                attempts = 1 / chance;
                unitCost = cost;
                best = recipe;
            }
        }
        if (!best) break;
        let step = steps[steps.length - 1];
        if (!step || step.recipe !== best || skill % 75 === 0) {
            step = {recipe: best, start: skill, end: skill, expected: 0, crafts: 0, cost: 0};
            steps.push(step);
        }
        step.end++;
        step.expected += attempts;
        step.crafts = Math.ceil(step.expected - Math.min(1e-10, Number.EPSILON * step.expected * 8));
        step.cost = step.crafts * unitCost;
    }
    return {steps, skill, total: steps.reduce((sum, step) => sum + step.cost, 0), incompletePrices};
}

function professionMoney(value) {
    if (value < 0) return "−" + professionMoney(-value);
    const copper = Math.round(value);
    const gold = Math.floor(copper / 10000);
    const silver = Math.floor(copper / 100) % 100;
    const units = currentLang === 'ru' ? ['з', 'с', 'м'] : ['g', 's', 'c'];
    return [gold, silver, copper % 100]
        .map((amount, index) => amount ? amount + ' ' + units[index] : '')
        .filter(Boolean).join(' ') || '0';
}

const saleModes = new Map();
let previousRange = '';
const overrideKey = 'forever.eu.pve.horde.materialPrices';
let overrides = {};
try { overrides = JSON.parse(localStorage.getItem(overrideKey)) || {}; } catch {}

function materialPrices(recipes, start, target, ru) {
    const prices = {...window.AUCTION_DATA};
    const panel = document.getElementById('missingMaterials');
    panel.replaceChildren();
    const relevant = recipes.filter(r => r.required_skill < target && r.gray_at > start &&
        !cooldownSpells.has(r.spell_id) && !r.cooldown);
    const names = new Map();
    const key = ru ? 'name_ru' : 'name_eng';
    for (const recipe of relevant) {
        for (const id of Object.keys(recipe.materials)) names.set(id, professionItems[id]?.[key] || id);
        if (saleItems[recipe.id]?.bound === false) names.set(String(recipe.id), recipe[key]);
    }
    const missing = [...names.keys()].filter(id => !(prices[id] > 0));
    if (!missing.length) return prices;
    const details = document.createElement('details');
    const title = document.createElement('summary');
    title.textContent = (ru ? 'Нет цены аукциона · введите свою цену за 1 шт. в меди' : 'Missing auction prices · enter copper per unit') + ' (' + missing.length + ')';
    details.append(title);
    for (const id of missing) {
        const label = document.createElement('label');
        label.style.display = 'block';
        label.textContent = names.get(id);
        const input = document.createElement('input');
        input.type = 'number';
        input.min = 1;
        input.step = 1;
        if (Number.isSafeInteger(overrides[id]) && overrides[id] > 0) {
            input.value = overrides[id];
            prices[id] = overrides[id];
        }
        input.onchange = () => {
            if (!input.reportValidity()) return;
            if (input.value) overrides[id] = input.valueAsNumber;
            else delete overrides[id];
            try { localStorage.setItem(overrideKey, JSON.stringify(overrides)); } catch {}
            renderProfessions();
            const updated = panel.querySelector('details');
            if (updated) updated.open = true;
        };
        label.append(' ', input);
        details.append(label);
    }
    panel.append(details);
    return prices;
}

function applySales(steps, prices) {
    for (const step of steps) {
        const id = step.recipe.id;
        const info = saleItems[id];
        const quantity = step.crafts * step.recipe.output_quantity;
        step.key = [step.start,step.end,step.recipe.spell_id].join('/');
        step.income = {
            vendor: (info?.vendor || 0) * quantity,
            auction: info?.bound === false && prices[id] > 0
                ? Math.floor(prices[id] * quantity * 95 / 100) : 0
        };
        const mode = saleModes.get(step.key);
        if (!step.income[mode]) saleModes.delete(step.key);
        step.net = step.cost - (step.income[mode] || 0);
    }
}

function renderProfessions() {
    const ru = currentLang === 'ru';
    const select = document.getElementById('professionSelect');
    const start = document.getElementById('currentSkill').valueAsNumber;
    const target = document.getElementById('targetSkill').valueAsNumber;
    const status = document.getElementById('routeStatus');
    const body = document.getElementById('profBody');
    body.replaceChildren();
    const range = [select.value,start,target].join('/');
    if (previousRange !== range) saleModes.clear();
    previousRange = range;
    document.getElementById('missingMaterials').replaceChildren();
    const labels = ru ? {vendor:'Продажа вендору',auction:'Продажа на аукционе'} : {vendor:'Sell to vendor',auction:'Sell at auction'};
    for (const [mode, label] of Object.entries(labels)) {
        document.getElementById('label-' + mode).textContent = label;
        const master = document.getElementById('all-' + mode);
        master.checked = master.indeterminate = false;
        master.disabled = true;
    }
    const summary = document.getElementById('milestones');
    summary.hidden = true;
    summary.tBodies[0].replaceChildren();
    const headers = ru ? ['Этап', 'Расход на этап', 'Всего от старта'] : ['Stage', 'Stage budget', 'Total from start'];
    [...summary.tHead.rows[0].cells].forEach((cell, i) => cell.textContent = headers[i]);
    document.getElementById('th-shopping').textContent = ru ? 'Итого ресурсов' : 'Total materials';
    document.getElementById('routeNote').textContent = ru
        ? 'Орда · EU PvE. Закуп рассчитан по минимальной цене за единицу. Среднее число крафтов округлено вверх на каждом шаге. Фактический расход зависит от удачи. Луноткань и трансмутации исключены. Галочки вычитают выручку из расходов. Для аукциона предполагается продажа всех изделий по минимальной цене с комиссией 5%, без потерь залога.'
        : 'Horde · EU PvE. Budget uses minimum unit prices and rounds expected crafts up per step. Actual usage varies. Mooncloth and transmutes are excluded. Checked sales reduce the budget. Auction assumes all units sell at minimum buyout, less 5%, without lost deposits.';
    if (![start,target].every(Number.isInteger) || start < 1 || target > 300 || start >= target) {
        status.textContent = ru ? 'Введите уровни от 1 до 300. Целевой уровень должен быть выше текущего.' : 'Enter levels from 1 to 300. Target must exceed current skill.';
        return;
    }
    const recipes = allRecipes.filter(r => r.profession === select.value);
    const prices = materialPrices(recipes, start, target, ru);
    const route = planRoute(recipes, prices, start, target);
    applySales(route.steps, prices);
    for (const mode of Object.keys(labels)) {
        const eligible = route.steps.filter(step => step.income[mode] > 0);
        const selected = eligible.filter(step => saleModes.get(step.key) === mode).length;
        const master = document.getElementById('all-' + mode);
        master.disabled = !eligible.length;
        master.checked = selected > 0 && selected === eligible.length;
        master.indeterminate = selected > 0 && selected < eligible.length;
        master.onchange = () => {
            for (const step of eligible) {
                if (master.checked) saleModes.set(step.key,mode);
                else if (saleModes.get(step.key) === mode) saleModes.delete(step.key);
            }
            renderProfessions();
        };
    }
    status.textContent = route.skill === target ? (ru ? 'Маршрут рассчитан.' : 'Route complete.')
        : (ru ? 'Расчёт остановлен на уровне ' : 'Route stops at skill ') + route.skill + (ru ? '. Нет доступного рецепта с полным набором цен.' : '. No eligible recipe with complete prices.');
    if (route.incompletePrices) status.textContent += ru ? ' Рецепты без цены хотя бы одного реагента исключены.' : ' Recipes with missing reagent prices were excluded.';
    let cumulative = 0;
    let stageStart = start;
    const milestones = [75, 150, 225, 300].filter(level => level > start && level < target);
    milestones.push(target);
    for (const end of milestones) {
        const row = summary.tBodies[0].insertRow();
        row.insertCell().textContent = stageStart + ' → ' + end;
        const stageCost = route.steps.filter(step => step.start >= stageStart && step.end <= end)
            .reduce((sum, step) => sum + step.net, 0);
        cumulative += stageCost;
        const partial = route.skill < end;
        const suffix = partial ? (ru ? ' (до ' : ' (to ') + route.skill + ')' : '';
        row.insertCell().textContent = stageStart < route.skill ? professionMoney(stageCost) + suffix : '—';
        row.insertCell().textContent = stageStart < route.skill ? professionMoney(cumulative) + suffix : '—';
        stageStart = end;
    }
    summary.hidden = false;
    const nameKey = ru ? 'name_ru' : 'name_eng';
    for (const step of route.steps) {
        const row = body.insertRow();
        row.insertCell().textContent = step.start + ' → ' + step.end;
        const recipeCell = row.insertCell();
        recipeCell.textContent = step.recipe[nameKey];
        const detail = document.createElement('small');
        const source = step.recipe.source === 'Teacher'
            ? (ru ? 'Учитель' : 'Trainer') : (ru ? 'Рецепт' : 'Pattern');
        const percent = skill => (skillChance(step.recipe, skill) * 100)
            .toLocaleString(ru ? 'ru' : 'en', {maximumFractionDigits: 1}) + '%';
        const first = percent(step.start);
        const last = percent(step.end - 1);
        detail.textContent = source + ' · ' + (ru ? 'Шанс ' : 'Chance ') +
            (first === last ? first : first + ' → ' + last);
        recipeCell.append(detail);
        const materials = row.insertCell();
        for (const [id, count] of Object.entries(step.recipe.materials)) {
            const line = document.createElement('div');
            line.textContent = professionItems[id][nameKey] + ' × ' + count;
            materials.append(line);
        }
        row.insertCell().textContent = step.crafts;
        const shopping = row.insertCell();
        for (const [id, count] of Object.entries(step.recipe.materials)) {
            const line = document.createElement('div');
            line.textContent = (count * step.crafts) + ' × ' + professionItems[id][nameKey];
            shopping.append(line);
        }
        for (const [mode, label] of Object.entries(labels)) {
            const cell = row.insertCell();
            const box = document.createElement('input');
            box.type = 'checkbox';
            box.setAttribute('aria-label', label + ' · ' + step.recipe[nameKey]);
            box.checked = saleModes.get(step.key) === mode;
            box.disabled = !(step.income[mode] > 0);
            box.onchange = () => {
                if (box.checked) saleModes.set(step.key,mode);
                else saleModes.delete(step.key);
                renderProfessions();
            };
            cell.append(box, box.disabled ? ' —' : ' ' + professionMoney(step.income[mode]));
            if (box.disabled) cell.title = ru ? 'Нет доступной продажи или подтверждённой цены' : 'Sale unavailable or price unknown';
        }
        row.insertCell().textContent = professionMoney(step.net);
    }
    if (route.steps.length) {
        const row = body.insertRow();
        row.className = 'total-cost-row';
        const label = row.insertCell();
        label.colSpan = 7;
        label.textContent = (ru ? 'Итого за ' : 'Total for ') + start + ' → ' + route.skill;
        row.insertCell().textContent = professionMoney(cumulative);
    }
}

for (const id of ['professionSelect','currentSkill','targetSkill']) {
    document.getElementById(id).addEventListener('change', renderProfessions);
}
