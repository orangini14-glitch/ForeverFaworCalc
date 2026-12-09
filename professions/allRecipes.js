/**
 * WoW Forever — база рецептов allRecipes.
 * Собрано 2026-11-23: все 635 строк приложенного Excel, в исходном порядке.
 * Источники: wow_forever_recipes(1)(1).xlsx; Mastercraft 1.8.6
 * (RecipeData.lua, CampData.lua, ItemData.lua); Wowhead Forever для уточнения
 * отдельных лагерных заклинаний: https://www.wowhead.com/forever/.
 *
 * Соглашения:
 * - id — ID результата крафта из Excel. Для 53 чар без предмета id = null;
 *   spell_id содержит ID заклинания и не подменяет ID предмета.
 * - spell_id — ID рецепта/заклинания; output_quantity — выход одного крафта
 *   по Mastercraft. materials — расход реагентов на ОДИН крафт, не на предмет.
 * - Пороги и навык изучения сохранены из Excel. orange_end — начало жёлтого,
 *   yellow_end — начало зелёного, green_end и gray_at — начало серого.
 * - source всегда Teacher или Recipe. Если в Excel указаны оба способа,
 *   source = Teacher, source_methods = ["Teacher", "Recipe"].
 * - В массивах локаций только названия зон, без NPC и меток фракции.
 *   Пары *_eng / *_ru соответствуют друг другу по индексу; дубли удалены.
 *   Локации без метки фракции в Excel включены в оба массива; это сохраняет
 *   сведения источника и само по себе не подтверждает доступность для фракции.
 * - Отметка † в комментарии сохраняет оговорку Excel: продажа у некоторых
 *   перечисленных NPC в текущей версии отдельно не подтверждена.
 * - Состав списка и способы получения соответствуют Excel; это не полный
 *   список всех рецептов из Mastercraft и не новая проверка всего ассортимента NPC.
 */

const allRecipes = [
    // alchemy
    // Строка Excel 5; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Minor Arcane Elixir",
        name_ru: "Малый чародейский эликсир",
        id: 247754,
        spell_id: 1245246,
        required_skill: 1,
        orange_end: 10,
        yellow_end: 12,
        green_end: 15,
        gray_at: 15,
        materials: {
            "2447": 1, // 1 × Мироцвет / Peacebloom
            "3371": 1, // 1 × Пустая колба / Empty Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Darnassus", "Loch Modan", "Zephras Isle", "Dustwallow Marsh", "Ironforge", "Teldrassil", "Stranglethorn Vale", "Feralas", "Stormwind", "Elwynn Forest", "Ashenvale"],
        source_location_alliance_ru: ["Дарнасс", "Лок Модан", "Остров Зефрис", "Пылевые топи", "Стальгорн", "Тельдрассил", "Тернистая долина", "Фералас", "Штормград", "Элвиннский лес", "Ясеневый лес"],
        source_location_horde_eng: ["Swamp of Sorrows", "Thunder Bluff", "Durotar", "Orgrimmar", "Zephras Isle", "Undercity", "Hillsbrad Foothills", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Болото Печали", "Громовой Утёс", "Дуротар", "Оргриммар", "Остров Зефрис", "Подгород", "Предгорья Хилсбрада", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 6; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Elixir of Minor Force",
        name_ru: "Малый эликсир мощи",
        id: 247755,
        spell_id: 1245250,
        required_skill: 1,
        orange_end: 10,
        yellow_end: 12,
        green_end: 15,
        gray_at: 15,
        materials: {
            "765": 1, // 1 × Сребролист / Silverleaf
            "3371": 1, // 1 × Пустая колба / Empty Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Darnassus", "Loch Modan", "Zephras Isle", "Dustwallow Marsh", "Ironforge", "Teldrassil", "Stranglethorn Vale", "Feralas", "Stormwind", "Elwynn Forest", "Ashenvale"],
        source_location_alliance_ru: ["Дарнасс", "Лок Модан", "Остров Зефрис", "Пылевые топи", "Стальгорн", "Тельдрассил", "Тернистая долина", "Фералас", "Штормград", "Элвиннский лес", "Ясеневый лес"],
        source_location_horde_eng: ["Swamp of Sorrows", "Thunder Bluff", "Durotar", "Orgrimmar", "Zephras Isle", "Undercity", "Hillsbrad Foothills", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Болото Печали", "Громовой Утёс", "Дуротар", "Оргриммар", "Остров Зефрис", "Подгород", "Предгорья Хилсбрада", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 7; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Elixir of Minor Defense",
        name_ru: "Слабый эликсир защиты",
        id: 5997,
        spell_id: 7183,
        required_skill: 1,
        orange_end: 55,
        yellow_end: 75,
        green_end: 95,
        gray_at: 95,
        materials: {
            "765": 1, // 1 × Сребролист / Silverleaf
            "2447": 1, // 1 × Мироцвет / Peacebloom
            "3371": 1, // 1 × Пустая колба / Empty Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Darnassus", "Loch Modan", "Zephras Isle", "Dustwallow Marsh", "Ironforge", "Teldrassil", "Stranglethorn Vale", "Feralas", "Stormwind", "Elwynn Forest", "Ashenvale"],
        source_location_alliance_ru: ["Дарнасс", "Лок Модан", "Остров Зефрис", "Пылевые топи", "Стальгорн", "Тельдрассил", "Тернистая долина", "Фералас", "Штормград", "Элвиннский лес", "Ясеневый лес"],
        source_location_horde_eng: ["Swamp of Sorrows", "Thunder Bluff", "Durotar", "Orgrimmar", "Zephras Isle", "Undercity", "Hillsbrad Foothills", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Болото Печали", "Громовой Утёс", "Дуротар", "Оргриммар", "Остров Зефрис", "Подгород", "Предгорья Хилсбрада", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 8; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Elixir of Minor Strength",
        name_ru: "Малый эликсир силы",
        id: 2454,
        spell_id: 2329,
        required_skill: 15,
        orange_end: 55,
        yellow_end: 75,
        green_end: 95,
        gray_at: 95,
        materials: {
            "2449": 1, // 1 × Землекорень / Earthroot
            "765": 1, // 1 × Сребролист / Silverleaf
            "3371": 1, // 1 × Пустая колба / Empty Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Loch Modan", "Felwood", "Zephras Isle", "Ironforge", "Teldrassil", "Stranglethorn Vale", "Stormwind", "Elwynn Forest", "Ashenvale"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Лок Модан", "Осквернённый лес", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Тернистая долина", "Штормград", "Элвиннский лес", "Ясеневый лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Orgrimmar", "Felwood", "Zephras Isle", "Undercity", "Hillsbrad Foothills", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Оргриммар", "Осквернённый лес", "Остров Зефрис", "Подгород", "Предгорья Хилсбрада", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 9; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Minor Troll's Blood Elixir",
        name_ru: "Малый эликсир тролльей крови",
        id: 3382,
        spell_id: 3170,
        required_skill: 15,
        orange_end: 60,
        yellow_end: 80,
        green_end: 100,
        gray_at: 100,
        materials: {
            "2447": 1, // 1 × Мироцвет / Peacebloom
            "2449": 2, // 2 × Землекорень / Earthroot
            "3371": 1, // 1 × Пустая колба / Empty Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Loch Modan", "Felwood", "Zephras Isle", "Ironforge", "Teldrassil", "Stranglethorn Vale", "Feralas", "Stormwind", "Elwynn Forest", "Ashenvale"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Лок Модан", "Осквернённый лес", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Тернистая долина", "Фералас", "Штормград", "Элвиннский лес", "Ясеневый лес"],
        source_location_horde_eng: ["Swamp of Sorrows", "Thunder Bluff", "Durotar", "Orgrimmar", "Felwood", "Zephras Isle", "Undercity", "Hillsbrad Foothills", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Болото Печали", "Громовой Утёс", "Дуротар", "Оргриммар", "Осквернённый лес", "Остров Зефрис", "Подгород", "Предгорья Хилсбрада", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 10; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Mana Well",
        name_ru: "Колодец маны",
        id: 279956,
        spell_id: 1230564,
        required_skill: 20,
        orange_end: 20,
        yellow_end: 22,
        green_end: 25,
        gray_at: 25,
        materials: {
            "2447": 1, // 1 × Мироцвет / Peacebloom
            "3371": 1, // 1 × Пустая колба / Empty Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Loch Modan", "Felwood", "Zephras Isle", "Ironforge", "Teldrassil", "Stranglethorn Vale", "Stormwind", "Elwynn Forest", "Ashenvale"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Лок Модан", "Осквернённый лес", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Тернистая долина", "Штормград", "Элвиннский лес", "Ясеневый лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Orgrimmar", "Felwood", "Zephras Isle", "Undercity", "Hillsbrad Foothills", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Оргриммар", "Осквернённый лес", "Остров Зефрис", "Подгород", "Предгорья Хилсбрада", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 11; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Minor Mana Potion",
        name_ru: "Слабое зелье маны",
        id: 2455,
        spell_id: 2331,
        required_skill: 25,
        orange_end: 65,
        yellow_end: 85,
        green_end: 105,
        gray_at: 105,
        materials: {
            "785": 1, // 1 × Магороза / Mageroyal
            "2447": 1, // 1 × Мироцвет / Peacebloom
            "3371": 1, // 1 × Пустая колба / Empty Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Loch Modan", "Felwood", "Zephras Isle", "Ironforge", "Teldrassil", "Stranglethorn Vale", "Feralas", "Stormwind", "Elwynn Forest", "Ashenvale"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Лок Модан", "Осквернённый лес", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Тернистая долина", "Фералас", "Штормград", "Элвиннский лес", "Ясеневый лес"],
        source_location_horde_eng: ["Swamp of Sorrows", "Thunder Bluff", "Durotar", "Orgrimmar", "Felwood", "Zephras Isle", "Undercity", "Hillsbrad Foothills", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Болото Печали", "Громовой Утёс", "Дуротар", "Оргриммар", "Осквернённый лес", "Остров Зефрис", "Подгород", "Предгорья Хилсбрада", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 12; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Cerulean Dye",
        name_ru: "Небесно-голубая краска",
        id: 249409,
        spell_id: 1249630,
        required_skill: 40,
        orange_end: 50,
        yellow_end: 70,
        green_end: 90,
        gray_at: 90,
        materials: {
            "249399": 2, // 2 × Кудрявый лишайник / Frilled Lichen
            "3371": 1, // 1 × Пустая колба / Empty Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Loch Modan", "Felwood", "Zephras Isle", "Ironforge", "Teldrassil", "Stranglethorn Vale", "Stormwind", "Elwynn Forest", "Ashenvale"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Лок Модан", "Осквернённый лес", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Тернистая долина", "Штормград", "Элвиннский лес", "Ясеневый лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Orgrimmar", "Felwood", "Zephras Isle", "Undercity", "Hillsbrad Foothills", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Оргриммар", "Осквернённый лес", "Остров Зефрис", "Подгород", "Предгорья Хилсбрада", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 13; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Sulfuric Acid",
        name_ru: "Серная кислота",
        id: 249410,
        spell_id: 1249633,
        required_skill: 40,
        orange_end: 50,
        yellow_end: 70,
        green_end: 90,
        gray_at: 90,
        materials: {
            "249391": 2, // 2 × Колчедан / Pyrite
            "3371": 1, // 1 × Пустая колба / Empty Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Loch Modan", "Felwood", "Zephras Isle", "Ironforge", "Teldrassil", "Stranglethorn Vale", "Stormwind", "Elwynn Forest", "Ashenvale"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Лок Модан", "Осквернённый лес", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Тернистая долина", "Штормград", "Элвиннский лес", "Ясеневый лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Orgrimmar", "Felwood", "Zephras Isle", "Undercity", "Hillsbrad Foothills", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Оргриммар", "Осквернённый лес", "Остров Зефрис", "Подгород", "Предгорья Хилсбрада", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 14; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Minor Rejuvenation Potion",
        name_ru: "Слабое зелье омоложения",
        id: 2456,
        spell_id: 2332,
        required_skill: 40,
        orange_end: 70,
        yellow_end: 90,
        green_end: 110,
        gray_at: 110,
        materials: {
            "785": 2, // 2 × Магороза / Mageroyal
            "2447": 1, // 1 × Мироцвет / Peacebloom
            "3371": 1, // 1 × Пустая колба / Empty Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Loch Modan", "Felwood", "Zephras Isle", "Ironforge", "Teldrassil", "Stranglethorn Vale", "Feralas", "Stormwind", "Elwynn Forest", "Ashenvale"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Лок Модан", "Осквернённый лес", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Тернистая долина", "Фералас", "Штормград", "Элвиннский лес", "Ясеневый лес"],
        source_location_horde_eng: ["Swamp of Sorrows", "Thunder Bluff", "Durotar", "Orgrimmar", "Felwood", "Zephras Isle", "Undercity", "Hillsbrad Foothills", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Болото Печали", "Громовой Утёс", "Дуротар", "Оргриммар", "Осквернённый лес", "Остров Зефрис", "Подгород", "Предгорья Хилсбрада", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 15; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Elixir of Minor Fortitude",
        name_ru: "Слабый эликсир стойкости",
        id: 2458,
        spell_id: 2334,
        required_skill: 50,
        orange_end: 80,
        yellow_end: 100,
        green_end: 120,
        gray_at: 120,
        materials: {
            "2449": 2, // 2 × Землекорень / Earthroot
            "2447": 1, // 1 × Мироцвет / Peacebloom
            "3371": 1, // 1 × Пустая колба / Empty Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Loch Modan", "Felwood", "Zephras Isle", "Ironforge", "Teldrassil", "Stranglethorn Vale", "Feralas", "Stormwind", "Elwynn Forest", "Ashenvale"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Лок Модан", "Осквернённый лес", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Тернистая долина", "Фералас", "Штормград", "Элвиннский лес", "Ясеневый лес"],
        source_location_horde_eng: ["Swamp of Sorrows", "Thunder Bluff", "Durotar", "Orgrimmar", "Felwood", "Zephras Isle", "Undercity", "Hillsbrad Foothills", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Болото Печали", "Громовой Утёс", "Дуротар", "Оргриммар", "Осквернённый лес", "Остров Зефрис", "Подгород", "Предгорья Хилсбрада", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 16; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "alchemy",
        name_eng: "Rage Potion",
        name_ru: "Зелье ярости",
        id: 5631,
        spell_id: 6617,
        required_skill: 60,
        orange_end: 90,
        yellow_end: 110,
        green_end: 130,
        gray_at: 130,
        materials: {
            "5635": 1, // 1 × Острый коготь / Sharp Claw
            "2450": 1, // 1 × Остротерн / Briarthorn
            "3371": 1, // 1 × Пустая колба / Empty Vial
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Westfall", "Loch Modan", "The Barrens"],
        source_location_alliance_ru: ["Западный Край", "Лок Модан", "Степи"],
        source_location_horde_eng: ["Westfall", "Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Западный Край", "Оргриммар", "Степи"],
    },
    // Строка Excel 17; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Blackmouth Oil",
        name_ru: "Масло черноротика",
        id: 6370,
        spell_id: 7836,
        required_skill: 80,
        orange_end: 80,
        yellow_end: 90,
        green_end: 100,
        gray_at: 100,
        materials: {
            "6358": 2, // 2 × Масляный черноротик / Oily Blackmouth
            "3371": 1, // 1 × Пустая колба / Empty Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Felwood", "Ironforge", "Stranglethorn Vale", "Feralas", "Stormwind", "Ashenvale"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Осквернённый лес", "Стальгорн", "Тернистая долина", "Фералас", "Штормград", "Ясеневый лес"],
        source_location_horde_eng: ["Swamp of Sorrows", "Thunder Bluff", "Orgrimmar", "Felwood", "Undercity", "Hillsbrad Foothills", "Stranglethorn Vale"],
        source_location_horde_ru: ["Болото Печали", "Громовой Утёс", "Оргриммар", "Осквернённый лес", "Подгород", "Предгорья Хилсбрада", "Тернистая долина"],
    },
    // Строка Excel 18; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Draught of Water Breathing",
        name_ru: "Настой водного дыхания",
        id: 5996,
        spell_id: 7179,
        required_skill: 90,
        orange_end: 120,
        yellow_end: 140,
        green_end: 160,
        gray_at: 160,
        materials: {
            "3820": 1, // 1 × Удавник / Stranglekelp
            "6370": 2, // 2 × Масло черноротика / Blackmouth Oil
            "3371": 1, // 1 × Пустая колба / Empty Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Felwood", "Ironforge", "Stranglethorn Vale", "Feralas", "Stormwind", "Ashenvale"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Осквернённый лес", "Стальгорн", "Тернистая долина", "Фералас", "Штормград", "Ясеневый лес"],
        source_location_horde_eng: ["Swamp of Sorrows", "Thunder Bluff", "Orgrimmar", "Felwood", "Undercity", "Hillsbrad Foothills", "Stranglethorn Vale"],
        source_location_horde_ru: ["Болото Печали", "Громовой Утёс", "Оргриммар", "Осквернённый лес", "Подгород", "Предгорья Хилсбрада", "Тернистая долина"],
    },
    // Строка Excel 19; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Elixir of Wisdom",
        name_ru: "Эликсир мудрости",
        id: 3383,
        spell_id: 3171,
        required_skill: 90,
        orange_end: 120,
        yellow_end: 140,
        green_end: 160,
        gray_at: 160,
        materials: {
            "785": 1, // 1 × Магороза / Mageroyal
            "2450": 2, // 2 × Остротерн / Briarthorn
            "3371": 1, // 1 × Пустая колба / Empty Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Felwood", "Ironforge", "Stranglethorn Vale", "Feralas", "Stormwind", "Ashenvale"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Осквернённый лес", "Стальгорн", "Тернистая долина", "Фералас", "Штормград", "Ясеневый лес"],
        source_location_horde_eng: ["Swamp of Sorrows", "Thunder Bluff", "Orgrimmar", "Felwood", "Undercity", "Hillsbrad Foothills", "Stranglethorn Vale"],
        source_location_horde_ru: ["Болото Печали", "Громовой Утёс", "Оргриммар", "Осквернённый лес", "Подгород", "Предгорья Хилсбрада", "Тернистая долина"],
    },
    // Строка Excel 20; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Swim Speed Potion",
        name_ru: "Зелье быстрого плавания",
        id: 6372,
        spell_id: 7841,
        required_skill: 100,
        orange_end: 130,
        yellow_end: 150,
        green_end: 170,
        gray_at: 170,
        materials: {
            "2452": 1, // 1 × Скорополох / Swiftthistle
            "6370": 1, // 1 × Масло черноротика / Blackmouth Oil
            "3371": 1, // 1 × Пустая колба / Empty Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Felwood", "Ironforge", "Stranglethorn Vale", "Feralas", "Stormwind", "Ashenvale"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Осквернённый лес", "Стальгорн", "Тернистая долина", "Фералас", "Штормград", "Ясеневый лес"],
        source_location_horde_eng: ["Swamp of Sorrows", "Thunder Bluff", "Orgrimmar", "Felwood", "Undercity", "Hillsbrad Foothills", "Stranglethorn Vale"],
        source_location_horde_ru: ["Болото Печали", "Громовой Утёс", "Оргриммар", "Осквернённый лес", "Подгород", "Предгорья Хилсбрада", "Тернистая долина"],
    },
    // Строка Excel 21; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "alchemy",
        name_eng: "Holy Protection Potion",
        name_ru: "Зелье священной защиты",
        id: 6051,
        spell_id: 7255,
        required_skill: 100,
        orange_end: 130,
        yellow_end: 150,
        green_end: 170,
        gray_at: 170,
        materials: {
            "2453": 1, // 1 × Синячник / Bruiseweed
            "2452": 1, // 1 × Скорополох / Swiftthistle
            "3371": 1, // 1 × Пустая колба / Empty Vial
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Loch Modan", "Duskwood"],
        source_location_alliance_ru: ["Лок Модан", "Сумеречный лес"],
        source_location_horde_eng: ["The Barrens", "Duskwood"],
        source_location_horde_ru: ["Степи", "Сумеречный лес"],
    },
    // Строка Excel 22; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Magenta Dye",
        name_ru: "Малиновая краска",
        id: 249430,
        spell_id: 1249631,
        required_skill: 120,
        orange_end: 130,
        yellow_end: 142,
        green_end: 155,
        gray_at: 155,
        materials: {
            "249424": 2, // 2 × Розовая шляпка / Rosecap
            "3372": 1, // 1 × Освинцованная колба / Leaded Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Felwood", "Ironforge", "Stranglethorn Vale", "Stormwind", "Ashenvale"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Осквернённый лес", "Стальгорн", "Тернистая долина", "Штормград", "Ясеневый лес"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Felwood", "Undercity", "Hillsbrad Foothills", "Stranglethorn Vale"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Осквернённый лес", "Подгород", "Предгорья Хилсбрада", "Тернистая долина"],
    },
    // Строка Excel 23; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Lesser Mana Potion",
        name_ru: "Малое зелье маны",
        id: 3385,
        spell_id: 3173,
        required_skill: 120,
        orange_end: 145,
        yellow_end: 165,
        green_end: 185,
        gray_at: 185,
        materials: {
            "785": 1, // 1 × Магороза / Mageroyal
            "3820": 1, // 1 × Удавник / Stranglekelp
            "3371": 1, // 1 × Пустая колба / Empty Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Felwood", "Ironforge", "Stranglethorn Vale", "Feralas", "Stormwind", "Ashenvale"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Осквернённый лес", "Стальгорн", "Тернистая долина", "Фералас", "Штормград", "Ясеневый лес"],
        source_location_horde_eng: ["Swamp of Sorrows", "Thunder Bluff", "Orgrimmar", "Felwood", "Undercity", "Hillsbrad Foothills", "Stranglethorn Vale"],
        source_location_horde_ru: ["Болото Печали", "Громовой Утёс", "Оргриммар", "Осквернённый лес", "Подгород", "Предгорья Хилсбрада", "Тернистая долина"],
    },
    // Строка Excel 24; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Lesser Troll's Blood Elixir",
        name_ru: "Малый эликсир тролльей крови",
        id: 3388,
        spell_id: 3176,
        required_skill: 125,
        orange_end: 150,
        yellow_end: 170,
        green_end: 190,
        gray_at: 190,
        materials: {
            "2453": 2, // 2 × Синячник / Bruiseweed
            "2450": 2, // 2 × Остротерн / Briarthorn
            "3372": 1, // 1 × Освинцованная колба / Leaded Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Felwood", "Ironforge", "Stranglethorn Vale", "Feralas", "Stormwind", "Ashenvale"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Осквернённый лес", "Стальгорн", "Тернистая долина", "Фералас", "Штормград", "Ясеневый лес"],
        source_location_horde_eng: ["Swamp of Sorrows", "Thunder Bluff", "Orgrimmar", "Felwood", "Undercity", "Hillsbrad Foothills", "Stranglethorn Vale"],
        source_location_horde_ru: ["Болото Печали", "Громовой Утёс", "Оргриммар", "Осквернённый лес", "Подгород", "Предгорья Хилсбрада", "Тернистая долина"],
    },
    // Строка Excel 25; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Fire Oil",
        name_ru: "Зажигательное масло",
        id: 6371,
        spell_id: 7837,
        required_skill: 130,
        orange_end: 150,
        yellow_end: 160,
        green_end: 170,
        gray_at: 170,
        materials: {
            "6359": 2, // 2 × Огнеперый снеппер / Firefin Snapper
            "3371": 1, // 1 × Пустая колба / Empty Vial
        },
        output_quantity: 2,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Felwood", "Ironforge", "Stranglethorn Vale", "Feralas", "Stormwind", "Ashenvale"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Осквернённый лес", "Стальгорн", "Тернистая долина", "Фералас", "Штормград", "Ясеневый лес"],
        source_location_horde_eng: ["Swamp of Sorrows", "Thunder Bluff", "Orgrimmar", "Felwood", "Undercity", "Hillsbrad Foothills", "Stranglethorn Vale"],
        source_location_horde_ru: ["Болото Печали", "Громовой Утёс", "Оргриммар", "Осквернённый лес", "Подгород", "Предгорья Хилсбрада", "Тернистая долина"],
    },
    // Строка Excel 26; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Elixir of Lesser Defense",
        name_ru: "Малый эликсир защиты",
        id: 3389,
        spell_id: 3177,
        required_skill: 130,
        orange_end: 155,
        yellow_end: 175,
        green_end: 195,
        gray_at: 195,
        materials: {
            "3355": 1, // 1 × Дикий сталецвет / Wild Steelbloom
            "3820": 1, // 1 × Удавник / Stranglekelp
            "3372": 1, // 1 × Освинцованная колба / Leaded Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Felwood", "Ironforge", "Stranglethorn Vale", "Feralas", "Stormwind", "Ashenvale"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Осквернённый лес", "Стальгорн", "Тернистая долина", "Фералас", "Штормград", "Ясеневый лес"],
        source_location_horde_eng: ["Swamp of Sorrows", "Thunder Bluff", "Orgrimmar", "Felwood", "Undercity", "Hillsbrad Foothills", "Stranglethorn Vale"],
        source_location_horde_ru: ["Болото Печали", "Громовой Утёс", "Оргриммар", "Осквернённый лес", "Подгород", "Предгорья Хилсбрада", "Тернистая долина"],
    },
    // Строка Excel 27; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Shadow Protection Potion",
        name_ru: "Зелье защиты от темной магии",
        id: 6048,
        spell_id: 7256,
        required_skill: 135,
        orange_end: 160,
        yellow_end: 180,
        green_end: 200,
        gray_at: 200,
        materials: {
            "3369": 1, // 1 × Могильный мох / Grave Moss
            "3356": 1, // 1 × Королевская кровь / Kingsblood
            "3372": 1, // 1 × Освинцованная колба / Leaded Vial
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Ashenvale"],
        source_location_alliance_ru: ["Ясеневый лес"],
        source_location_horde_eng: ["Hillsbrad Foothills"],
        source_location_horde_ru: ["Предгорья Хилсбрада"],
    },
    // Строка Excel 28; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Elixir of Fire Power",
        name_ru: "Эликсир силы огня",
        id: 6373,
        spell_id: 7845,
        required_skill: 140,
        orange_end: 165,
        yellow_end: 185,
        green_end: 205,
        gray_at: 205,
        materials: {
            "6371": 2, // 2 × Зажигательное масло / Fire Oil
            "3356": 1, // 1 × Королевская кровь / Kingsblood
            "3372": 1, // 1 × Освинцованная колба / Leaded Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Felwood", "Ironforge", "Stranglethorn Vale", "Feralas", "Stormwind", "Ashenvale"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Осквернённый лес", "Стальгорн", "Тернистая долина", "Фералас", "Штормград", "Ясеневый лес"],
        source_location_horde_eng: ["Swamp of Sorrows", "Thunder Bluff", "Orgrimmar", "Felwood", "Undercity", "Hillsbrad Foothills", "Stranglethorn Vale"],
        source_location_horde_ru: ["Болото Печали", "Громовой Утёс", "Оргриммар", "Осквернённый лес", "Подгород", "Предгорья Хилсбрада", "Тернистая долина"],
    },
    // Строка Excel 29; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Free Action Potion",
        name_ru: "Зелье свободы действий",
        id: 5634,
        spell_id: 6624,
        required_skill: 150,
        orange_end: 175,
        yellow_end: 195,
        green_end: 215,
        gray_at: 215,
        materials: {
            "6370": 2, // 2 × Масло черноротика / Blackmouth Oil
            "3820": 1, // 1 × Удавник / Stranglekelp
            "3372": 1, // 1 × Освинцованная колба / Leaded Vial
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Darnassus", "Desolace", "Ironforge"],
        source_location_alliance_ru: ["Дарнасс", "Пустоши", "Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "Desolace"],
        source_location_horde_ru: ["Оргриммар", "Пустоши"],
    },
    // Строка Excel 30; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Mana Potion",
        name_ru: "Зелье маны",
        id: 3827,
        spell_id: 3452,
        required_skill: 160,
        orange_end: 180,
        yellow_end: 200,
        green_end: 220,
        gray_at: 220,
        materials: {
            "3820": 1, // 1 × Удавник / Stranglekelp
            "3356": 1, // 1 × Королевская кровь / Kingsblood
            "3372": 1, // 1 × Освинцованная колба / Leaded Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Felwood", "Feralas"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Осквернённый лес", "Фералас"],
        source_location_horde_eng: ["Swamp of Sorrows", "Felwood", "Undercity"],
        source_location_horde_ru: ["Болото Печали", "Осквернённый лес", "Подгород"],
    },
    // Строка Excel 31; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Fire Protection Potion",
        name_ru: "Зелье защиты от огня",
        id: 6049,
        spell_id: 7257,
        required_skill: 165,
        orange_end: 210,
        yellow_end: 230,
        green_end: 250,
        gray_at: 250,
        materials: {
            "4402": 1, // 1 × Малая пламенная железа / Small Flame Sac
            "6371": 1, // 1 × Зажигательное масло / Fire Oil
            "3372": 1, // 1 × Освинцованная колба / Leaded Vial
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Hillsbrad Foothills"],
        source_location_alliance_ru: ["Предгорья Хилсбрада"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 32; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Lesser Invisibility Potion",
        name_ru: "Зелье малой невидимости",
        id: 3823,
        spell_id: 3448,
        required_skill: 165,
        orange_end: 185,
        yellow_end: 205,
        green_end: 225,
        gray_at: 225,
        materials: {
            "3818": 1, // 1 × Бледнолист / Fadeleaf
            "3355": 1, // 1 × Дикий сталецвет / Wild Steelbloom
            "3372": 1, // 1 × Освинцованная колба / Leaded Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Felwood", "Feralas"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Осквернённый лес", "Фералас"],
        source_location_horde_eng: ["Swamp of Sorrows", "Felwood", "Undercity"],
        source_location_horde_ru: ["Болото Печали", "Осквернённый лес", "Подгород"],
    },
    // Строка Excel 33; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "alchemy",
        name_eng: "Shadow Oil",
        name_ru: "Масло Тьмы",
        id: 3824,
        spell_id: 3449,
        required_skill: 165,
        orange_end: 190,
        yellow_end: 210,
        green_end: 230,
        gray_at: 230,
        materials: {
            "3818": 4, // 4 × Бледнолист / Fadeleaf
            "3369": 4, // 4 × Могильный мох / Grave Moss
            "3372": 1, // 1 × Освинцованная колба / Leaded Vial
        },
        output_quantity: 2,
        source: "Recipe",
        source_location_alliance_eng: ["Desolace", "Duskwood"],
        source_location_alliance_ru: ["Пустоши", "Сумеречный лес"],
        source_location_horde_eng: ["Desolace", "Duskwood", "Thousand Needles"],
        source_location_horde_ru: ["Пустоши", "Сумеречный лес", "Тысяча Игл"],
    },
    // Строка Excel 34; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Elixir of Lesser Fortitude",
        name_ru: "Малый эликсир стойкости",
        id: 3825,
        spell_id: 3450,
        required_skill: 175,
        orange_end: 195,
        yellow_end: 215,
        green_end: 235,
        gray_at: 235,
        materials: {
            "3355": 1, // 1 × Дикий сталецвет / Wild Steelbloom
            "3821": 1, // 1 × Златошип / Goldthorn
            "3372": 1, // 1 × Освинцованная колба / Leaded Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Felwood", "Feralas"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Осквернённый лес", "Фералас"],
        source_location_horde_eng: ["Swamp of Sorrows", "Felwood", "Undercity"],
        source_location_horde_ru: ["Болото Печали", "Осквернённый лес", "Подгород"],
    },
    // Строка Excel 35; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Great Rage Potion",
        name_ru: "Сильнодействующее зелье ярости",
        id: 5633,
        spell_id: 6618,
        required_skill: 175,
        orange_end: 195,
        yellow_end: 215,
        green_end: 235,
        gray_at: 235,
        materials: {
            "5637": 1, // 1 × Большой клык / Large Fang
            "3356": 1, // 1 × Королевская кровь / Kingsblood
            "3372": 1, // 1 × Освинцованная колба / Leaded Vial
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Darnassus", "Desolace"],
        source_location_alliance_ru: ["Дарнасс", "Пустоши"],
        source_location_horde_eng: ["Orgrimmar", "Desolace"],
        source_location_horde_ru: ["Оргриммар", "Пустоши"],
    },
    // Строка Excel 36; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Elixir of Agility",
        name_ru: "Эликсир Ловкости",
        id: 8949,
        spell_id: 11449,
        required_skill: 185,
        orange_end: 205,
        yellow_end: 225,
        green_end: 245,
        gray_at: 245,
        materials: {
            "3820": 1, // 1 × Удавник / Stranglekelp
            "3821": 1, // 1 × Златошип / Goldthorn
            "3372": 1, // 1 × Освинцованная колба / Leaded Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Felwood", "Feralas"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Осквернённый лес", "Фералас"],
        source_location_horde_eng: ["Swamp of Sorrows", "Felwood", "Undercity"],
        source_location_horde_ru: ["Болото Печали", "Осквернённый лес", "Подгород"],
    },
    // Строка Excel 37; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "alchemy",
        name_eng: "Frost Protection Potion",
        name_ru: "Зелье защиты от магии льда",
        id: 6050,
        spell_id: 7258,
        required_skill: 190,
        orange_end: 205,
        yellow_end: 225,
        green_end: 245,
        gray_at: 245,
        materials: {
            "3819": 1, // 1 × Морозник / Wintersbite
            "3821": 1, // 1 × Златошип / Goldthorn
            "3372": 1, // 1 × Освинцованная колба / Leaded Vial
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Arathi Highlands", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Нагорье Арати", "Тернистая долина"],
        source_location_horde_eng: ["Stranglethorn Vale"],
        source_location_horde_ru: ["Тернистая долина"],
    },
    // Строка Excel 38; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "alchemy",
        name_eng: "Nature Protection Potion",
        name_ru: "Зелье защиты от сил природы",
        id: 6052,
        spell_id: 7259,
        required_skill: 190,
        orange_end: 210,
        yellow_end: 230,
        green_end: 250,
        gray_at: 250,
        materials: {
            "3357": 1, // 1 × Жизнекорень / Liferoot
            "3820": 1, // 1 × Удавник / Stranglekelp
            "3372": 1, // 1 × Освинцованная колба / Leaded Vial
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Tanaris", "Stranglethorn Vale", "Feralas"],
        source_location_alliance_ru: ["Танарис", "Тернистая долина", "Фералас"],
        source_location_horde_eng: ["Tanaris", "Stranglethorn Vale", "Feralas"],
        source_location_horde_ru: ["Танарис", "Тернистая долина", "Фералас"],
    },
    // Строка Excel 39; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Elixir of Defense",
        name_ru: "Эликсир защиты",
        id: 8951,
        spell_id: 11450,
        required_skill: 195,
        orange_end: 215,
        yellow_end: 235,
        green_end: 255,
        gray_at: 255,
        materials: {
            "3355": 1, // 1 × Дикий сталецвет / Wild Steelbloom
            "3821": 1, // 1 × Златошип / Goldthorn
            "3372": 1, // 1 × Освинцованная колба / Leaded Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Felwood", "Feralas"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Осквернённый лес", "Фералас"],
        source_location_horde_eng: ["Swamp of Sorrows", "Felwood", "Undercity"],
        source_location_horde_ru: ["Болото Печали", "Осквернённый лес", "Подгород"],
    },
    // Строка Excel 40; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "alchemy",
        name_eng: "Frost Oil",
        name_ru: "Масло льда",
        id: 3829,
        spell_id: 3454,
        required_skill: 200,
        orange_end: 220,
        yellow_end: 240,
        green_end: 260,
        gray_at: 260,
        materials: {
            "3358": 4, // 4 × Кадгаров ус / Khadgar's Whisker
            "3819": 2, // 2 × Морозник / Wintersbite
            "3372": 1, // 1 × Освинцованная колба / Leaded Vial
        },
        output_quantity: 2,
        source: "Recipe",
        source_location_alliance_eng: ["Alterac Mountains"],
        source_location_alliance_ru: ["Альтеракские горы"],
        source_location_horde_eng: ["Alterac Mountains"],
        source_location_horde_ru: ["Альтеракские горы"],
    },
    // Строка Excel 41; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Catseye Draught",
        name_ru: "Настой \"Кошачий глаз\"",
        id: 10592,
        spell_id: 12609,
        required_skill: 200,
        orange_end: 220,
        yellow_end: 240,
        green_end: 260,
        gray_at: 260,
        materials: {
            "3821": 1, // 1 × Златошип / Goldthorn
            "3818": 1, // 1 × Бледнолист / Fadeleaf
            "3372": 1, // 1 × Освинцованная колба / Leaded Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Felwood", "Feralas"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Осквернённый лес", "Фералас"],
        source_location_horde_eng: ["Swamp of Sorrows", "Felwood", "Undercity"],
        source_location_horde_ru: ["Болото Печали", "Осквернённый лес", "Подгород"],
    },
    // Строка Excel 42; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Oil of Immolation",
        name_ru: "Воспламеняющая смесь",
        id: 8956,
        spell_id: 11451,
        required_skill: 205,
        orange_end: 220,
        yellow_end: 240,
        green_end: 260,
        gray_at: 260,
        materials: {
            "4625": 1, // 1 × Огнецвет / Firebloom
            "3821": 1, // 1 × Златошип / Goldthorn
            "8925": 1, // 1 × Хрустальная колба / Crystal Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Felwood", "Feralas"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Осквернённый лес", "Фералас"],
        source_location_horde_eng: ["Swamp of Sorrows", "Felwood", "Undercity"],
        source_location_horde_ru: ["Болото Печали", "Осквернённый лес", "Подгород"],
    },
    // Строка Excel 43; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Greater Mana Potion",
        name_ru: "Сильное зелье маны",
        id: 6149,
        spell_id: 11448,
        required_skill: 205,
        orange_end: 220,
        yellow_end: 240,
        green_end: 260,
        gray_at: 260,
        materials: {
            "3358": 1, // 1 × Кадгаров ус / Khadgar's Whisker
            "3821": 1, // 1 × Златошип / Goldthorn
            "3372": 1, // 1 × Освинцованная колба / Leaded Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Felwood", "Feralas"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Осквернённый лес", "Фералас"],
        source_location_horde_eng: ["Swamp of Sorrows", "Felwood", "Undercity"],
        source_location_horde_ru: ["Болото Печали", "Осквернённый лес", "Подгород"],
    },
    // Строка Excel 44; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Draught of Greater Water Breathing",
        name_ru: "Сильный настой водного дыхания",
        id: 18294,
        spell_id: 22808,
        required_skill: 215,
        orange_end: 230,
        yellow_end: 250,
        green_end: 270,
        gray_at: 270,
        materials: {
            "7972": 1, // 1 × Лимфа нежити / Ichor of Undeath
            "8831": 2, // 2 × Лиловый лотос / Purple Lotus
            "8925": 1, // 1 × Хрустальная колба / Crystal Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Felwood", "Feralas"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Осквернённый лес", "Фералас"],
        source_location_horde_eng: ["Swamp of Sorrows", "Felwood", "Undercity"],
        source_location_horde_ru: ["Болото Печали", "Осквернённый лес", "Подгород"],
    },
    // Строка Excel 45; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Viridian Dye",
        name_ru: "Изумрудная краска",
        id: 249431,
        spell_id: 1249632,
        required_skill: 220,
        orange_end: 230,
        yellow_end: 250,
        green_end: 270,
        gray_at: 270,
        materials: {
            "249274": 2, // 2 × Змеелоза / Stranglevine
            "8925": 1, // 1 × Хрустальная колба / Crystal Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Felwood"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Осквернённый лес"],
        source_location_horde_eng: ["Felwood", "Undercity"],
        source_location_horde_ru: ["Осквернённый лес", "Подгород"],
    },
    // Строка Excel 46; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "alchemy",
        name_eng: "Transmute: Iron to Gold",
        name_ru: "Золотой слиток",
        id: 3577,
        spell_id: 11479,
        required_skill: 225,
        orange_end: 240,
        yellow_end: 260,
        green_end: 280,
        gray_at: 280,
        materials: {
            "3575": 1, // 1 × Железный слиток / Iron Bar
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Tanaris"],
        source_location_alliance_ru: ["Танарис"],
        source_location_horde_eng: ["Tanaris"],
        source_location_horde_ru: ["Танарис"],
    },
    // Строка Excel 47; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "alchemy",
        name_eng: "Transmute: Mithril to Truesilver",
        name_ru: "Слиток истинного серебра",
        id: 6037,
        spell_id: 11480,
        required_skill: 225,
        orange_end: 240,
        yellow_end: 260,
        green_end: 280,
        gray_at: 280,
        materials: {
            "3860": 1, // 1 × Мифриловый слиток / Mithril Bar
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Tanaris"],
        source_location_alliance_ru: ["Танарис"],
        source_location_horde_eng: ["Tanaris"],
        source_location_horde_ru: ["Танарис"],
    },
    // Строка Excel 48; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "alchemy",
        name_eng: "Philosopher's Stone",
        name_ru: "Философский камень",
        id: 9149,
        spell_id: 11459,
        required_skill: 225,
        orange_end: 240,
        yellow_end: 260,
        green_end: 280,
        gray_at: 280,
        materials: {
            "3575": 4, // 4 × Железный слиток / Iron Bar
            "9262": 1, // 1 × Черный купорос / Black Vitriol
            "8831": 4, // 4 × Лиловый лотос / Purple Lotus
            "4625": 4, // 4 × Огнецвет / Firebloom
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Tanaris"],
        source_location_alliance_ru: ["Танарис"],
        source_location_horde_eng: ["Tanaris"],
        source_location_horde_ru: ["Танарис"],
    },
    // Строка Excel 49; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Dreamless Sleep Potion",
        name_ru: "Зелье спокойного сна",
        id: 12190,
        spell_id: 15833,
        required_skill: 230,
        orange_end: 245,
        yellow_end: 265,
        green_end: 285,
        gray_at: 285,
        materials: {
            "8831": 3, // 3 × Лиловый лотос / Purple Lotus
            "8925": 1, // 1 × Хрустальная колба / Crystal Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Felwood", "Feralas"],
        source_location_alliance_ru: ["Осквернённый лес", "Фералас"],
        source_location_horde_eng: ["Felwood"],
        source_location_horde_ru: ["Осквернённый лес"],
    },
    // Строка Excel 50; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Draught of Detect Undead",
        name_ru: "Настой обнаружения нежити",
        id: 9154,
        spell_id: 11460,
        required_skill: 230,
        orange_end: 245,
        yellow_end: 265,
        green_end: 285,
        gray_at: 285,
        materials: {
            "8836": 1, // 1 × Слезы Артаса / Arthas' Tears
            "8925": 1, // 1 × Хрустальная колба / Crystal Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Felwood", "Feralas"],
        source_location_alliance_ru: ["Осквернённый лес", "Фералас"],
        source_location_horde_eng: ["Felwood"],
        source_location_horde_ru: ["Осквернённый лес"],
    },
    // Строка Excel 51; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Elixir of Greater Intellect",
        name_ru: "Сильный эликсир интеллекта",
        id: 9179,
        spell_id: 11465,
        required_skill: 235,
        orange_end: 250,
        yellow_end: 270,
        green_end: 290,
        gray_at: 290,
        materials: {
            "8839": 1, // 1 × Пастушья сумка / Blindweed
            "3358": 1, // 1 × Кадгаров ус / Khadgar's Whisker
            "8925": 1, // 1 × Хрустальная колба / Crystal Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Felwood", "Feralas"],
        source_location_alliance_ru: ["Осквернённый лес", "Фералас"],
        source_location_horde_eng: ["Felwood"],
        source_location_horde_ru: ["Осквернённый лес"],
    },
    // Строка Excel 52; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Arcane Elixir",
        name_ru: "Чародейский эликсир",
        id: 9155,
        spell_id: 11461,
        required_skill: 235,
        orange_end: 250,
        yellow_end: 270,
        green_end: 290,
        gray_at: 290,
        materials: {
            "8839": 1, // 1 × Пастушья сумка / Blindweed
            "3821": 1, // 1 × Златошип / Goldthorn
            "8925": 1, // 1 × Хрустальная колба / Crystal Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Felwood", "Feralas"],
        source_location_alliance_ru: ["Осквернённый лес", "Фералас"],
        source_location_horde_eng: ["Felwood"],
        source_location_horde_ru: ["Осквернённый лес"],
    },
    // Строка Excel 53; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Elixir of Greater Agility",
        name_ru: "Сильный эликсир ловкости",
        id: 9187,
        spell_id: 11467,
        required_skill: 240,
        orange_end: 255,
        yellow_end: 275,
        green_end: 295,
        gray_at: 295,
        materials: {
            "8838": 1, // 1 × Солнечник / Sungrass
            "3821": 1, // 1 × Златошип / Goldthorn
            "8925": 1, // 1 × Хрустальная колба / Crystal Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Felwood", "Feralas"],
        source_location_alliance_ru: ["Осквернённый лес", "Фералас"],
        source_location_horde_eng: ["Felwood"],
        source_location_horde_ru: ["Осквернённый лес"],
    },
    // Строка Excel 54; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "alchemy",
        name_eng: "Ghost Dye",
        name_ru: "Призрачная краска",
        id: 9210,
        spell_id: 11473,
        required_skill: 245,
        orange_end: 260,
        yellow_end: 280,
        green_end: 300,
        gray_at: 300,
        materials: {
            "8845": 2, // 2 × Призрачная поганка / Ghost Mushroom
            "4342": 1, // 1 × Лиловая краска / Purple Dye
            "8925": 1, // 1 × Хрустальная колба / Crystal Vial
        },
        output_quantity: 2,
        source: "Recipe",
        source_location_alliance_eng: ["Feralas"],
        source_location_alliance_ru: ["Фералас"],
        source_location_horde_eng: ["Feralas"],
        source_location_horde_ru: ["Фералас"],
    },
    // Строка Excel 55; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "alchemy",
        name_eng: "Potion of Demon Slaying",
        name_ru: "Зелье истребления демонов",
        id: 9224,
        spell_id: 11477,
        required_skill: 250,
        orange_end: 265,
        yellow_end: 285,
        green_end: 305,
        gray_at: 305,
        materials: {
            "8846": 1, // 1 × Кровь Грома / Gromsblood
            "8845": 1, // 1 × Призрачная поганка / Ghost Mushroom
            "8925": 1, // 1 × Хрустальная колба / Crystal Vial
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Blasted Lands"],
        source_location_alliance_ru: ["Выжженные земли"],
        source_location_horde_eng: ["Swamp of Sorrows"],
        source_location_horde_ru: ["Болото Печали"],
    },
    // Строка Excel 56; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Stonescale Oil",
        name_ru: "Масло каменного угря",
        id: 13423,
        spell_id: 17551,
        required_skill: 250,
        orange_end: 250,
        yellow_end: 255,
        green_end: 260,
        gray_at: 260,
        materials: {
            "13422": 1, // 1 × Каменный угорь / Stonescale Eel
            "3372": 1, // 1 × Освинцованная колба / Leaded Vial
        },
        output_quantity: 2,
        source: "Teacher",
        source_location_alliance_eng: ["Felwood", "Feralas"],
        source_location_alliance_ru: ["Осквернённый лес", "Фералас"],
        source_location_horde_eng: ["Swamp of Sorrows", "Felwood"],
        source_location_horde_ru: ["Болото Печали", "Осквернённый лес"],
    },
    // Строка Excel 57; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Draught of Detect Demon",
        name_ru: "Настой обнаружения демонов",
        id: 9233,
        spell_id: 11478,
        required_skill: 250,
        orange_end: 265,
        yellow_end: 285,
        green_end: 305,
        gray_at: 305,
        materials: {
            "8846": 2, // 2 × Кровь Грома / Gromsblood
            "8925": 1, // 1 × Хрустальная колба / Crystal Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Felwood", "Feralas"],
        source_location_alliance_ru: ["Осквернённый лес", "Фералас"],
        source_location_horde_eng: ["Felwood"],
        source_location_horde_ru: ["Осквернённый лес"],
    },
    // Строка Excel 58; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Elixir of Shadow Power",
        name_ru: "Эликсир силы тьмы",
        id: 9264,
        spell_id: 11476,
        required_skill: 250,
        orange_end: 265,
        yellow_end: 285,
        green_end: 305,
        gray_at: 305,
        materials: {
            "8845": 3, // 3 × Призрачная поганка / Ghost Mushroom
            "8925": 1, // 1 × Хрустальная колба / Crystal Vial
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stormwind"],
        source_location_alliance_ru: ["Штормград"],
        source_location_horde_eng: ["Undercity"],
        source_location_horde_ru: ["Подгород"],
    },
    // Строка Excel 59; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Superior Mana Potion",
        name_ru: "Высшее зелье маны",
        id: 13443,
        spell_id: 17553,
        required_skill: 260,
        orange_end: 275,
        yellow_end: 295,
        green_end: 315,
        gray_at: 315,
        materials: {
            "8838": 2, // 2 × Солнечник / Sungrass
            "8839": 2, // 2 × Пастушья сумка / Blindweed
            "8925": 1, // 1 × Хрустальная колба / Crystal Vial
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Darnassus"],
        source_location_alliance_ru: ["Дарнасс"],
        source_location_horde_eng: ["Undercity"],
        source_location_horde_ru: ["Подгород"],
    },
    // Строка Excel 60; реагенты: RecipeData.lua.
    {
        profession: "alchemy",
        name_eng: "Elixir of Greater Defense",
        name_ru: "Сильный эликсир защиты",
        id: 13445,
        spell_id: 17554,
        required_skill: 265,
        orange_end: 280,
        yellow_end: 300,
        green_end: 320,
        gray_at: 320,
        materials: {
            "13423": 2, // 2 × Масло каменного угря / Stonescale Oil
            "8838": 1, // 1 × Солнечник / Sungrass
            "8925": 1, // 1 × Хрустальная колба / Crystal Vial
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar"],
        source_location_horde_ru: ["Оргриммар"],
    },
    // Строка Excel 61; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "alchemy",
        name_eng: "Transmute: Arcanite",
        name_ru: "Арканитовый слиток",
        id: 12360,
        spell_id: 17187,
        required_skill: 275,
        orange_end: 275,
        yellow_end: 282,
        green_end: 290,
        gray_at: 290,
        materials: {
            "12359": 1, // 1 × Ториевый слиток / Thorium Bar
            "12363": 1, // 1 × Чародейный кристалл / Arcane Crystal
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Tanaris"],
        source_location_alliance_ru: ["Танарис"],
        source_location_horde_eng: ["Tanaris"],
        source_location_horde_ru: ["Танарис"],
    },
    // mining
    // Строка Excel 62; реагенты: RecipeData.lua.
    {
        profession: "mining",
        name_eng: "Smelt Copper",
        name_ru: "Медный слиток",
        id: 2840,
        spell_id: 2657,
        required_skill: 1,
        orange_end: 25,
        yellow_end: 47,
        green_end: 70,
        gray_at: 70,
        materials: {
            "2770": 1, // 1 × Медная руда / Copper Ore
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dun Morogh", "Loch Modan", "Zephras Isle", "Ironforge", "Duskwood", "Tanaris", "Darkshore", "Stormwind"],
        source_location_alliance_ru: ["Дун Морог", "Лок Модан", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Танарис", "Тёмные берега", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "Tanaris"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Танарис"],
    },
    // Строка Excel 63; реагенты: CampData.lua.
    {
        profession: "mining",
        name_eng: "Lodestone",
        name_ru: "Магнетит",
        id: 279960,
        spell_id: 1230161,
        required_skill: 20,
        orange_end: 20,
        yellow_end: 22,
        green_end: 25,
        gray_at: 25,
        materials: {
            "2835": 1, // 1 × Грубый камень / Rough Stone
            "2840": 1, // 1 × Медный слиток / Copper Bar
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stormwind"],
        source_location_alliance_ru: ["Стальгорн", "Штормград"],
        source_location_horde_eng: ["Undercity"],
        source_location_horde_ru: ["Подгород"],
    },
    // Строка Excel 64; реагенты: RecipeData.lua.
    {
        profession: "mining",
        name_eng: "Smelt Bronze",
        name_ru: "Бронзовый слиток",
        id: 2841,
        spell_id: 2659,
        required_skill: 65,
        orange_end: 65,
        yellow_end: 90,
        green_end: 115,
        gray_at: 115,
        materials: {
            "2840": 1, // 1 × Медный слиток / Copper Bar
            "3576": 1, // 1 × Оловянный слиток / Tin Bar
        },
        output_quantity: 2,
        source: "Teacher",
        source_location_alliance_eng: ["Dun Morogh", "Zephras Isle", "Stormwind"],
        source_location_alliance_ru: ["Дун Морог", "Остров Зефрис", "Штормград"],
        source_location_horde_eng: ["Zephras Isle"],
        source_location_horde_ru: ["Остров Зефрис"],
    },
    // Строка Excel 65; реагенты: RecipeData.lua.
    {
        profession: "mining",
        name_eng: "Smelt Tin",
        name_ru: "Оловянный слиток",
        id: 3576,
        spell_id: 3304,
        required_skill: 65,
        orange_end: 50,
        yellow_end: 62,
        green_end: 75,
        gray_at: 75,
        materials: {
            "2771": 1, // 1 × Оловянная руда / Tin Ore
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dun Morogh", "Zephras Isle"],
        source_location_alliance_ru: ["Дун Морог", "Остров Зефрис"],
        source_location_horde_eng: ["Zephras Isle"],
        source_location_horde_ru: ["Остров Зефрис"],
    },
    // Строка Excel 66; реагенты: RecipeData.lua.
    {
        profession: "mining",
        name_eng: "Smelt Silver",
        name_ru: "Серебряный слиток",
        id: 2842,
        spell_id: 2658,
        required_skill: 75,
        orange_end: 100,
        yellow_end: 112,
        green_end: 125,
        gray_at: 125,
        materials: {
            "2775": 1, // 1 × Серебряная руда / Silver Ore
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Duskwood", "Stormwind"],
        source_location_alliance_ru: ["Сумеречный лес", "Штормград"],
        source_location_horde_eng: ["Orgrimmar"],
        source_location_horde_ru: ["Оргриммар"],
    },
    // Строка Excel 67; реагенты: RecipeData.lua.
    {
        profession: "mining",
        name_eng: "Smelt Iron",
        name_ru: "Железный слиток",
        id: 3575,
        spell_id: 3307,
        required_skill: 125,
        orange_end: 130,
        yellow_end: 135,
        green_end: 140,
        gray_at: 140,
        materials: {
            "2772": 1, // 1 × Железная руда / Iron Ore
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Loch Modan", "Stormwind"],
        source_location_alliance_ru: ["Лок Модан", "Штормград"],
        source_location_horde_eng: ["Undercity"],
        source_location_horde_ru: ["Подгород"],
    },
    // Строка Excel 68; реагенты: RecipeData.lua.
    {
        profession: "mining",
        name_eng: "Smelt Gold",
        name_ru: "Золотой слиток",
        id: 3577,
        spell_id: 3308,
        required_skill: 155,
        orange_end: 170,
        yellow_end: 177,
        green_end: 185,
        gray_at: 185,
        materials: {
            "2776": 1, // 1 × Золотая руда / Gold Ore
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Loch Modan", "Stormwind"],
        source_location_alliance_ru: ["Лок Модан", "Штормград"],
        source_location_horde_eng: ["Undercity"],
        source_location_horde_ru: ["Подгород"],
    },
    // Строка Excel 69; реагенты: RecipeData.lua.
    {
        profession: "mining",
        name_eng: "Smelt Steel",
        name_ru: "Стальной слиток",
        id: 3859,
        spell_id: 3569,
        required_skill: 165,
        orange_end: 165,
        yellow_end: 165,
        green_end: 165,
        gray_at: 165,
        materials: {
            "3575": 1, // 1 × Железный слиток / Iron Bar
            "3857": 1, // 1 × Уголь / Coal
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Thunder Bluff", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Подгород"],
    },
    // Строка Excel 70; реагенты: RecipeData.lua.
    {
        profession: "mining",
        name_eng: "Smelt Mithril",
        name_ru: "Мифриловый слиток",
        id: 3860,
        spell_id: 10097,
        required_skill: 175,
        orange_end: 175,
        yellow_end: 175,
        green_end: 175,
        gray_at: 175,
        materials: {
            "3858": 1, // 1 × Мифриловая руда / Mithril Ore
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Loch Modan", "Stormwind"],
        source_location_alliance_ru: ["Лок Модан", "Штормград"],
        source_location_horde_eng: ["Undercity"],
        source_location_horde_ru: ["Подгород"],
    },
    // Строка Excel 71; реагенты: RecipeData.lua.
    {
        profession: "mining",
        name_eng: "Smelt Truesilver",
        name_ru: "Слиток истинного серебра",
        id: 6037,
        spell_id: 10098,
        required_skill: 230,
        orange_end: 230,
        yellow_end: 230,
        green_end: 230,
        gray_at: 230,
        materials: {
            "7911": 1, // 1 × Руда истинного серебра / Truesilver Ore
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Loch Modan", "Stormwind"],
        source_location_alliance_ru: ["Лок Модан", "Штормград"],
        source_location_horde_eng: ["Undercity"],
        source_location_horde_ru: ["Подгород"],
    },
    // Строка Excel 72; реагенты: RecipeData.lua.
    {
        profession: "mining",
        name_eng: "Smelt Thorium",
        name_ru: "Ториевый слиток",
        id: 12359,
        spell_id: 16153,
        required_skill: 250,
        orange_end: 250,
        yellow_end: 250,
        green_end: 250,
        gray_at: 250,
        materials: {
            "10620": 1, // 1 × Ториевая руда / Thorium Ore
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Stormwind"],
        source_location_alliance_ru: ["Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Подгород"],
    },
    // Строка Excel 73; реагенты: RecipeData.lua.
    {
        profession: "mining",
        name_eng: "Smelt Azerothium",
        name_ru: "Слиток азеротия",
        id: 249726,
        spell_id: 1249637,
        required_skill: 275,
        orange_end: 275,
        yellow_end: 275,
        green_end: 275,
        gray_at: 275,
        materials: {
            "249426": 2, // 2 × Уранинит / Pitchblende
            "3857": 1, // 1 × Уголь / Coal
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Loch Modan"],
        source_location_alliance_ru: ["Лок Модан"],
        source_location_horde_eng: ["Thunder Bluff", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Подгород"],
    },
    // Строка Excel 74; реагенты: RecipeData.lua.
    {
        profession: "mining",
        name_eng: "Smelt Heavy Thorium",
        name_ru: "Тяжелый ториевый слиток",
        id: 251291,
        spell_id: 1306126,
        required_skill: 300,
        orange_end: 300,
        yellow_end: 307,
        green_end: 315,
        gray_at: 315,
        materials: {
            "248815": 1, // 1 × Тяжелая ториевая руда / Heavy Thorium Ore
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Loch Modan"],
        source_location_alliance_ru: ["Лок Модан"],
        source_location_horde_eng: ["Thunder Bluff", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Подгород"],
    },
    // engineering
    // Строка Excel 75; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Rough Blasting Powder",
        name_ru: "Грубое взрывчатое вещество",
        id: 4357,
        spell_id: 3918,
        required_skill: 1,
        orange_end: 20,
        yellow_end: 30,
        green_end: 40,
        gray_at: 40,
        materials: {
            "2835": 1, // 1 × Грубый камень / Rough Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dun Morogh", "Loch Modan", "Mulgore", "Zephras Isle", "Ironforge", "The Barrens", "Duskwood", "Tanaris", "Stranglethorn Vale", "Darkshore", "Stormwind"],
        source_location_alliance_ru: ["Дун Морог", "Лок Модан", "Мулгор", "Остров Зефрис", "Стальгорн", "Степи", "Сумеречный лес", "Танарис", "Тернистая долина", "Тёмные берега", "Штормград"],
        source_location_horde_eng: ["Durotar", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Tanaris", "Stranglethorn Vale"],
        source_location_horde_ru: ["Дуротар", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Танарис", "Тернистая долина"],
    },
    // Строка Excel 76; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Rough Dynamite",
        name_ru: "Грубый динамит",
        id: 4358,
        spell_id: 3919,
        required_skill: 1,
        orange_end: 30,
        yellow_end: 45,
        green_end: 60,
        gray_at: 60,
        materials: {
            "4357": 1, // 1 × Грубое взрывчатое вещество / Rough Blasting Powder
            "2589": 1, // 1 × Льняной материал / Linen Cloth
        },
        output_quantity: 2,
        source: "Teacher",
        source_location_alliance_eng: ["Dun Morogh", "Loch Modan", "Mulgore", "Zephras Isle", "Ironforge", "The Barrens", "Duskwood", "Tanaris", "Stranglethorn Vale", "Darkshore", "Stormwind"],
        source_location_alliance_ru: ["Дун Морог", "Лок Модан", "Мулгор", "Остров Зефрис", "Стальгорн", "Степи", "Сумеречный лес", "Танарис", "Тернистая долина", "Тёмные берега", "Штормград"],
        source_location_horde_eng: ["Durotar", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Tanaris", "Stranglethorn Vale"],
        source_location_horde_ru: ["Дуротар", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Танарис", "Тернистая долина"],
    },
    // Строка Excel 77; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Crafted Light Shot",
        name_ru: "Легкий искусно изготовленный патрон",
        id: 8067,
        spell_id: 3920,
        required_skill: 1,
        orange_end: 30,
        yellow_end: 45,
        green_end: 60,
        gray_at: 60,
        materials: {
            "4357": 1, // 1 × Грубое взрывчатое вещество / Rough Blasting Powder
            "2840": 1, // 1 × Медный слиток / Copper Bar
        },
        output_quantity: 200,
        source: "Teacher",
        source_location_alliance_eng: ["Dun Morogh", "Loch Modan", "Mulgore", "Zephras Isle", "Ironforge", "The Barrens", "Duskwood", "Tanaris", "Stranglethorn Vale", "Darkshore", "Stormwind"],
        source_location_alliance_ru: ["Дун Морог", "Лок Модан", "Мулгор", "Остров Зефрис", "Стальгорн", "Степи", "Сумеречный лес", "Танарис", "Тернистая долина", "Тёмные берега", "Штормград"],
        source_location_horde_eng: ["Durotar", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Tanaris", "Stranglethorn Vale"],
        source_location_horde_ru: ["Дуротар", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Танарис", "Тернистая долина"],
    },
    // Строка Excel 78; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Reagent Bot",
        name_ru: "Реагентобот",
        id: 279950,
        spell_id: 1230656,
        required_skill: 20,
        orange_end: 20,
        yellow_end: 22,
        green_end: 25,
        gray_at: 25,
        materials: {
            "4359": 1, // 1 × Горсть медных винтов / Handful of Copper Bolts
            "4361": 1, // 1 × Медная труба / Copper Tube
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Dun Morogh", "Loch Modan", "Zephras Isle", "Ironforge", "Duskwood", "Darkshore", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Дун Морог", "Лок Модан", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тёмные берега", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Durotar", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Гора Хиджал", "Дуротар", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород"],
    },
    // Строка Excel 79; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Handful of Copper Bolts",
        name_ru: "Горсть медных винтов",
        id: 4359,
        spell_id: 3922,
        required_skill: 30,
        orange_end: 45,
        yellow_end: 52,
        green_end: 60,
        gray_at: 60,
        materials: {
            "2840": 1, // 1 × Медный слиток / Copper Bar
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Dun Morogh", "Loch Modan", "Zephras Isle", "Ironforge", "Duskwood", "Darkshore", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Дун Морог", "Лок Модан", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тёмные берега", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Durotar", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Дуротар", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Танарис"],
    },
    // Строка Excel 80; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Rough Copper Bomb",
        name_ru: "Грубая медная бомба",
        id: 4360,
        spell_id: 3923,
        required_skill: 30,
        orange_end: 60,
        yellow_end: 75,
        green_end: 90,
        gray_at: 90,
        materials: {
            "2840": 1, // 1 × Медный слиток / Copper Bar
            "4359": 1, // 1 × Горсть медных винтов / Handful of Copper Bolts
            "4357": 2, // 2 × Грубое взрывчатое вещество / Rough Blasting Powder
            "2589": 1, // 1 × Льняной материал / Linen Cloth
        },
        output_quantity: 2,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Dun Morogh", "Loch Modan", "Zephras Isle", "Ironforge", "Duskwood", "Darkshore", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Дун Морог", "Лок Модан", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тёмные берега", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Durotar", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Дуротар", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Танарис"],
    },
    // Строка Excel 81; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Rough Boomstick",
        name_ru: "Грубый громобой",
        id: 4362,
        spell_id: 3925,
        required_skill: 50,
        orange_end: 80,
        yellow_end: 95,
        green_end: 110,
        gray_at: 110,
        materials: {
            "4361": 1, // 1 × Медная труба / Copper Tube
            "4359": 1, // 1 × Горсть медных винтов / Handful of Copper Bolts
            "4399": 1, // 1 × Деревянный приклад / Wooden Stock
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Dun Morogh", "Loch Modan", "Zephras Isle", "Ironforge", "Duskwood", "Darkshore", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Дун Морог", "Лок Модан", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тёмные берега", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Durotar", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Дуротар", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Танарис"],
    },
    // Строка Excel 82; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Copper Tube",
        name_ru: "Медная труба",
        id: 4361,
        spell_id: 3924,
        required_skill: 50,
        orange_end: 80,
        yellow_end: 95,
        green_end: 110,
        gray_at: 110,
        materials: {
            "2840": 2, // 2 × Медный слиток / Copper Bar
            "2880": 1, // 1 × Слабый плавень / Weak Flux
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Dun Morogh", "Loch Modan", "Zephras Isle", "Ironforge", "Duskwood", "Darkshore", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Дун Морог", "Лок Модан", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тёмные берега", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Durotar", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Дуротар", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Танарис"],
    },
    // Строка Excel 83; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Arclight Spanner",
        name_ru: "Тангенциальный вращатель",
        id: 6219,
        spell_id: 7430,
        required_skill: 50,
        orange_end: 70,
        yellow_end: 80,
        green_end: 90,
        gray_at: 90,
        materials: {
            "2840": 6, // 6 × Медный слиток / Copper Bar
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Dun Morogh", "Loch Modan", "Zephras Isle", "Ironforge", "Duskwood", "Darkshore", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Дун Морог", "Лок Модан", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тёмные берега", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Durotar", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Дуротар", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Танарис"],
    },
    // Строка Excel 84; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Crude Scope",
        name_ru: "Кустарный прицел",
        id: 4405,
        spell_id: 3977,
        required_skill: 60,
        orange_end: 90,
        yellow_end: 105,
        green_end: 120,
        gray_at: 120,
        materials: {
            "4361": 1, // 1 × Медная труба / Copper Tube
            "774": 1, // 1 × Малахит / Malachite
            "4359": 1, // 1 × Горсть медных винтов / Handful of Copper Bolts
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Dun Morogh", "Loch Modan", "Zephras Isle", "Ironforge", "Duskwood", "Darkshore", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Дун Морог", "Лок Модан", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тёмные берега", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Durotar", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Дуротар", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Танарис"],
    },
    // Строка Excel 85; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Copper Modulator",
        name_ru: "Медный регулятор",
        id: 4363,
        spell_id: 3926,
        required_skill: 65,
        orange_end: 95,
        yellow_end: 110,
        green_end: 125,
        gray_at: 125,
        materials: {
            "4359": 2, // 2 × Горсть медных винтов / Handful of Copper Bolts
            "2840": 1, // 1 × Медный слиток / Copper Bar
            "2589": 2, // 2 × Льняной материал / Linen Cloth
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Dun Morogh", "Loch Modan", "Zephras Isle", "Ironforge", "Duskwood", "Darkshore", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Дун Морог", "Лок Модан", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тёмные берега", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Durotar", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Дуротар", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Танарис"],
    },
    // Строка Excel 86; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Coarse Blasting Powder",
        name_ru: "Низкосортное взрывчатое вещество",
        id: 4364,
        spell_id: 3929,
        required_skill: 75,
        orange_end: 85,
        yellow_end: 90,
        green_end: 95,
        gray_at: 95,
        materials: {
            "2836": 1, // 1 × Необработанный камень / Coarse Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Dun Morogh", "Loch Modan", "Zephras Isle", "Ironforge", "Duskwood", "Darkshore", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Дун Морог", "Лок Модан", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тёмные берега", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Durotar", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Дуротар", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Танарис"],
    },
    // Строка Excel 87; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Coarse Dynamite",
        name_ru: "Низкосортный динамит",
        id: 4365,
        spell_id: 3931,
        required_skill: 75,
        orange_end: 90,
        yellow_end: 97,
        green_end: 105,
        gray_at: 105,
        materials: {
            "4364": 3, // 3 × Низкосортное взрывчатое вещество / Coarse Blasting Powder
            "2589": 1, // 1 × Льняной материал / Linen Cloth
        },
        output_quantity: 2,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Dun Morogh", "Loch Modan", "Zephras Isle", "Ironforge", "Duskwood", "Darkshore", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Дун Морог", "Лок Модан", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тёмные берега", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Durotar", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Дуротар", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Танарис"],
    },
    // Строка Excel 88; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Crafted Heavy Shot",
        name_ru: "Тяжелый искусно изготовленный патрон",
        id: 8068,
        spell_id: 3930,
        required_skill: 75,
        orange_end: 85,
        yellow_end: 90,
        green_end: 95,
        gray_at: 95,
        materials: {
            "4364": 1, // 1 × Низкосортное взрывчатое вещество / Coarse Blasting Powder
            "2840": 1, // 1 × Медный слиток / Copper Bar
        },
        output_quantity: 200,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Dun Morogh", "Loch Modan", "Zephras Isle", "Ironforge", "Duskwood", "Darkshore", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Дун Морог", "Лок Модан", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тёмные берега", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Durotar", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Дуротар", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Танарис"],
    },
    // Строка Excel 89; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Target Dummy",
        name_ru: "Манекен-мишень",
        id: 4366,
        spell_id: 3932,
        required_skill: 85,
        orange_end: 115,
        yellow_end: 130,
        green_end: 145,
        gray_at: 145,
        materials: {
            "4363": 1, // 1 × Медный регулятор / Copper Modulator
            "4359": 2, // 2 × Горсть медных винтов / Handful of Copper Bolts
            "2841": 1, // 1 × Бронзовый слиток / Bronze Bar
            "2592": 1, // 1 × Шерсть / Wool Cloth
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge", "Duskwood", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн", "Сумеречный лес", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Подгород", "Танарис"],
    },
    // Строка Excel 90; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Silver Contact",
        name_ru: "Серебряный контакт",
        id: 4404,
        spell_id: 3973,
        required_skill: 90,
        orange_end: 110,
        yellow_end: 125,
        green_end: 140,
        gray_at: 140,
        materials: {
            "2842": 1, // 1 × Серебряный слиток / Silver Bar
        },
        output_quantity: 5,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge", "Duskwood", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн", "Сумеречный лес", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Подгород", "Танарис"],
    },
    // Строка Excel 91; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Flying Tiger Goggles",
        name_ru: "Очки летающего тигра",
        id: 4368,
        spell_id: 3934,
        required_skill: 100,
        orange_end: 130,
        yellow_end: 145,
        green_end: 160,
        gray_at: 160,
        materials: {
            "2318": 6, // 6 × Тонкая кожа / Light Leather
            "818": 2, // 2 × Тигровый глаз / Tigerseye
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge", "Duskwood", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн", "Сумеречный лес", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Подгород", "Танарис"],
    },
    // Строка Excel 92; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Practice Lock",
        name_ru: "Учебный замок",
        id: 6712,
        spell_id: 8334,
        required_skill: 100,
        orange_end: 115,
        yellow_end: 122,
        green_end: 130,
        gray_at: 130,
        materials: {
            "2841": 1, // 1 × Бронзовый слиток / Bronze Bar
            "4359": 2, // 2 × Горсть медных винтов / Handful of Copper Bolts
            "2880": 1, // 1 × Слабый плавень / Weak Flux
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge", "Duskwood", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн", "Сумеречный лес", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Подгород", "Танарис"],
    },
    // Строка Excel 93; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Large Copper Bomb",
        name_ru: "Большая медная бомба",
        id: 4370,
        spell_id: 3937,
        required_skill: 105,
        orange_end: 105,
        yellow_end: 130,
        green_end: 155,
        gray_at: 155,
        materials: {
            "2840": 3, // 3 × Медный слиток / Copper Bar
            "4364": 4, // 4 × Низкосортное взрывчатое вещество / Coarse Blasting Powder
            "4404": 1, // 1 × Серебряный контакт / Silver Contact
        },
        output_quantity: 3,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Duskwood", "Stormwind"],
        source_location_alliance_ru: ["Стальгорн", "Сумеречный лес", "Штормград"],
        source_location_horde_eng: ["Orgrimmar", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Оргриммар", "Подгород", "Танарис"],
    },
    // Строка Excel 94; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Bronze Tube",
        name_ru: "Бронзовая трубка",
        id: 4371,
        spell_id: 3938,
        required_skill: 105,
        orange_end: 105,
        yellow_end: 130,
        green_end: 155,
        gray_at: 155,
        materials: {
            "2841": 2, // 2 × Бронзовый слиток / Bronze Bar
            "2880": 1, // 1 × Слабый плавень / Weak Flux
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge", "Duskwood", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн", "Сумеречный лес", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Подгород", "Танарис"],
    },
    // Строка Excel 95; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Deadly Blunderbuss",
        name_ru: "Смертоносный мушкетон",
        id: 4369,
        spell_id: 3936,
        required_skill: 105,
        orange_end: 130,
        yellow_end: 142,
        green_end: 155,
        gray_at: 155,
        materials: {
            "4361": 2, // 2 × Медная труба / Copper Tube
            "4359": 4, // 4 × Горсть медных винтов / Handful of Copper Bolts
            "4399": 1, // 1 × Деревянный приклад / Wooden Stock
            "2319": 2, // 2 × Жесткая кожа / Medium Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge", "Duskwood", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн", "Сумеречный лес", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Подгород", "Танарис"],
    },
    // Строка Excel 96; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Standard Scope",
        name_ru: "Обычный прицел",
        id: 4406,
        spell_id: 3978,
        required_skill: 110,
        orange_end: 135,
        yellow_end: 147,
        green_end: 160,
        gray_at: 160,
        materials: {
            "4371": 1, // 1 × Бронзовая трубка / Bronze Tube
            "1206": 1, // 1 × Моховой агат / Moss Agate
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge", "Duskwood", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн", "Сумеречный лес", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Подгород", "Танарис"],
    },
    // Строка Excel 97; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Lovingly Crafted Boomstick",
        name_ru: "Любовно выделанный громобой",
        id: 4372,
        spell_id: 3939,
        required_skill: 120,
        orange_end: 145,
        yellow_end: 157,
        green_end: 170,
        gray_at: 170,
        materials: {
            "4371": 2, // 2 × Бронзовая трубка / Bronze Tube
            "4359": 2, // 2 × Горсть медных винтов / Handful of Copper Bolts
            "4400": 1, // 1 × Прочный приклад / Heavy Stock
            "1206": 3, // 3 × Моховой агат / Moss Agate
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Wetlands", "Thousand Needles"],
        source_location_alliance_ru: ["Болотина", "Тысяча Игл"],
        source_location_horde_eng: ["Thousand Needles"],
        source_location_horde_ru: ["Тысяча Игл"],
    },
    // Строка Excel 98; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Sandpaper",
        name_ru: "Наждачная бумага",
        id: 249432,
        spell_id: 1249634,
        required_skill: 120,
        orange_end: 130,
        yellow_end: 142,
        green_end: 155,
        gray_at: 155,
        materials: {
            "249425": 2, // 2 × Боксит / Bauxite
            "2996": 1, // 1 × Рулон льняной ткани / Bolt of Linen Cloth
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар"],
    },
    // Строка Excel 99; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Small Bronze Bomb",
        name_ru: "Небольшая бронзовая бомба",
        id: 4374,
        spell_id: 3941,
        required_skill: 120,
        orange_end: 120,
        yellow_end: 145,
        green_end: 170,
        gray_at: 170,
        materials: {
            "4364": 4, // 4 × Низкосортное взрывчатое вещество / Coarse Blasting Powder
            "2841": 2, // 2 × Бронзовый слиток / Bronze Bar
            "4404": 1, // 1 × Серебряный контакт / Silver Contact
            "2592": 1, // 1 × Шерсть / Wool Cloth
        },
        output_quantity: 2,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge", "Duskwood", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн", "Сумеречный лес", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Подгород", "Танарис"],
    },
    // Строка Excel 100; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Crafted Solid Shot",
        name_ru: "Твердый искусно изготовленный патрон",
        id: 8069,
        spell_id: 3947,
        required_skill: 125,
        orange_end: 125,
        yellow_end: 135,
        green_end: 145,
        gray_at: 145,
        materials: {
            "4377": 1, // 1 × Тяжелое взрывчатое вещество / Heavy Blasting Powder
            "2841": 1, // 1 × Бронзовый слиток / Bronze Bar
        },
        output_quantity: 200,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stormwind"],
        source_location_alliance_ru: ["Стальгорн", "Штормград"],
        source_location_horde_eng: ["Orgrimmar"],
        source_location_horde_ru: ["Оргриммар"],
    },
    // Строка Excel 101; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Whirring Bronze Gizmo",
        name_ru: "Трещащий бронзовый механизм",
        id: 4375,
        spell_id: 3942,
        required_skill: 125,
        orange_end: 125,
        yellow_end: 150,
        green_end: 175,
        gray_at: 175,
        materials: {
            "2841": 2, // 2 × Бронзовый слиток / Bronze Bar
            "2592": 1, // 1 × Шерсть / Wool Cloth
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge", "Duskwood", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн", "Сумеречный лес", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Подгород", "Танарис"],
    },
    // Строка Excel 102; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Heavy Blasting Powder",
        name_ru: "Тяжелое взрывчатое вещество",
        id: 4377,
        spell_id: 3945,
        required_skill: 125,
        orange_end: 125,
        yellow_end: 135,
        green_end: 145,
        gray_at: 145,
        materials: {
            "2838": 1, // 1 × Тяжелый камень / Heavy Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge", "Duskwood", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн", "Сумеречный лес", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Подгород", "Танарис"],
    },
    // Строка Excel 103; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Heavy Dynamite",
        name_ru: "Тяжелый динамит",
        id: 4378,
        spell_id: 3946,
        required_skill: 125,
        orange_end: 125,
        yellow_end: 135,
        green_end: 145,
        gray_at: 145,
        materials: {
            "4377": 2, // 2 × Тяжелое взрывчатое вещество / Heavy Blasting Powder
            "2592": 1, // 1 × Шерсть / Wool Cloth
        },
        output_quantity: 3,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge", "Duskwood", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн", "Сумеречный лес", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Подгород", "Танарис"],
    },
    // Строка Excel 104; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Gnomish Universal Remote",
        name_ru: "Универсальный гномий пульт управления",
        id: 7506,
        spell_id: 9269,
        required_skill: 125,
        orange_end: 150,
        yellow_end: 162,
        green_end: 175,
        gray_at: 175,
        materials: {
            "2841": 6, // 6 × Бронзовый слиток / Bronze Bar
            "4375": 1, // 1 × Трещащий бронзовый механизм / Whirring Bronze Gizmo
            "814": 2, // 2 × Бурдюк с маслом / Flask of Oil
            "818": 1, // 1 × Тигровый глаз / Tigerseye
            "774": 1, // 1 × Малахит / Malachite
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Ironforge", "Thousand Needles"],
        source_location_alliance_ru: ["Стальгорн", "Тысяча Игл"],
        source_location_horde_eng: ["Thousand Needles"],
        source_location_horde_ru: ["Тысяча Игл"],
    },
    // Строка Excel 105; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Silver-plated Shotgun",
        name_ru: "Посеребренный дробовик",
        id: 4379,
        spell_id: 3949,
        required_skill: 130,
        orange_end: 155,
        yellow_end: 167,
        green_end: 180,
        gray_at: 180,
        materials: {
            "4371": 2, // 2 × Бронзовая трубка / Bronze Tube
            "4375": 2, // 2 × Трещащий бронзовый механизм / Whirring Bronze Gizmo
            "4400": 1, // 1 × Прочный приклад / Heavy Stock
            "2842": 3, // 3 × Серебряный слиток / Silver Bar
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge", "Duskwood", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн", "Сумеречный лес", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Подгород", "Танарис"],
    },
    // Строка Excel 106; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Ornate Spyglass",
        name_ru: "Украшенная подзорная труба",
        id: 5507,
        spell_id: 6458,
        required_skill: 135,
        orange_end: 160,
        yellow_end: 172,
        green_end: 185,
        gray_at: 185,
        materials: {
            "4371": 2, // 2 × Бронзовая трубка / Bronze Tube
            "4375": 2, // 2 × Трещащий бронзовый механизм / Whirring Bronze Gizmo
            "4363": 1, // 1 × Медный регулятор / Copper Modulator
            "1206": 1, // 1 × Моховой агат / Moss Agate
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge", "Duskwood", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн", "Сумеречный лес", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Подгород", "Танарис"],
    },
    // Строка Excel 107; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Big Bronze Bomb",
        name_ru: "Большая бронзовая бомба",
        id: 4380,
        spell_id: 3950,
        required_skill: 140,
        orange_end: 140,
        yellow_end: 165,
        green_end: 190,
        gray_at: 190,
        materials: {
            "4377": 2, // 2 × Тяжелое взрывчатое вещество / Heavy Blasting Powder
            "2841": 3, // 3 × Бронзовый слиток / Bronze Bar
            "4404": 1, // 1 × Серебряный контакт / Silver Contact
        },
        output_quantity: 3,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge", "Duskwood", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн", "Сумеречный лес", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Подгород", "Танарис"],
    },
    // Строка Excel 108; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "engineering",
        name_eng: "Minor Recombobulator",
        name_ru: "Малый атомарный перенаправлятор",
        id: 4381,
        spell_id: 3952,
        required_skill: 140,
        orange_end: 165,
        yellow_end: 177,
        green_end: 190,
        gray_at: 190,
        materials: {
            "4371": 1, // 1 × Бронзовая трубка / Bronze Tube
            "4375": 2, // 2 × Трещащий бронзовый механизм / Whirring Bronze Gizmo
            "2319": 2, // 2 × Жесткая кожа / Medium Leather
            "1206": 1, // 1 × Моховой агат / Moss Agate
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Wetlands", "Dun Morogh", "The Barrens"],
        source_location_alliance_ru: ["Болотина", "Дун Морог", "Степи"],
        source_location_horde_eng: ["The Barrens"],
        source_location_horde_ru: ["Степи"],
    },
    // Строка Excel 109; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Bronze Framework",
        name_ru: "Бронзовый каркас",
        id: 4382,
        spell_id: 3953,
        required_skill: 145,
        orange_end: 145,
        yellow_end: 170,
        green_end: 195,
        gray_at: 195,
        materials: {
            "2841": 2, // 2 × Бронзовый слиток / Bronze Bar
            "2319": 1, // 1 × Жесткая кожа / Medium Leather
            "2592": 1, // 1 × Шерсть / Wool Cloth
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge", "Duskwood", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн", "Сумеречный лес", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Подгород", "Танарис"],
    },
    // Строка Excel 110; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Aquadynamic Fish Attractor",
        name_ru: "Аквадинамический магнит для рыбы",
        id: 6533,
        spell_id: 9271,
        required_skill: 150,
        orange_end: 150,
        yellow_end: 160,
        green_end: 170,
        gray_at: 170,
        materials: {
            "2841": 2, // 2 × Бронзовый слиток / Bronze Bar
            "6530": 1, // 1 × Выползки / Nightcrawlers
            "4364": 1, // 1 × Низкосортное взрывчатое вещество / Coarse Blasting Powder
        },
        output_quantity: 3,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge", "Duskwood", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн", "Сумеречный лес", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Подгород", "Танарис"],
    },
    // Строка Excel 111; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Explosive Sheep",
        name_ru: "Взрывоопасная овца",
        id: 4384,
        spell_id: 3955,
        required_skill: 150,
        orange_end: 175,
        yellow_end: 187,
        green_end: 200,
        gray_at: 200,
        materials: {
            "4382": 1, // 1 × Бронзовый каркас / Bronze Framework
            "4375": 1, // 1 × Трещащий бронзовый механизм / Whirring Bronze Gizmo
            "4377": 2, // 2 × Тяжелое взрывчатое вещество / Heavy Blasting Powder
            "2592": 2, // 2 × Шерсть / Wool Cloth
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge", "Duskwood", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн", "Сумеречный лес", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Подгород", "Танарис"],
    },
    // Строка Excel 112; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "engineering",
        name_eng: "Blue Firework",
        name_ru: "Голубая петарда",
        id: 9312,
        spell_id: 23067,
        required_skill: 150,
        orange_end: 150,
        yellow_end: 162,
        green_end: 175,
        gray_at: 175,
        materials: {
            "4377": 1, // 1 × Тяжелое взрывчатое вещество / Heavy Blasting Powder
            "4234": 1, // 1 × Толстая кожа / Heavy Leather
        },
        output_quantity: 3,
        source: "Recipe",
        source_location_alliance_eng: ["Ironforge", "Stormwind"],
        source_location_alliance_ru: ["Стальгорн", "Штормград"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 113; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "engineering",
        name_eng: "Green Firework",
        name_ru: "Зеленая петарда",
        id: 9313,
        spell_id: 23068,
        required_skill: 150,
        orange_end: 150,
        yellow_end: 162,
        green_end: 175,
        gray_at: 175,
        materials: {
            "4377": 1, // 1 × Тяжелое взрывчатое вещество / Heavy Blasting Powder
            "4234": 1, // 1 × Толстая кожа / Heavy Leather
        },
        output_quantity: 3,
        source: "Recipe",
        source_location_alliance_eng: ["The Barrens", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Степи", "Тернистая долина"],
        source_location_horde_eng: ["The Barrens", "Stranglethorn Vale"],
        source_location_horde_ru: ["Степи", "Тернистая долина"],
    },
    // Строка Excel 114; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Green Tinted Goggles",
        name_ru: "Зеленые тонированные очки",
        id: 4385,
        spell_id: 3956,
        required_skill: 150,
        orange_end: 175,
        yellow_end: 187,
        green_end: 200,
        gray_at: 200,
        materials: {
            "2319": 4, // 4 × Жесткая кожа / Medium Leather
            "1206": 2, // 2 × Моховой агат / Moss Agate
            "4368": 1, // 1 × Очки летающего тигра / Flying Tiger Goggles
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge", "Duskwood", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн", "Сумеречный лес", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Подгород", "Танарис"],
    },
    // Строка Excel 115; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Gold Power Core",
        name_ru: "Золотое силовое ядро",
        id: 10558,
        spell_id: 12584,
        required_skill: 150,
        orange_end: 150,
        yellow_end: 170,
        green_end: 190,
        gray_at: 190,
        materials: {
            "3577": 1, // 1 × Золотой слиток / Gold Bar
        },
        output_quantity: 3,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge", "Duskwood", "Stormwind"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн", "Сумеречный лес", "Штормград"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Undercity", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Подгород", "Танарис"],
    },
    // Строка Excel 116; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Red Firework",
        name_ru: "Красная петарда",
        id: 9318,
        spell_id: 23066,
        required_skill: 150,
        orange_end: 150,
        yellow_end: 162,
        green_end: 175,
        gray_at: 175,
        materials: {
            "4377": 1, // 1 × Тяжелое взрывчатое вещество / Heavy Blasting Powder
            "4234": 1, // 1 × Толстая кожа / Heavy Leather
        },
        output_quantity: 3,
        source: "Recipe",
        source_location_alliance_eng: [],
        source_location_alliance_ru: [],
        source_location_horde_eng: ["Orgrimmar"],
        source_location_horde_ru: ["Оргриммар"],
    },
    // Строка Excel 117; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "engineering",
        name_eng: "Ice Deflector",
        name_ru: "Ледяной отражатель",
        id: 4386,
        spell_id: 3957,
        required_skill: 155,
        orange_end: 175,
        yellow_end: 185,
        green_end: 195,
        gray_at: 195,
        materials: {
            "4375": 1, // 1 × Трещащий бронзовый механизм / Whirring Bronze Gizmo
            "3829": 1, // 1 × Масло льда / Frost Oil
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Alterac Mountains", "Desolace"],
        source_location_alliance_ru: ["Альтеракские горы", "Пустоши"],
        source_location_horde_eng: ["Alterac Mountains", "Desolace"],
        source_location_horde_ru: ["Альтеракские горы", "Пустоши"],
    },
    // Строка Excel 118; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Iron Strut",
        name_ru: "Железная балка",
        id: 4387,
        spell_id: 3958,
        required_skill: 160,
        orange_end: 160,
        yellow_end: 170,
        green_end: 180,
        gray_at: 180,
        materials: {
            "3575": 2, // 2 × Железный слиток / Iron Bar
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Танарис"],
    },
    // Строка Excel 119; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "engineering",
        name_eng: "Goblin Jumper Cables",
        name_ru: "Гоблинский кабельный дефибриллятор",
        id: 7148,
        spell_id: 9273,
        required_skill: 165,
        orange_end: 160,
        yellow_end: 180,
        green_end: 200,
        gray_at: 200,
        materials: {
            "3575": 6, // 6 × Железный слиток / Iron Bar
            "4375": 2, // 2 × Трещащий бронзовый механизм / Whirring Bronze Gizmo
            "814": 2, // 2 × Бурдюк с маслом / Flask of Oil
            "4306": 2, // 2 × Шелковый материал / Silk Cloth
            "1210": 2, // 2 × Камень теней / Shadowgem
            "7191": 1, // 1 × Кабельная система с плавкими предохранителями / Fused Wiring
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stonetalon Mountains", "Hillsbrad Foothills", "Desolace", "Duskwood"],
        source_location_alliance_ru: ["Когтистые горы", "Предгорья Хилсбрада", "Пустоши", "Сумеречный лес"],
        source_location_horde_eng: ["Stonetalon Mountains", "Hillsbrad Foothills", "Desolace", "Duskwood"],
        source_location_horde_ru: ["Когтистые горы", "Предгорья Хилсбрада", "Пустоши", "Сумеречный лес"],
    },
    // Строка Excel 120; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Gyrochronatom",
        name_ru: "Гирохронатом",
        id: 4389,
        spell_id: 3961,
        required_skill: 170,
        orange_end: 170,
        yellow_end: 190,
        green_end: 210,
        gray_at: 210,
        materials: {
            "3575": 1, // 1 × Железный слиток / Iron Bar
            "10558": 1, // 1 × Золотое силовое ядро / Gold Power Core
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Танарис"],
    },
    // Строка Excel 121; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Iron Grenade",
        name_ru: "Железная граната",
        id: 4390,
        spell_id: 3962,
        required_skill: 175,
        orange_end: 175,
        yellow_end: 195,
        green_end: 215,
        gray_at: 215,
        materials: {
            "3575": 1, // 1 × Железный слиток / Iron Bar
            "4377": 1, // 1 × Тяжелое взрывчатое вещество / Heavy Blasting Powder
            "4306": 1, // 1 × Шелковый материал / Silk Cloth
        },
        output_quantity: 3,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Танарис"],
    },
    // Строка Excel 122; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Solid Dynamite",
        name_ru: "Плотный динамит",
        id: 10507,
        spell_id: 12586,
        required_skill: 175,
        orange_end: 175,
        yellow_end: 185,
        green_end: 195,
        gray_at: 195,
        materials: {
            "10505": 1, // 1 × Твердое взрывчатое вещество / Solid Blasting Powder
            "4306": 1, // 1 × Шелковый материал / Silk Cloth
        },
        output_quantity: 2,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Танарис"],
    },
    // Строка Excel 123; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Compact Harvest Reaper Kit",
        name_ru: "Сборный компактный уборочный голем",
        id: 4391,
        spell_id: 3963,
        required_skill: 175,
        orange_end: 175,
        yellow_end: 195,
        green_end: 215,
        gray_at: 215,
        materials: {
            "4387": 2, // 2 × Железная балка / Iron Strut
            "4382": 1, // 1 × Бронзовый каркас / Bronze Framework
            "4389": 2, // 2 × Гирохронатом / Gyrochronatom
            "4234": 4, // 4 × Толстая кожа / Heavy Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Танарис"],
    },
    // Строка Excel 124; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Solid Blasting Powder",
        name_ru: "Твердое взрывчатое вещество",
        id: 10505,
        spell_id: 12585,
        required_skill: 175,
        orange_end: 175,
        yellow_end: 185,
        green_end: 195,
        gray_at: 195,
        materials: {
            "7912": 2, // 2 × Твердый камень / Solid Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Танарис"],
    },
    // Строка Excel 125; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Gyromatic Micro-Adjustor",
        name_ru: "Шлицевой гироинструмент",
        id: 10498,
        spell_id: 12590,
        required_skill: 175,
        orange_end: 175,
        yellow_end: 195,
        green_end: 215,
        gray_at: 215,
        materials: {
            "3859": 4, // 4 × Стальной слиток / Steel Bar
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Танарис"],
    },
    // Строка Excel 126; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "engineering",
        name_eng: "Accurate Scope",
        name_ru: "Точный прицел",
        id: 4407,
        spell_id: 3979,
        required_skill: 180,
        orange_end: 200,
        yellow_end: 210,
        green_end: 220,
        gray_at: 220,
        materials: {
            "4371": 1, // 1 × Бронзовая трубка / Bronze Tube
            "1529": 1, // 1 × Нефрит / Jade
            "3864": 1, // 1 × Цитрин / Citrine
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Desolace", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Пустоши", "Тернистая долина"],
        source_location_horde_eng: ["Desolace", "Stranglethorn Vale"],
        source_location_horde_ru: ["Пустоши", "Тернистая долина"],
    },
    // Строка Excel 127; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Advanced Target Dummy",
        name_ru: "Усовершенствованный манекен-мишень",
        id: 4392,
        spell_id: 3965,
        required_skill: 185,
        orange_end: 185,
        yellow_end: 205,
        green_end: 225,
        gray_at: 225,
        materials: {
            "4387": 1, // 1 × Железная балка / Iron Strut
            "4382": 1, // 1 × Бронзовый каркас / Bronze Framework
            "4389": 1, // 1 × Гирохронатом / Gyrochronatom
            "4234": 4, // 4 × Толстая кожа / Heavy Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Танарис"],
    },
    // Строка Excel 128; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Big Iron Bomb",
        name_ru: "Большая железная бомба",
        id: 4394,
        spell_id: 3967,
        required_skill: 190,
        orange_end: 190,
        yellow_end: 210,
        green_end: 230,
        gray_at: 230,
        materials: {
            "3575": 3, // 3 × Железный слиток / Iron Bar
            "4377": 3, // 3 × Тяжелое взрывчатое вещество / Heavy Blasting Powder
            "4404": 1, // 1 × Серебряный контакт / Silver Contact
        },
        output_quantity: 2,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Танарис"],
    },
    // Строка Excel 129; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Mithril Tube",
        name_ru: "Мифриловая труба",
        id: 10559,
        spell_id: 12589,
        required_skill: 195,
        orange_end: 195,
        yellow_end: 215,
        green_end: 235,
        gray_at: 235,
        materials: {
            "3860": 3, // 3 × Мифриловый слиток / Mithril Bar
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Танарис"],
    },
    // Строка Excel 130; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Mechanical Repair Kit",
        name_ru: "Автоматический ремонтный набор",
        id: 11590,
        spell_id: 15255,
        required_skill: 200,
        orange_end: 200,
        yellow_end: 220,
        green_end: 240,
        gray_at: 240,
        materials: {
            "3860": 1, // 1 × Мифриловый слиток / Mithril Bar
            "4338": 1, // 1 × Магическая ткань / Mageweave Cloth
            "10505": 1, // 1 × Твердое взрывчатое вещество / Solid Blasting Powder
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Танарис"],
    },
    // Строка Excel 131; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "engineering",
        name_eng: "EZ-Thro Dynamite II",
        name_ru: "Динамит \"Pro-100-брос II\"",
        id: 18588,
        spell_id: 23069,
        required_skill: 200,
        orange_end: 200,
        yellow_end: 210,
        green_end: 220,
        gray_at: 220,
        materials: {
            "10505": 1, // 1 × Твердое взрывчатое вещество / Solid Blasting Powder
            "4306": 1, // 1 × Шелковый материал / Silk Cloth
            "260801": 1, // 1 × Огнеупорный взрыватель "Pro-100-брос" / EZ-Thro Fireproof Fuse
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Riverglades", "Tanaris"],
        source_location_alliance_ru: ["Лесоречье", "Танарис"],
        source_location_horde_eng: ["Riverglades", "Tanaris"],
        source_location_horde_ru: ["Лесоречье", "Танарис"],
    },
    // Строка Excel 132; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "engineering",
        name_eng: "Gnomish Cloaking Device",
        name_ru: "Маскировочный механизм гномов",
        id: 4397,
        spell_id: 3971,
        required_skill: 200,
        orange_end: 220,
        yellow_end: 230,
        green_end: 240,
        gray_at: 240,
        materials: {
            "4389": 4, // 4 × Гирохронатом / Gyrochronatom
            "1529": 2, // 2 × Нефрит / Jade
            "1705": 2, // 2 × Малый лунный камень / Lesser Moonstone
            "3864": 2, // 2 × Цитрин / Citrine
            "7191": 1, // 1 × Кабельная система с плавкими предохранителями / Fused Wiring
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Alterac Mountains"],
        source_location_alliance_ru: ["Альтеракские горы"],
        source_location_horde_eng: ["Alterac Mountains"],
        source_location_horde_ru: ["Альтеракские горы"],
    },
    // Строка Excel 133; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "engineering",
        name_eng: "Mechanical Dragonling",
        name_ru: "Механический дракончик",
        id: 4396,
        spell_id: 3969,
        required_skill: 200,
        orange_end: 220,
        yellow_end: 230,
        green_end: 240,
        gray_at: 240,
        materials: {
            "4382": 1, // 1 × Бронзовый каркас / Bronze Framework
            "4387": 4, // 4 × Железная балка / Iron Strut
            "4389": 4, // 4 × Гирохронатом / Gyrochronatom
            "3864": 2, // 2 × Цитрин / Citrine
            "7191": 1, // 1 × Кабельная система с плавкими предохранителями / Fused Wiring
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stranglethorn Vale"],
        source_location_alliance_ru: ["Тернистая долина"],
        source_location_horde_eng: ["Stranglethorn Vale"],
        source_location_horde_ru: ["Тернистая долина"],
    },
    // Строка Excel 134; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Unstable Trigger",
        name_ru: "Нестабильное пусковое устройство",
        id: 10560,
        spell_id: 12591,
        required_skill: 200,
        orange_end: 200,
        yellow_end: 220,
        green_end: 240,
        gray_at: 240,
        materials: {
            "3860": 1, // 1 × Мифриловый слиток / Mithril Bar
            "4338": 1, // 1 × Магическая ткань / Mageweave Cloth
            "10505": 1, // 1 × Твердое взрывчатое вещество / Solid Blasting Powder
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Танарис"],
    },
    // Строка Excel 135; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Mithril Blunderbuss",
        name_ru: "Мифриловый мушкетон",
        id: 10508,
        spell_id: 12595,
        required_skill: 205,
        orange_end: 225,
        yellow_end: 235,
        green_end: 245,
        gray_at: 245,
        materials: {
            "10559": 1, // 1 × Мифриловая труба / Mithril Tube
            "10560": 1, // 1 × Нестабильное пусковое устройство / Unstable Trigger
            "4400": 1, // 1 × Прочный приклад / Heavy Stock
            "3860": 4, // 4 × Мифриловый слиток / Mithril Bar
            "7068": 2, // 2 × Первородный огонь / Elemental Fire
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Танарис"],
    },
    // Строка Excel 136; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Fire Goggles",
        name_ru: "Огненные очки",
        id: 10500,
        spell_id: 12594,
        required_skill: 205,
        orange_end: 225,
        yellow_end: 235,
        green_end: 245,
        gray_at: 245,
        materials: {
            "4385": 1, // 1 × Зеленые тонированные очки / Green Tinted Goggles
            "3864": 2, // 2 × Цитрин / Citrine
            "7068": 2, // 2 × Первородный огонь / Elemental Fire
            "4234": 4, // 4 × Толстая кожа / Heavy Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Танарис"],
    },
    // Строка Excel 137; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Hi-Impact Mithril Slugs",
        name_ru: "Бронебойные мифриловые пули",
        id: 10512,
        spell_id: 12596,
        required_skill: 210,
        orange_end: 210,
        yellow_end: 230,
        green_end: 250,
        gray_at: 250,
        materials: {
            "3860": 1, // 1 × Мифриловый слиток / Mithril Bar
            "10505": 1, // 1 × Твердое взрывчатое вещество / Solid Blasting Powder
        },
        output_quantity: 200,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Танарис"],
    },
    // Строка Excel 138; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "engineering",
        name_eng: "Deadly Scope",
        name_ru: "Смертоносный прицел",
        id: 10546,
        spell_id: 12597,
        required_skill: 210,
        orange_end: 230,
        yellow_end: 240,
        green_end: 250,
        gray_at: 250,
        materials: {
            "10559": 1, // 1 × Мифриловая труба / Mithril Tube
            "7909": 2, // 2 × Аквамарин / Aquamarine
            "4304": 2, // 2 × Плотная кожа / Thick Leather
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Burning Steppes", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Пылающие степи", "Тернистая долина"],
        source_location_horde_eng: ["Burning Steppes", "Stranglethorn Vale"],
        source_location_horde_ru: ["Пылающие степи", "Тернистая долина"],
    },
    // Строка Excel 139; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Mithril Casing",
        name_ru: "Мифриловая обшивка",
        id: 10561,
        spell_id: 12599,
        required_skill: 215,
        orange_end: 215,
        yellow_end: 235,
        green_end: 255,
        gray_at: 255,
        materials: {
            "3860": 3, // 3 × Мифриловый слиток / Mithril Bar
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Танарис"],
    },
    // Строка Excel 140; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Mithril Frag Bomb",
        name_ru: "Мифриловая осколочная бомба",
        id: 10514,
        spell_id: 12603,
        required_skill: 215,
        orange_end: 215,
        yellow_end: 235,
        green_end: 255,
        gray_at: 255,
        materials: {
            "10561": 1, // 1 × Мифриловая обшивка / Mithril Casing
            "10560": 1, // 1 × Нестабильное пусковое устройство / Unstable Trigger
            "10505": 1, // 1 × Твердое взрывчатое вещество / Solid Blasting Powder
        },
        output_quantity: 3,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal", "Ironforge"],
        source_location_alliance_ru: ["Гора Хиджал", "Стальгорн"],
        source_location_horde_eng: ["Mount Hyjal", "Orgrimmar", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Оргриммар", "Танарис"],
    },
    // Строка Excel 141; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Rose Colored Goggles",
        name_ru: "Розовые очки",
        id: 10503,
        spell_id: 12618,
        required_skill: 230,
        orange_end: 250,
        yellow_end: 260,
        green_end: 270,
        gray_at: 270,
        materials: {
            "4304": 6, // 6 × Плотная кожа / Thick Leather
            "7910": 2, // 2 × Звездный рубин / Star Ruby
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal"],
        source_location_alliance_ru: ["Гора Хиджал"],
        source_location_horde_eng: ["Mount Hyjal", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Танарис"],
    },
    // Строка Excel 142; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "engineering",
        name_eng: "Deepdive Helmet",
        name_ru: "Шлем ныряльщика",
        id: 10506,
        spell_id: 12617,
        required_skill: 230,
        orange_end: 250,
        yellow_end: 260,
        green_end: 270,
        gray_at: 270,
        materials: {
            "3860": 8, // 8 × Мифриловый слиток / Mithril Bar
            "10561": 1, // 1 × Мифриловая обшивка / Mithril Casing
            "6037": 1, // 1 × Слиток истинного серебра / Truesilver Bar
            "818": 4, // 4 × Тигровый глаз / Tigerseye
            "774": 4, // 4 × Малахит / Malachite
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Azshara"],
        source_location_alliance_ru: ["Азшара"],
        source_location_horde_eng: ["Azshara"],
        source_location_horde_ru: ["Азшара"],
    },
    // Строка Excel 143; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Hi-Explosive Bomb",
        name_ru: "Фугасная бомба",
        id: 10562,
        spell_id: 12619,
        required_skill: 235,
        orange_end: 235,
        yellow_end: 255,
        green_end: 275,
        gray_at: 275,
        materials: {
            "10561": 2, // 2 × Мифриловая обшивка / Mithril Casing
            "10560": 1, // 1 × Нестабильное пусковое устройство / Unstable Trigger
            "10505": 2, // 2 × Твердое взрывчатое вещество / Solid Blasting Powder
        },
        output_quantity: 4,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal"],
        source_location_alliance_ru: ["Гора Хиджал"],
        source_location_horde_eng: ["Mount Hyjal", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Танарис"],
    },
    // Строка Excel 144; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Green Lens",
        name_ru: "Зеленая линза",
        id: 10504,
        spell_id: 12622,
        required_skill: 245,
        orange_end: 265,
        yellow_end: 275,
        green_end: 285,
        gray_at: 285,
        materials: {
            "4304": 8, // 8 × Плотная кожа / Thick Leather
            "1529": 3, // 3 × Нефрит / Jade
            "7909": 3, // 3 × Аквамарин / Aquamarine
            "10286": 2, // 2 × Сердце дикой природы / Heart of the Wild
            "8153": 2, // 2 × Дикая лоза / Wildvine
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal"],
        source_location_alliance_ru: ["Гора Хиджал"],
        source_location_horde_eng: ["Mount Hyjal", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Танарис"],
    },
    // Строка Excel 145; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Mithril Gyro-Shot",
        name_ru: "Мифриловый гиро-патрон",
        id: 10513,
        spell_id: 12621,
        required_skill: 245,
        orange_end: 245,
        yellow_end: 265,
        green_end: 285,
        gray_at: 285,
        materials: {
            "3860": 2, // 2 × Мифриловый слиток / Mithril Bar
            "10505": 2, // 2 × Твердое взрывчатое вещество / Solid Blasting Powder
        },
        output_quantity: 200,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal"],
        source_location_alliance_ru: ["Гора Хиджал"],
        source_location_horde_eng: ["Mount Hyjal", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Танарис"],
    },
    // Строка Excel 146; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Dense Blasting Powder",
        name_ru: "Концентрированное взрывчатое вещество",
        id: 15992,
        spell_id: 19788,
        required_skill: 250,
        orange_end: 250,
        yellow_end: 255,
        green_end: 260,
        gray_at: 260,
        materials: {
            "12365": 2, // 2 × Массивный камень / Dense Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal"],
        source_location_alliance_ru: ["Гора Хиджал"],
        source_location_horde_eng: ["Mount Hyjal", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Танарис"],
    },
    // Строка Excel 147; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Dense Dynamite",
        name_ru: "Концентрированный динамит",
        id: 18641,
        spell_id: 23070,
        required_skill: 250,
        orange_end: 250,
        yellow_end: 260,
        green_end: 270,
        gray_at: 270,
        materials: {
            "15992": 2, // 2 × Концентрированное взрывчатое вещество / Dense Blasting Powder
            "14047": 3, // 3 × Рунная ткань / Runecloth
        },
        output_quantity: 2,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal"],
        source_location_alliance_ru: ["Гора Хиджал"],
        source_location_horde_eng: ["Mount Hyjal", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Танарис"],
    },
    // Строка Excel 148; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "engineering",
        name_eng: "Mithril Mechanical Dragonling",
        name_ru: "Мифриловый механический дракончик",
        id: 10576,
        spell_id: 12624,
        required_skill: 250,
        orange_end: 270,
        yellow_end: 280,
        green_end: 290,
        gray_at: 290,
        materials: {
            "3860": 14, // 14 × Мифриловый слиток / Mithril Bar
            "7077": 4, // 4 × Сердце огня / Heart of Fire
            "6037": 4, // 4 × Слиток истинного серебра / Truesilver Bar
            "9060": 2, // 2 × Инкрустированный мифриловый цилиндр / Inlaid Mithril Cylinder
            "9061": 2, // 2 × Гоблинское ракетное топливо / Goblin Rocket Fuel
            "7910": 2, // 2 × Звездный рубин / Star Ruby
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["The Hinterlands"],
        source_location_alliance_ru: ["Внутренние земли"],
        source_location_horde_eng: ["The Hinterlands"],
        source_location_horde_ru: ["Внутренние земли"],
    },
    // Строка Excel 149; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "engineering",
        name_eng: "Snake Burst Firework",
        name_ru: "Петарда \"Змеиное жало\"",
        id: 19026,
        spell_id: 23507,
        required_skill: 250,
        orange_end: 250,
        yellow_end: 260,
        green_end: 270,
        gray_at: 270,
        materials: {
            "15992": 2, // 2 × Концентрированное взрывчатое вещество / Dense Blasting Powder
            "14047": 2, // 2 × Рунная ткань / Runecloth
            "8150": 1, // 1 × Глубокоскальная соль / Deeprock Salt
        },
        output_quantity: 4,
        source: "Recipe",
        source_location_alliance_eng: ["Feralas"],
        source_location_alliance_ru: ["Фералас"],
        source_location_horde_eng: ["Feralas"],
        source_location_horde_ru: ["Фералас"],
    },
    // Строка Excel 150; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Salt Shaker",
        name_ru: "Солонка",
        id: 15846,
        spell_id: 19567,
        required_skill: 250,
        orange_end: 270,
        yellow_end: 280,
        green_end: 290,
        gray_at: 290,
        materials: {
            "10561": 1, // 1 × Мифриловая обшивка / Mithril Casing
            "12359": 6, // 6 × Ториевый слиток / Thorium Bar
            "10558": 1, // 1 × Золотое силовое ядро / Gold Power Core
            "10560": 4, // 4 × Нестабильное пусковое устройство / Unstable Trigger
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Mount Hyjal"],
        source_location_alliance_ru: ["Гора Хиджал"],
        source_location_horde_eng: ["Mount Hyjal", "Tanaris"],
        source_location_horde_ru: ["Гора Хиджал", "Танарис"],
    },
    // Строка Excel 151; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "engineering",
        name_eng: "Gyrofreeze Ice Reflector",
        name_ru: "Гирозамораживающий ледяной отражатель",
        id: 18634,
        spell_id: 23077,
        required_skill: 260,
        orange_end: 280,
        yellow_end: 290,
        green_end: 300,
        gray_at: 300,
        materials: {
            "15994": 6, // 6 × Ториевое устройство / Thorium Widget
            "18631": 2, // 2 × Преобразователь истинного серебра / Truesilver Transformer
            "12361": 2, // 2 × Синий сапфир / Blue Sapphire
            "7078": 4, // 4 × Субстанция Огня / Essence of Fire
            "3829": 2, // 2 × Масло льда / Frost Oil
            "13467": 4, // 4 × Ледяной зев / Icecap
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Winterspring"],
        source_location_alliance_ru: ["Зимние Ключи"],
        source_location_horde_eng: ["Winterspring"],
        source_location_horde_ru: ["Зимние Ключи"],
    },
    // Строка Excel 152; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "engineering",
        name_eng: "Truesilver Transformer",
        name_ru: "Преобразователь истинного серебра",
        id: 18631,
        spell_id: 23071,
        required_skill: 260,
        orange_end: 270,
        yellow_end: 275,
        green_end: 280,
        gray_at: 280,
        materials: {
            "6037": 2, // 2 × Слиток истинного серебра / Truesilver Bar
            "7067": 2, // 2 × Первородная земля / Elemental Earth
            "7069": 1, // 1 × Первородный воздух / Elemental Air
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stranglethorn Vale"],
        source_location_alliance_ru: ["Тернистая долина"],
        source_location_horde_eng: ["Stranglethorn Vale"],
        source_location_horde_ru: ["Тернистая долина"],
    },
    // Строка Excel 153; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Thorium Grenade",
        name_ru: "Ториевая граната",
        id: 15993,
        spell_id: 19790,
        required_skill: 260,
        orange_end: 280,
        yellow_end: 290,
        green_end: 300,
        gray_at: 300,
        materials: {
            "15994": 1, // 1 × Ториевое устройство / Thorium Widget
            "12359": 3, // 3 × Ториевый слиток / Thorium Bar
            "15992": 3, // 3 × Концентрированное взрывчатое вещество / Dense Blasting Powder
            "14047": 3, // 3 × Рунная ткань / Runecloth
        },
        output_quantity: 3,
        source: "Teacher",
        source_methods: ["Teacher", "Recipe"],
        source_location_alliance_eng: ["Tanaris", "Ironforge"],
        source_location_alliance_ru: ["Танарис", "Стальгорн"],
        source_location_horde_eng: ["Tanaris", "Orgrimmar"],
        source_location_horde_ru: ["Танарис", "Оргриммар"],
    },
    // Строка Excel 154; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Thorium Widget",
        name_ru: "Ториевое устройство",
        id: 15994,
        spell_id: 19791,
        required_skill: 260,
        orange_end: 280,
        yellow_end: 290,
        green_end: 300,
        gray_at: 300,
        materials: {
            "12359": 3, // 3 × Ториевый слиток / Thorium Bar
            "14047": 1, // 1 × Рунная ткань / Runecloth
        },
        output_quantity: 1,
        source: "Teacher",
        source_methods: ["Teacher", "Recipe"],
        source_location_alliance_eng: ["Tanaris", "Ironforge"],
        source_location_alliance_ru: ["Танарис", "Стальгорн"],
        source_location_horde_eng: ["Tanaris", "Orgrimmar"],
        source_location_horde_ru: ["Танарис", "Оргриммар"],
    },
    // Строка Excel 155; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "engineering",
        name_eng: "Masterwork Target Dummy",
        name_ru: "Манекен-мишень искусной работы",
        id: 16023,
        spell_id: 19814,
        required_skill: 275,
        orange_end: 295,
        yellow_end: 305,
        green_end: 315,
        gray_at: 315,
        materials: {
            "10561": 1, // 1 × Мифриловая обшивка / Mithril Casing
            "16000": 1, // 1 × Ториевая труба / Thorium Tube
            "15994": 2, // 2 × Ториевое устройство / Thorium Widget
            "6037": 1, // 1 × Слиток истинного серебра / Truesilver Bar
            "8170": 2, // 2 × Грубая кожа / Rugged Leather
            "14047": 4, // 4 × Рунная ткань / Runecloth
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Winterspring", "Riverglades"],
        source_location_alliance_ru: ["Зимние Ключи", "Лесоречье"],
        source_location_horde_eng: ["Winterspring", "Riverglades"],
        source_location_horde_ru: ["Зимние Ключи", "Лесоречье"],
    },
    // Строка Excel 156; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "engineering",
        name_eng: "Powerful Seaforium Charge",
        name_ru: "Мощный сефориевый заряд",
        id: 18594,
        spell_id: 23080,
        required_skill: 275,
        orange_end: 275,
        yellow_end: 285,
        green_end: 295,
        gray_at: 295,
        materials: {
            "15994": 2, // 2 × Ториевое устройство / Thorium Widget
            "15992": 3, // 3 × Концентрированное взрывчатое вещество / Dense Blasting Powder
            "8170": 2, // 2 × Грубая кожа / Rugged Leather
            "159": 1, // 1 × Освежающая ключевая вода / Refreshing Spring Water
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Winterspring"],
        source_location_alliance_ru: ["Зимние Ключи"],
        source_location_horde_eng: ["Winterspring"],
        source_location_horde_ru: ["Зимние Ключи"],
    },
    // Строка Excel 157; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "engineering",
        name_eng: "Thorium Tube",
        name_ru: "Ториевая труба",
        id: 16000,
        spell_id: 19795,
        required_skill: 275,
        orange_end: 295,
        yellow_end: 305,
        green_end: 315,
        gray_at: 315,
        materials: {
            "12359": 6, // 6 × Ториевый слиток / Thorium Bar
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Winterspring", "Riverglades"],
        source_location_alliance_ru: ["Зимние Ключи", "Лесоречье"],
        source_location_horde_eng: ["Winterspring", "Riverglades"],
        source_location_horde_ru: ["Зимние Ключи", "Лесоречье"],
    },
    // Строка Excel 158; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "engineering",
        name_eng: "Delicate Arcanite Converter",
        name_ru: "Сверхточный арканитовый преобразователь",
        id: 16006,
        spell_id: 19815,
        required_skill: 285,
        orange_end: 305,
        yellow_end: 315,
        green_end: 325,
        gray_at: 325,
        materials: {
            "12360": 1, // 1 × Арканитовый слиток / Arcanite Bar
            "14227": 1, // 1 × Железношелковая паутина / Ironweb Spider Silk
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Winterspring"],
        source_location_alliance_ru: ["Зимние Ключи"],
        source_location_horde_eng: ["Winterspring"],
        source_location_horde_ru: ["Зимние Ключи"],
    },
    // Строка Excel 159; реагенты: RecipeData.lua.
    {
        profession: "engineering",
        name_eng: "Dimensional Transporter - Mt. Hyjal",
        name_ru: "Межпространственный транспортер – гора Хиджал",
        id: 260823,
        spell_id: 1266936,
        required_skill: 300,
        orange_end: 320,
        yellow_end: 330,
        green_end: 340,
        gray_at: 340,
        materials: {
            "3860": 10, // 10 × Мифриловый слиток / Mithril Bar
            "18631": 1, // 1 × Преобразователь истинного серебра / Truesilver Transformer
            "7075": 4, // 4 × Ядро земли / Core of Earth
            "7082": 4, // 4 × Субстанция Воздуха / Essence of Air
            "251290": 2, // 2 × Слиток легионита / Legionite Bar
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Mount Hyjal"],
        source_location_alliance_ru: ["Гора Хиджал"],
        source_location_horde_eng: ["Mount Hyjal"],
        source_location_horde_ru: ["Гора Хиджал"],
    },
    // leatherworking
    // Строка Excel 160; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Light Armor Kit",
        name_ru: "Накладки из тонкой кожи",
        id: 2304,
        spell_id: 2152,
        required_skill: 1,
        orange_end: 30,
        yellow_end: 45,
        green_end: 60,
        gray_at: 60,
        materials: {
            "2318": 1, // 1 × Тонкая кожа / Light Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands", "Darnassus", "Kalimdor", "Zephras Isle", "Ironforge", "Teldrassil", "Stormwind", "Elwynn Forest", "Ashenvale"],
        source_location_alliance_ru: ["Внутренние земли", "Дарнасс", "Калимдор", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Штормград", "Элвиннский лес", "Ясеневый лес"],
        source_location_horde_eng: ["Thunder Bluff", "Kalimdor", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "Desolace", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades", "Feralas"],
        source_location_horde_ru: ["Громовой Утёс", "Калимдор", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Пустоши", "Степи", "Тернистая долина", "Тирисфальские леса", "Фералас"],
    },
    // Строка Excel 161; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Handstitched Leather Bracers",
        name_ru: "Сшитые вручную кожаные наручи",
        id: 7277,
        spell_id: 9059,
        required_skill: 1,
        orange_end: 40,
        yellow_end: 55,
        green_end: 70,
        gray_at: 70,
        materials: {
            "2318": 2, // 2 × Тонкая кожа / Light Leather
            "2320": 3, // 3 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands", "Darnassus", "Kalimdor", "Zephras Isle", "Ironforge", "Teldrassil", "Stormwind", "Elwynn Forest", "Ashenvale"],
        source_location_alliance_ru: ["Внутренние земли", "Дарнасс", "Калимдор", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Штормград", "Элвиннский лес", "Ясеневый лес"],
        source_location_horde_eng: ["Thunder Bluff", "Kalimdor", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "Desolace", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades", "Feralas"],
        source_location_horde_ru: ["Громовой Утёс", "Калимдор", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Пустоши", "Степи", "Тернистая долина", "Тирисфальские леса", "Фералас"],
    },
    // Строка Excel 162; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Handstitched Leather Boots",
        name_ru: "Сшитые вручную кожаные сапоги",
        id: 2302,
        spell_id: 2149,
        required_skill: 1,
        orange_end: 40,
        yellow_end: 55,
        green_end: 70,
        gray_at: 70,
        materials: {
            "2318": 2, // 2 × Тонкая кожа / Light Leather
            "2320": 1, // 1 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands", "Darnassus", "Kalimdor", "Zephras Isle", "Ironforge", "Teldrassil", "Stormwind", "Elwynn Forest", "Ashenvale"],
        source_location_alliance_ru: ["Внутренние земли", "Дарнасс", "Калимдор", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Штормград", "Элвиннский лес", "Ясеневый лес"],
        source_location_horde_eng: ["Thunder Bluff", "Kalimdor", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "Desolace", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades", "Feralas"],
        source_location_horde_ru: ["Громовой Утёс", "Калимдор", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Пустоши", "Степи", "Тернистая долина", "Тирисфальские леса", "Фералас"],
    },
    // Строка Excel 163; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Handstitched Leather Vest",
        name_ru: "Сшитый вручную кожаный жилет",
        id: 5957,
        spell_id: 7126,
        required_skill: 1,
        orange_end: 40,
        yellow_end: 55,
        green_end: 70,
        gray_at: 70,
        materials: {
            "2318": 3, // 3 × Тонкая кожа / Light Leather
            "2320": 1, // 1 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands", "Darnassus", "Kalimdor", "Zephras Isle", "Ironforge", "Teldrassil", "Stormwind", "Elwynn Forest", "Ashenvale"],
        source_location_alliance_ru: ["Внутренние земли", "Дарнасс", "Калимдор", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Штормград", "Элвиннский лес", "Ясеневый лес"],
        source_location_horde_eng: ["Thunder Bluff", "Kalimdor", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "Desolace", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades", "Feralas"],
        source_location_horde_ru: ["Громовой Утёс", "Калимдор", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Пустоши", "Степи", "Тернистая долина", "Тирисфальские леса", "Фералас"],
    },
    // Строка Excel 164; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Handstitched Leather Cloak",
        name_ru: "Сшитый вручную кожаный плащ",
        id: 7276,
        spell_id: 9058,
        required_skill: 1,
        orange_end: 40,
        yellow_end: 55,
        green_end: 70,
        gray_at: 70,
        materials: {
            "2318": 2, // 2 × Тонкая кожа / Light Leather
            "2320": 1, // 1 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands", "Darnassus", "Kalimdor", "Zephras Isle", "Ironforge", "Teldrassil", "Stormwind", "Elwynn Forest", "Ashenvale"],
        source_location_alliance_ru: ["Внутренние земли", "Дарнасс", "Калимдор", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Штормград", "Элвиннский лес", "Ясеневый лес"],
        source_location_horde_eng: ["Thunder Bluff", "Kalimdor", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "Desolace", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades", "Feralas"],
        source_location_horde_ru: ["Громовой Утёс", "Калимдор", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Пустоши", "Степи", "Тернистая долина", "Тирисфальские леса", "Фералас"],
    },
    // Строка Excel 165; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Light Leather",
        name_ru: "Тонкая кожа",
        id: 2318,
        spell_id: 2881,
        required_skill: 1,
        orange_end: 20,
        yellow_end: 30,
        green_end: 40,
        gray_at: 40,
        materials: {
            "2934": 3, // 3 × Обрывки кожи / Ruined Leather Scraps
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands", "Darnassus", "Kalimdor", "Zephras Isle", "Ironforge", "Teldrassil", "Stormwind", "Elwynn Forest", "Ashenvale"],
        source_location_alliance_ru: ["Внутренние земли", "Дарнасс", "Калимдор", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Штормград", "Элвиннский лес", "Ясеневый лес"],
        source_location_horde_eng: ["Thunder Bluff", "Kalimdor", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "Desolace", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades", "Feralas"],
        source_location_horde_ru: ["Громовой Утёс", "Калимдор", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Пустоши", "Степи", "Тернистая долина", "Тирисфальские леса", "Фералас"],
    },
    // Строка Excel 166; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Handstitched Leather Pants",
        name_ru: "Сшитые вручную кожаные штаны",
        id: 2303,
        spell_id: 2153,
        required_skill: 15,
        orange_end: 45,
        yellow_end: 60,
        green_end: 75,
        gray_at: 75,
        materials: {
            "2318": 4, // 4 × Тонкая кожа / Light Leather
            "2320": 1, // 1 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Elwynn Forest"],
        source_location_alliance_ru: ["Элвиннский лес"],
        source_location_horde_eng: ["Mulgore", "Undercity"],
        source_location_horde_ru: ["Мулгор", "Подгород"],
    },
    // Строка Excel 167; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Camp Tent",
        name_ru: "Лагерная палатка",
        id: 279978,
        spell_id: 1229432,
        required_skill: 20,
        orange_end: 20,
        yellow_end: 22,
        green_end: 25,
        gray_at: 25,
        materials: {
            "2318": 5, // 5 × Тонкая кожа / Light Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Elwynn Forest"],
        source_location_alliance_ru: ["Элвиннский лес"],
        source_location_horde_eng: ["Mulgore", "Undercity"],
        source_location_horde_ru: ["Мулгор", "Подгород"],
    },
    // Строка Excel 168; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Light Leather Quiver",
        name_ru: "Колчан из тонкой кожи",
        id: 7278,
        spell_id: 9060,
        required_skill: 25,
        orange_end: 55,
        yellow_end: 70,
        green_end: 85,
        gray_at: 85,
        materials: {
            "2318": 4, // 4 × Тонкая кожа / Light Leather
            "2320": 2, // 2 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Elwynn Forest"],
        source_location_alliance_ru: ["Элвиннский лес"],
        source_location_horde_eng: ["Mulgore", "Undercity"],
        source_location_horde_ru: ["Мулгор", "Подгород"],
    },
    // Строка Excel 169; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Small Leather Ammo Pouch",
        name_ru: "Небольшой кожаный подсумок",
        id: 7279,
        spell_id: 9062,
        required_skill: 25,
        orange_end: 55,
        yellow_end: 70,
        green_end: 85,
        gray_at: 85,
        materials: {
            "2318": 3, // 3 × Тонкая кожа / Light Leather
            "2320": 4, // 4 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Elwynn Forest"],
        source_location_alliance_ru: ["Элвиннский лес"],
        source_location_horde_eng: ["Mulgore", "Undercity"],
        source_location_horde_ru: ["Мулгор", "Подгород"],
    },
    // Строка Excel 170; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Handstitched Leather Belt",
        name_ru: "Сшитый вручную кожаный пояс",
        id: 4237,
        spell_id: 3753,
        required_skill: 25,
        orange_end: 55,
        yellow_end: 70,
        green_end: 85,
        gray_at: 85,
        materials: {
            "2318": 6, // 6 × Тонкая кожа / Light Leather
            "2320": 1, // 1 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Elwynn Forest"],
        source_location_alliance_ru: ["Элвиннский лес"],
        source_location_horde_eng: ["Mulgore", "Undercity"],
        source_location_horde_ru: ["Мулгор", "Подгород"],
    },
    // Строка Excel 171; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Cured Light Hide",
        name_ru: "Обработанная легкая шкура",
        id: 4231,
        spell_id: 3816,
        required_skill: 30,
        orange_end: 50,
        yellow_end: 60,
        green_end: 70,
        gray_at: 70,
        materials: {
            "783": 1, // 1 × Легкая шкура / Light Hide
            "4289": 1, // 1 × Соль / Salt
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Elwynn Forest"],
        source_location_alliance_ru: ["Элвиннский лес"],
        source_location_horde_eng: ["Mulgore", "Undercity"],
        source_location_horde_ru: ["Мулгор", "Подгород"],
    },
    // Строка Excel 172; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Light Leather Reagent Bag",
        name_ru: "Сумка с реагентами из легкой кожи",
        id: 277715,
        spell_id: 1302604,
        required_skill: 30,
        orange_end: 40,
        yellow_end: 45,
        green_end: 50,
        gray_at: 50,
        materials: {
            "2318": 8, // 8 × Тонкая кожа / Light Leather
            "4231": 1, // 1 × Обработанная легкая шкура / Cured Light Hide
            "2320": 3, // 3 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Darnassus"],
        source_location_alliance_ru: ["Дарнасс"],
        source_location_horde_eng: ["Durotar"],
        source_location_horde_ru: ["Дуротар"],
    },
    // Строка Excel 173; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Murloc Scale Shoes",
        name_ru: "Ботинки из чешуи мурлока",
        id: 252426,
        spell_id: 1255144,
        required_skill: 35,
        orange_end: 40,
        yellow_end: 40,
        green_end: 40,
        gray_at: 40,
        materials: {
            "2318": 12, // 12 × Тонкая кожа / Light Leather
            "4231": 2, // 2 × Обработанная легкая шкура / Cured Light Hide
            "5784": 4, // 4 × Склизкая чешуя мурлока / Slimy Murloc Scale
        },
        output_quantity: 1,
        source: "Teacher",
        source_methods: ["Teacher", "Recipe"],
        source_location_alliance_eng: ["Elwynn Forest", "Ironforge"],
        source_location_alliance_ru: ["Элвиннский лес", "Стальгорн"],
        source_location_horde_eng: ["Mulgore", "Undercity"],
        source_location_horde_ru: ["Мулгор", "Подгород"],
    },
    // Строка Excel 174; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Moonglow Boots",
        name_ru: "Сапоги лунного сияния",
        id: 252427,
        spell_id: 1255143,
        required_skill: 35,
        orange_end: 40,
        yellow_end: 40,
        green_end: 40,
        gray_at: 40,
        materials: {
            "2318": 12, // 12 × Тонкая кожа / Light Leather
            "4231": 2, // 2 × Обработанная легкая шкура / Cured Light Hide
            "5498": 1, // 1 × Маленькая блестящая жемчужина / Small Lustrous Pearl
        },
        output_quantity: 1,
        source: "Teacher",
        source_methods: ["Teacher", "Recipe"],
        source_location_alliance_eng: ["Elwynn Forest", "Ironforge"],
        source_location_alliance_ru: ["Элвиннский лес", "Стальгорн"],
        source_location_horde_eng: ["Mulgore", "Undercity"],
        source_location_horde_ru: ["Мулгор", "Подгород"],
    },
    // Строка Excel 175; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Dark Leather Boots",
        name_ru: "Темные кожаные сапоги",
        id: 252425,
        spell_id: 1255145,
        required_skill: 35,
        orange_end: 40,
        yellow_end: 40,
        green_end: 40,
        gray_at: 40,
        materials: {
            "2318": 24, // 24 × Тонкая кожа / Light Leather
            "4231": 2, // 2 × Обработанная легкая шкура / Cured Light Hide
            "4340": 1, // 1 × Серая краска / Gray Dye
        },
        output_quantity: 1,
        source: "Teacher",
        source_methods: ["Teacher", "Recipe"],
        source_location_alliance_eng: ["Elwynn Forest", "Ironforge"],
        source_location_alliance_ru: ["Элвиннский лес", "Стальгорн"],
        source_location_horde_eng: ["Mulgore", "Undercity"],
        source_location_horde_ru: ["Мулгор", "Подгород"],
    },
    // Строка Excel 176; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Embossed Leather Vest",
        name_ru: "Тисненый кожаный жилет",
        id: 2300,
        spell_id: 2160,
        required_skill: 35,
        orange_end: 65,
        yellow_end: 80,
        green_end: 95,
        gray_at: 95,
        materials: {
            "2318": 8, // 8 × Тонкая кожа / Light Leather
            "2320": 4, // 4 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Elwynn Forest"],
        source_location_alliance_ru: ["Элвиннский лес"],
        source_location_horde_eng: ["Mulgore", "Undercity"],
        source_location_horde_ru: ["Мулгор", "Подгород"],
    },
    // Строка Excel 177; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Black Whelp Slippers",
        name_ru: "Туфли из чешуи черного дракончика",
        id: 252424,
        spell_id: 1255146,
        required_skill: 35,
        orange_end: 40,
        yellow_end: 40,
        green_end: 40,
        gray_at: 40,
        materials: {
            "2318": 12, // 12 × Тонкая кожа / Light Leather
            "4231": 2, // 2 × Обработанная легкая шкура / Cured Light Hide
            "7286": 2, // 2 × Чешуя черного дракончика / Black Whelp Scale
        },
        output_quantity: 1,
        source: "Teacher",
        source_methods: ["Teacher", "Recipe"],
        source_location_alliance_eng: ["Elwynn Forest", "Ironforge"],
        source_location_alliance_ru: ["Элвиннский лес", "Стальгорн"],
        source_location_horde_eng: ["Mulgore", "Undercity"],
        source_location_horde_ru: ["Мулгор", "Подгород"],
    },
    // Строка Excel 178; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Embossed Leather Gloves",
        name_ru: "Тисненые кожаные перчатки",
        id: 4239,
        spell_id: 3756,
        required_skill: 40,
        orange_end: 70,
        yellow_end: 85,
        green_end: 100,
        gray_at: 100,
        materials: {
            "2318": 3, // 3 × Тонкая кожа / Light Leather
            "2320": 2, // 2 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Elwynn Forest"],
        source_location_alliance_ru: ["Элвиннский лес"],
        source_location_horde_eng: ["Mulgore", "Undercity"],
        source_location_horde_ru: ["Мулгор", "Подгород"],
    },
    // Строка Excel 179; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Embossed Leather Cloak",
        name_ru: "Тисненый кожаный плащ",
        id: 2310,
        spell_id: 2162,
        required_skill: 40,
        orange_end: 70,
        yellow_end: 85,
        green_end: 100,
        gray_at: 100,
        materials: {
            "2318": 5, // 5 × Тонкая кожа / Light Leather
            "2320": 2, // 2 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Elwynn Forest"],
        source_location_alliance_ru: ["Элвиннский лес"],
        source_location_horde_eng: ["Mulgore", "Undercity"],
        source_location_horde_ru: ["Мулгор", "Подгород"],
    },
    // Строка Excel 180; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Light Leather Bracers",
        name_ru: "Наручи из тонкой кожи",
        id: 7281,
        spell_id: 9065,
        required_skill: 45,
        orange_end: 75,
        yellow_end: 90,
        green_end: 105,
        gray_at: 105,
        materials: {
            "2318": 6, // 6 × Тонкая кожа / Light Leather
            "2320": 4, // 4 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Elwynn Forest"],
        source_location_alliance_ru: ["Элвиннский лес"],
        source_location_horde_eng: ["Mulgore", "Undercity"],
        source_location_horde_ru: ["Мулгор", "Подгород"],
    },
    // Строка Excel 181; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Embossed Leather Boots",
        name_ru: "Тисненые кожаные сапоги",
        id: 2309,
        spell_id: 2161,
        required_skill: 50,
        orange_end: 80,
        yellow_end: 95,
        green_end: 110,
        gray_at: 110,
        materials: {
            "2318": 8, // 8 × Тонкая кожа / Light Leather
            "2320": 5, // 5 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Elwynn Forest"],
        source_location_alliance_ru: ["Элвиннский лес"],
        source_location_horde_eng: ["Mulgore", "Undercity"],
        source_location_horde_ru: ["Мулгор", "Подгород"],
    },
    // Строка Excel 182; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Embossed Leather Pants",
        name_ru: "Тисненые кожаные штаны",
        id: 4242,
        spell_id: 3759,
        required_skill: 50,
        orange_end: 80,
        yellow_end: 95,
        green_end: 110,
        gray_at: 110,
        materials: {
            "4231": 1, // 1 × Обработанная легкая шкура / Cured Light Hide
            "2318": 6, // 6 × Тонкая кожа / Light Leather
            "2320": 2, // 2 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Elwynn Forest"],
        source_location_alliance_ru: ["Элвиннский лес"],
        source_location_horde_eng: ["Mulgore", "Undercity"],
        source_location_horde_ru: ["Мулгор", "Подгород"],
    },
    // Строка Excel 183; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Fine Leather Cloak",
        name_ru: "Тонкий кожаный плащ",
        id: 2308,
        spell_id: 2159,
        required_skill: 50,
        orange_end: 70,
        yellow_end: 85,
        green_end: 100,
        gray_at: 100,
        materials: {
            "2318": 10, // 10 × Тонкая кожа / Light Leather
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle"],
        source_location_alliance_ru: ["Остров Зефрис"],
        source_location_horde_eng: ["Orgrimmar", "Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Оргриммар", "Остров Зефрис", "Подгород"],
    },
    // Строка Excel 184; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Fine Leather Belt",
        name_ru: "Тонкий кожаный пояс",
        id: 4246,
        spell_id: 3763,
        required_skill: 55,
        orange_end: 85,
        yellow_end: 100,
        green_end: 115,
        gray_at: 115,
        materials: {
            "2318": 6, // 6 × Тонкая кожа / Light Leather
            "2320": 2, // 2 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle"],
        source_location_alliance_ru: ["Остров Зефрис"],
        source_location_horde_eng: ["Orgrimmar", "Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Оргриммар", "Остров Зефрис", "Подгород"],
    },
    // Строка Excel 185; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Fine Leather Tunic",
        name_ru: "Тонкий кожаный мундир",
        id: 4243,
        spell_id: 3761,
        required_skill: 60,
        orange_end: 90,
        yellow_end: 105,
        green_end: 120,
        gray_at: 120,
        materials: {
            "4231": 3, // 3 × Обработанная легкая шкура / Cured Light Hide
            "2318": 6, // 6 × Тонкая кожа / Light Leather
            "2320": 4, // 4 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle"],
        source_location_alliance_ru: ["Остров Зефрис"],
        source_location_horde_eng: ["Orgrimmar", "Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Оргриммар", "Остров Зефрис", "Подгород"],
    },
    // Строка Excel 186; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Deviate Scale Cloak",
        name_ru: "Плащ из отражающей чешуи",
        id: 6466,
        spell_id: 7953,
        required_skill: 65,
        orange_end: 95,
        yellow_end: 110,
        green_end: 125,
        gray_at: 125,
        materials: {
            "6470": 8, // 8 × Искаженная чешуя / Deviate Scale
            "4231": 1, // 1 × Обработанная легкая шкура / Cured Light Hide
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Kalimdor", "The Barrens"],
        source_location_alliance_ru: ["Калимдор", "Степи"],
        source_location_horde_eng: ["Kalimdor", "The Barrens"],
        source_location_horde_ru: ["Калимдор", "Степи"],
    },
    // Строка Excel 187; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Murloc Scale Belt",
        name_ru: "Пояс из чешуи мурлока",
        id: 5780,
        spell_id: 6702,
        required_skill: 65,
        orange_end: 95,
        yellow_end: 110,
        green_end: 125,
        gray_at: 125,
        materials: {
            "5784": 8, // 8 × Склизкая чешуя мурлока / Slimy Murloc Scale
            "2318": 6, // 6 × Тонкая кожа / Light Leather
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Westfall", "Darkshore"],
        source_location_alliance_ru: ["Западный Край", "Тёмные берега"],
        source_location_horde_eng: ["Silverpine Forest"],
        source_location_horde_ru: ["Серебряный бор"],
    },
    // Строка Excel 188; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Murloc Scale Breastplate",
        name_ru: "Кираса из чешуи мурлока",
        id: 5781,
        spell_id: 6703,
        required_skill: 70,
        orange_end: 100,
        yellow_end: 115,
        green_end: 130,
        gray_at: 130,
        materials: {
            "5784": 12, // 12 × Склизкая чешуя мурлока / Slimy Murloc Scale
            "4231": 1, // 1 × Обработанная легкая шкура / Cured Light Hide
            "2318": 8, // 8 × Тонкая кожа / Light Leather
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Westfall", "Darkshore"],
        source_location_alliance_ru: ["Западный Край", "Тёмные берега"],
        source_location_horde_eng: ["Silverpine Forest"],
        source_location_horde_ru: ["Серебряный бор"],
    },
    // Строка Excel 189; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Light Leather Pants",
        name_ru: "Штаны из тонкой кожи",
        id: 7282,
        spell_id: 9068,
        required_skill: 70,
        orange_end: 100,
        yellow_end: 115,
        green_end: 130,
        gray_at: 130,
        materials: {
            "2318": 10, // 10 × Тонкая кожа / Light Leather
            "4231": 1, // 1 × Обработанная легкая шкура / Cured Light Hide
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle"],
        source_location_alliance_ru: ["Остров Зефрис"],
        source_location_horde_eng: ["Orgrimmar", "Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Оргриммар", "Остров Зефрис", "Подгород"],
    },
    // Строка Excel 190; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Medium Leather",
        name_ru: "Жесткая кожа",
        id: 2319,
        spell_id: 20648,
        required_skill: 75,
        orange_end: 75,
        yellow_end: 80,
        green_end: 85,
        gray_at: 85,
        materials: {
            "2318": 4, // 4 × Тонкая кожа / Light Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle"],
        source_location_alliance_ru: ["Остров Зефрис"],
        source_location_horde_eng: ["Orgrimmar", "Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Оргриммар", "Остров Зефрис", "Подгород"],
    },
    // Строка Excel 191; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Black Whelp Tunic",
        name_ru: "Мундир из чешуи черного дракончика",
        id: 20575,
        spell_id: 24940,
        required_skill: 75,
        orange_end: 100,
        yellow_end: 112,
        green_end: 125,
        gray_at: 125,
        materials: {
            "2319": 8, // 8 × Жесткая кожа / Medium Leather
            "7286": 8, // 8 × Чешуя черного дракончика / Black Whelp Scale
            "4231": 1, // 1 × Обработанная легкая шкура / Cured Light Hide
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Redridge Mountains"],
        source_location_alliance_ru: ["Красногорье"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 192; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Medium Armor Kit",
        name_ru: "Накладки из жесткой кожи",
        id: 2313,
        spell_id: 2165,
        required_skill: 75,
        orange_end: 90,
        yellow_end: 97,
        green_end: 105,
        gray_at: 105,
        materials: {
            "2319": 4, // 4 × Жесткая кожа / Medium Leather
            "2320": 1, // 1 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle"],
        source_location_alliance_ru: ["Остров Зефрис"],
        source_location_horde_eng: ["Orgrimmar", "Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Оргриммар", "Остров Зефрис", "Подгород"],
    },
    // Строка Excel 193; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Cured Medium Hide",
        name_ru: "Обработанная средняя шкура",
        id: 4233,
        spell_id: 3817,
        required_skill: 75,
        orange_end: 90,
        yellow_end: 97,
        green_end: 105,
        gray_at: 105,
        materials: {
            "4232": 1, // 1 × Средняя шкура / Medium Hide
            "4289": 1, // 1 × Соль / Salt
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle"],
        source_location_alliance_ru: ["Остров Зефрис"],
        source_location_horde_eng: ["Orgrimmar", "Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Оргриммар", "Остров Зефрис", "Подгород"],
    },
    // Строка Excel 194; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Black Whelp Cloak",
        name_ru: "Плащ из чешуи черного дракончика",
        id: 7283,
        spell_id: 9070,
        required_skill: 75,
        orange_end: 100,
        yellow_end: 112,
        green_end: 125,
        gray_at: 125,
        materials: {
            "7286": 12, // 12 × Чешуя черного дракончика / Black Whelp Scale
            "2319": 4, // 4 × Жесткая кожа / Medium Leather
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Redridge Mountains"],
        source_location_alliance_ru: ["Красногорье"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 195; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Gray Leather Boots",
        name_ru: "Серые кожаные сапоги",
        id: 2315,
        spell_id: 2167,
        required_skill: 75,
        orange_end: 100,
        yellow_end: 112,
        green_end: 125,
        gray_at: 125,
        materials: {
            "2319": 4, // 4 × Жесткая кожа / Medium Leather
            "2321": 2, // 2 × Тонкая нить / Fine Thread
            "4340": 1, // 1 × Серая краска / Gray Dye
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle"],
        source_location_alliance_ru: ["Остров Зефрис"],
        source_location_horde_eng: ["Orgrimmar", "Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Оргриммар", "Остров Зефрис", "Подгород"],
    },
    // Строка Excel 196; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Mystic Medium Armor Kit",
        name_ru: "Мистические накладки из жесткой кожи",
        id: 252436,
        spell_id: 1255124,
        required_skill: 80,
        orange_end: 95,
        yellow_end: 102,
        green_end: 110,
        gray_at: 110,
        materials: {
            "2313": 1, // 1 × Накладки из жесткой кожи / Medium Armor Kit
            "10940": 2, // 2 × Странная пыль / Strange Dust
            "2455": 2, // 2 × Слабое зелье маны / Minor Mana Potion
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Darnassus", "Ironforge", "Stormwind"],
        source_location_alliance_ru: ["Дарнасс", "Стальгорн", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Подгород"],
    },
    // Строка Excel 197; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Forceful Medium Armor Kit",
        name_ru: "Мощные накладки из жесткой кожи",
        id: 252437,
        spell_id: 1255123,
        required_skill: 80,
        orange_end: 95,
        yellow_end: 102,
        green_end: 110,
        gray_at: 110,
        materials: {
            "2313": 1, // 1 × Накладки из жесткой кожи / Medium Armor Kit
            "10940": 2, // 2 × Странная пыль / Strange Dust
            "2454": 2, // 2 × Малый эликсир силы / Elixir of Minor Strength
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Darnassus", "Ironforge", "Stormwind"],
        source_location_alliance_ru: ["Дарнасс", "Стальгорн", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Подгород"],
    },
    // Строка Excel 198; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Deviate Scale Gloves",
        name_ru: "Перчатки из отражающей чешуи",
        id: 6467,
        spell_id: 7954,
        required_skill: 80,
        orange_end: 105,
        yellow_end: 117,
        green_end: 130,
        gray_at: 130,
        materials: {
            "6471": 2, // 2 × Идеальная отражающая чешуя / Perfect Deviate Scale
            "6470": 6, // 6 × Искаженная чешуя / Deviate Scale
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Kalimdor", "The Barrens"],
        source_location_alliance_ru: ["Калимдор", "Степи"],
        source_location_horde_eng: ["Kalimdor", "The Barrens"],
        source_location_horde_ru: ["Калимдор", "Степи"],
    },
    // Строка Excel 199; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Dark Leather Cloak",
        name_ru: "Темный кожаный плащ",
        id: 2316,
        spell_id: 2168,
        required_skill: 85,
        orange_end: 110,
        yellow_end: 122,
        green_end: 135,
        gray_at: 135,
        materials: {
            "2319": 8, // 8 × Жесткая кожа / Medium Leather
            "2321": 1, // 1 × Тонкая нить / Fine Thread
            "4340": 1, // 1 × Серая краска / Gray Dye
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle"],
        source_location_alliance_ru: ["Остров Зефрис"],
        source_location_horde_eng: ["Orgrimmar", "Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Оргриммар", "Остров Зефрис", "Подгород"],
    },
    // Строка Excel 200; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Dark Leather Pants",
        name_ru: "Темные кожаные штаны",
        id: 5961,
        spell_id: 7135,
        required_skill: 90,
        orange_end: 115,
        yellow_end: 127,
        green_end: 140,
        gray_at: 140,
        materials: {
            "2319": 12, // 12 × Жесткая кожа / Medium Leather
            "4340": 1, // 1 × Серая краска / Gray Dye
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle"],
        source_location_alliance_ru: ["Остров Зефрис"],
        source_location_horde_eng: ["Orgrimmar", "Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Оргриммар", "Остров Зефрис", "Подгород"],
    },
    // Строка Excel 201; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Nimble Leather Gloves",
        name_ru: "Перчатки из гибкой кожи",
        id: 7285,
        spell_id: 9074,
        required_skill: 95,
        orange_end: 120,
        yellow_end: 132,
        green_end: 145,
        gray_at: 145,
        materials: {
            "2457": 1, // 1 × Слабый эликсир ловкости / Elixir of Minor Agility
            "2319": 6, // 6 × Жесткая кожа / Medium Leather
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle"],
        source_location_alliance_ru: ["Остров Зефрис"],
        source_location_horde_eng: ["Orgrimmar", "Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Оргриммар", "Остров Зефрис", "Подгород"],
    },
    // Строка Excel 202; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Red Whelp Gloves",
        name_ru: "Перчатки из чешуи красного дракончика",
        id: 7284,
        spell_id: 9072,
        required_skill: 95,
        orange_end: 120,
        yellow_end: 132,
        green_end: 145,
        gray_at: 145,
        materials: {
            "7287": 6, // 6 × Чешуя красного дракончика / Red Whelp Scale
            "2319": 4, // 4 × Жесткая кожа / Medium Leather
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Wetlands"],
        source_location_alliance_ru: ["Болотина"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 203; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Toughened Leather Armor",
        name_ru: "Укрепленный кожаный доспех",
        id: 2314,
        spell_id: 2166,
        required_skill: 95,
        orange_end: 120,
        yellow_end: 132,
        green_end: 145,
        gray_at: 145,
        materials: {
            "2319": 10, // 10 × Жесткая кожа / Medium Leather
            "4231": 2, // 2 × Обработанная легкая шкура / Cured Light Hide
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle"],
        source_location_alliance_ru: ["Остров Зефрис"],
        source_location_horde_eng: ["Orgrimmar", "Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Оргриммар", "Остров Зефрис", "Подгород"],
    },
    // Строка Excel 204; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Fletcher's Gloves",
        name_ru: "Перчатки Флетчера",
        id: 7348,
        spell_id: 9145,
        required_skill: 100,
        orange_end: 125,
        yellow_end: 137,
        green_end: 150,
        gray_at: 150,
        materials: {
            "2319": 8, // 8 × Жесткая кожа / Medium Leather
            "5116": 4, // 4 × Длинное хвостовое перо / Long Tail Feather
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle"],
        source_location_alliance_ru: ["Остров Зефрис"],
        source_location_horde_eng: ["Orgrimmar", "Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Оргриммар", "Остров Зефрис", "Подгород"],
    },
    // Строка Excel 205; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Dark Leather Belt",
        name_ru: "Темный кожаный пояс",
        id: 4249,
        spell_id: 3766,
        required_skill: 100,
        orange_end: 125,
        yellow_end: 137,
        green_end: 150,
        gray_at: 150,
        materials: {
            "4246": 1, // 1 × Тонкий кожаный пояс / Fine Leather Belt
            "4233": 1, // 1 × Обработанная средняя шкура / Cured Medium Hide
            "2321": 2, // 2 × Тонкая нить / Fine Thread
            "4340": 1, // 1 × Серая краска / Gray Dye
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle"],
        source_location_alliance_ru: ["Остров Зефрис"],
        source_location_horde_eng: ["Orgrimmar", "Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Оргриммар", "Остров Зефрис", "Подгород"],
    },
    // Строка Excel 206; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Hillman's Shoulders",
        name_ru: "Наплечники жителя холмов",
        id: 4251,
        spell_id: 3768,
        required_skill: 105,
        orange_end: 130,
        yellow_end: 142,
        green_end: 155,
        gray_at: 155,
        materials: {
            "4233": 1, // 1 × Обработанная средняя шкура / Cured Medium Hide
            "2319": 4, // 4 × Жесткая кожа / Medium Leather
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle", "Ironforge"],
        source_location_alliance_ru: ["Остров Зефрис", "Стальгорн"],
        source_location_horde_eng: ["Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Остров Зефрис", "Подгород"],
    },
    // Строка Excel 207; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Earthen Leather Shoulders",
        name_ru: "Кожаные наплечники Земли",
        id: 7352,
        spell_id: 9147,
        required_skill: 110,
        orange_end: 135,
        yellow_end: 147,
        green_end: 160,
        gray_at: 160,
        materials: {
            "2319": 6, // 6 × Жесткая кожа / Medium Leather
            "7067": 1, // 1 × Первородная земля / Elemental Earth
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Hillsbrad Foothills"],
        source_location_alliance_ru: ["Предгорья Хилсбрада"],
        source_location_horde_eng: ["Hillsbrad Foothills"],
        source_location_horde_ru: ["Предгорья Хилсбрада"],
    },
    // Строка Excel 208; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Herbalist's Gloves",
        name_ru: "Перчатки травника",
        id: 7349,
        spell_id: 9146,
        required_skill: 110,
        orange_end: 135,
        yellow_end: 147,
        green_end: 160,
        gray_at: 160,
        materials: {
            "2319": 8, // 8 × Жесткая кожа / Medium Leather
            "3356": 4, // 4 × Королевская кровь / Kingsblood
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Ashenvale"],
        source_location_alliance_ru: ["Ясеневый лес"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 209; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Toughened Leather Gloves",
        name_ru: "Укрепленные кожаные перчатки",
        id: 4253,
        spell_id: 3770,
        required_skill: 110,
        orange_end: 135,
        yellow_end: 147,
        green_end: 160,
        gray_at: 160,
        materials: {
            "2319": 4, // 4 × Жесткая кожа / Medium Leather
            "4233": 2, // 2 × Обработанная средняя шкура / Cured Medium Hide
            "3389": 2, // 2 × Малый эликсир защиты / Elixir of Lesser Defense
            "3182": 2, // 2 × Паутина / Spider's Silk
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle", "Ironforge"],
        source_location_alliance_ru: ["Остров Зефрис", "Стальгорн"],
        source_location_horde_eng: ["Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Остров Зефрис", "Подгород"],
    },
    // Строка Excel 210; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Hillman's Leather Gloves",
        name_ru: "Кожаные перчатки жителя холмов",
        id: 4247,
        spell_id: 3764,
        required_skill: 120,
        orange_end: 145,
        yellow_end: 157,
        green_end: 170,
        gray_at: 170,
        materials: {
            "2319": 14, // 14 × Жесткая кожа / Medium Leather
            "2321": 4, // 4 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle", "Ironforge"],
        source_location_alliance_ru: ["Остров Зефрис", "Стальгорн"],
        source_location_horde_eng: ["Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Остров Зефрис", "Подгород"],
    },
    // Строка Excel 211; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Heavy Leather Ball",
        name_ru: "Мяч из толстой кожи",
        id: 18662,
        spell_id: 23190,
        required_skill: 125,
        orange_end: 125,
        yellow_end: 130,
        green_end: 135,
        gray_at: 135,
        materials: {
            "4234": 2, // 2 × Толстая кожа / Heavy Leather
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar"],
        source_location_horde_ru: ["Оргриммар"],
    },
    // Строка Excel 212; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Heavy Armor Kit",
        name_ru: "Накладки из толстой кожи",
        id: 4265,
        spell_id: 3780,
        required_skill: 125,
        orange_end: 145,
        yellow_end: 155,
        green_end: 165,
        gray_at: 165,
        materials: {
            "4234": 5, // 5 × Толстая кожа / Heavy Leather
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle", "Ironforge"],
        source_location_alliance_ru: ["Остров Зефрис", "Стальгорн"],
        source_location_horde_eng: ["Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Остров Зефрис", "Подгород"],
    },
    // Строка Excel 213; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Cured Heavy Hide",
        name_ru: "Обработанная тяжелая шкура",
        id: 4236,
        spell_id: 3818,
        required_skill: 125,
        orange_end: 135,
        yellow_end: 140,
        green_end: 145,
        gray_at: 145,
        materials: {
            "4235": 1, // 1 × Тяжелая шкура / Heavy Hide
            "4289": 3, // 3 × Соль / Salt
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle", "Ironforge"],
        source_location_alliance_ru: ["Остров Зефрис", "Стальгорн"],
        source_location_horde_eng: ["Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Остров Зефрис", "Подгород"],
    },
    // Строка Excel 214; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Hillman's Cloak",
        name_ru: "Плащ жителя холмов",
        id: 3719,
        spell_id: 3760,
        required_skill: 125,
        orange_end: 145,
        yellow_end: 155,
        green_end: 165,
        gray_at: 165,
        materials: {
            "4234": 5, // 5 × Толстая кожа / Heavy Leather
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle", "Ironforge"],
        source_location_alliance_ru: ["Остров Зефрис", "Стальгорн"],
        source_location_horde_eng: ["Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Остров Зефрис", "Подгород"],
    },
    // Строка Excel 215; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Heavy Leather Ammo Pouch",
        name_ru: "Подсумок из толстой кожи",
        id: 7372,
        spell_id: 9194,
        required_skill: 125,
        orange_end: 145,
        yellow_end: 155,
        green_end: 165,
        gray_at: 165,
        materials: {
            "4234": 8, // 8 × Толстая кожа / Heavy Leather
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle", "Ironforge"],
        source_location_alliance_ru: ["Остров Зефрис", "Стальгорн"],
        source_location_horde_eng: ["Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Остров Зефрис", "Подгород"],
    },
    // Строка Excel 216; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Heavy Leather",
        name_ru: "Толстая кожа",
        id: 4234,
        spell_id: 20649,
        required_skill: 125,
        orange_end: 125,
        yellow_end: 130,
        green_end: 135,
        gray_at: 135,
        materials: {
            "2319": 5, // 5 × Жесткая кожа / Medium Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle", "Ironforge"],
        source_location_alliance_ru: ["Остров Зефрис", "Стальгорн"],
        source_location_horde_eng: ["Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Остров Зефрис", "Подгород"],
    },
    // Строка Excel 217; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Heavy Quiver",
        name_ru: "Тяжелый колчан",
        id: 7371,
        spell_id: 9193,
        required_skill: 125,
        orange_end: 145,
        yellow_end: 155,
        green_end: 165,
        gray_at: 165,
        materials: {
            "4234": 8, // 8 × Толстая кожа / Heavy Leather
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle", "Ironforge"],
        source_location_alliance_ru: ["Остров Зефрис", "Стальгорн"],
        source_location_horde_eng: ["Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Остров Зефрис", "Подгород"],
    },
    // Строка Excel 218; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Barbaric Bracers",
        name_ru: "Варварские наручи",
        id: 18948,
        spell_id: 23399,
        required_skill: 130,
        orange_end: 155,
        yellow_end: 165,
        green_end: 175,
        gray_at: 175,
        materials: {
            "4234": 8, // 8 × Толстая кожа / Heavy Leather
            "4236": 2, // 2 × Обработанная тяжелая шкура / Cured Heavy Hide
            "5498": 4, // 4 × Маленькая блестящая жемчужина / Small Lustrous Pearl
            "4461": 1, // 1 × Шкура ящера / Raptor Hide
            "5637": 4, // 4 × Большой клык / Large Fang
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Darnassus"],
        source_location_alliance_ru: ["Дарнасс"],
        source_location_horde_eng: ["Undercity", "Tirisfal Glades"],
        source_location_horde_ru: ["Подгород", "Тирисфальские леса"],
    },
    // Строка Excel 219; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Green Leather Armor",
        name_ru: "Зеленый кожаный доспех",
        id: 4255,
        spell_id: 3772,
        required_skill: 130,
        orange_end: 150,
        yellow_end: 160,
        green_end: 170,
        gray_at: 170,
        materials: {
            "4234": 9, // 9 × Толстая кожа / Heavy Leather
            "2605": 2, // 2 × Зеленая краска / Green Dye
            "2321": 4, // 4 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Wetlands", "Desolace"],
        source_location_alliance_ru: ["Болотина", "Пустоши"],
        source_location_horde_eng: ["Hillsbrad Foothills", "Desolace"],
        source_location_horde_ru: ["Предгорья Хилсбрада", "Пустоши"],
    },
    // Строка Excel 220; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Green Leather Belt",
        name_ru: "Зеленый кожаный пояс",
        id: 4257,
        spell_id: 3774,
        required_skill: 135,
        orange_end: 155,
        yellow_end: 165,
        green_end: 175,
        gray_at: 175,
        materials: {
            "4236": 1, // 1 × Обработанная тяжелая шкура / Cured Heavy Hide
            "4234": 5, // 5 × Толстая кожа / Heavy Leather
            "2321": 1, // 1 × Тонкая нить / Fine Thread
            "2605": 1, // 1 × Зеленая краска / Green Dye
            "7071": 1, // 1 × Железная скоба / Iron Buckle
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Darnassus"],
        source_location_alliance_ru: ["Дарнасс"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 221; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Mystic Heavy Armor Kit",
        name_ru: "Мистические накладки из толстой кожи",
        id: 252452,
        spell_id: 1255096,
        required_skill: 135,
        orange_end: 155,
        yellow_end: 165,
        green_end: 175,
        gray_at: 175,
        materials: {
            "4265": 1, // 1 × Накладки из толстой кожи / Heavy Armor Kit
            "11083": 2, // 2 × Пыль духа / Soul Dust
            "3385": 2, // 2 × Малое зелье маны / Lesser Mana Potion
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Darnassus"],
        source_location_alliance_ru: ["Дарнасс"],
        source_location_horde_eng: ["Thunder Bluff"],
        source_location_horde_ru: ["Громовой Утёс"],
    },
    // Строка Excel 222; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Forceful Heavy Armor Kit",
        name_ru: "Мощные накладки из толстой кожи",
        id: 252453,
        spell_id: 1255095,
        required_skill: 135,
        orange_end: 155,
        yellow_end: 165,
        green_end: 175,
        gray_at: 175,
        materials: {
            "4265": 1, // 1 × Накладки из толстой кожи / Heavy Armor Kit
            "11083": 2, // 2 × Пыль духа / Soul Dust
            "6662": 2, // 2 × Эликсир увеличения / Elixir of Giant Growth
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Darnassus"],
        source_location_alliance_ru: ["Дарнасс"],
        source_location_horde_eng: ["Thunder Bluff"],
        source_location_horde_ru: ["Громовой Утёс"],
    },
    // Строка Excel 223; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Guardian Pants",
        name_ru: "Штаны стража",
        id: 5962,
        spell_id: 7147,
        required_skill: 135,
        orange_end: 155,
        yellow_end: 165,
        green_end: 175,
        gray_at: 175,
        materials: {
            "4234": 12, // 12 × Толстая кожа / Heavy Leather
            "4305": 2, // 2 × Рулон шелка / Bolt of Silk Cloth
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Darnassus"],
        source_location_alliance_ru: ["Дарнасс"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 224; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Raptor Hide Harness",
        name_ru: "Портупея из шкуры ящера",
        id: 4455,
        spell_id: 4096,
        required_skill: 140,
        orange_end: 160,
        yellow_end: 170,
        green_end: 180,
        gray_at: 180,
        materials: {
            "4461": 6, // 6 × Шкура ящера / Raptor Hide
            "4234": 4, // 4 × Толстая кожа / Heavy Leather
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: [],
        source_location_alliance_ru: [],
        source_location_horde_eng: ["Arathi Highlands"],
        source_location_horde_ru: ["Нагорье Арати"],
    },
    // Строка Excel 225; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Raptor Hide Belt",
        name_ru: "Пояс из шкуры ящера",
        id: 4456,
        spell_id: 4097,
        required_skill: 140,
        orange_end: 160,
        yellow_end: 170,
        green_end: 180,
        gray_at: 180,
        materials: {
            "4461": 4, // 4 × Шкура ящера / Raptor Hide
            "4234": 4, // 4 × Толстая кожа / Heavy Leather
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Arathi Highlands"],
        source_location_alliance_ru: ["Нагорье Арати"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 226; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Thick Murloc Armor",
        name_ru: "Броня из толстой чешуи мурлока",
        id: 5782,
        spell_id: 6704,
        required_skill: 145,
        orange_end: 165,
        yellow_end: 175,
        green_end: 185,
        gray_at: 185,
        materials: {
            "5785": 12, // 12 × Толстая чешуя мурлока / Thick Murloc Scale
            "4236": 1, // 1 × Обработанная тяжелая шкура / Cured Heavy Hide
            "4234": 10, // 10 × Толстая кожа / Heavy Leather
            "2321": 3, // 3 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Hillsbrad Foothills", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Предгорья Хилсбрада", "Тернистая долина"],
        source_location_horde_eng: ["Hillsbrad Foothills", "Stranglethorn Vale"],
        source_location_horde_ru: ["Предгорья Хилсбрада", "Тернистая долина"],
    },
    // Строка Excel 227; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Barbaric Leggings",
        name_ru: "Варварские поножи",
        id: 5963,
        spell_id: 7149,
        required_skill: 145,
        orange_end: 165,
        yellow_end: 175,
        green_end: 185,
        gray_at: 185,
        materials: {
            "4234": 10, // 10 × Толстая кожа / Heavy Leather
            "2321": 2, // 2 × Тонкая нить / Fine Thread
            "1206": 1, // 1 × Моховой агат / Moss Agate
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Arathi Highlands", "Desolace", "Ashenvale"],
        source_location_alliance_ru: ["Нагорье Арати", "Пустоши", "Ясеневый лес"],
        source_location_horde_eng: ["Arathi Highlands", "Desolace", "Thousand Needles"],
        source_location_horde_ru: ["Нагорье Арати", "Пустоши", "Тысяча Игл"],
    },
    // Строка Excel 228; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Barbaric Shoulders",
        name_ru: "Варварские наплечники",
        id: 5964,
        spell_id: 7151,
        required_skill: 150,
        orange_end: 170,
        yellow_end: 180,
        green_end: 190,
        gray_at: 190,
        materials: {
            "4234": 8, // 8 × Толстая кожа / Heavy Leather
            "4236": 1, // 1 × Обработанная тяжелая шкура / Cured Heavy Hide
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands", "Darnassus"],
        source_location_alliance_ru: ["Внутренние земли", "Дарнасс"],
        source_location_horde_eng: ["Thunder Bluff", "Feralas"],
        source_location_horde_ru: ["Громовой Утёс", "Фералас"],
    },
    // Строка Excel 229; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Skirmisher's Leather Belt",
        name_ru: "Кожаный пояс застрельщика",
        id: 252461,
        spell_id: 1255077,
        required_skill: 150,
        orange_end: 155,
        yellow_end: 155,
        green_end: 155,
        gray_at: 155,
        materials: {
            "4234": 8, // 8 × Толстая кожа / Heavy Leather
            "4233": 2, // 2 × Обработанная средняя шкура / Cured Medium Hide
            "3864": 1, // 1 × Цитрин / Citrine
        },
        output_quantity: 1,
        source: "Teacher",
        source_methods: ["Teacher", "Recipe"],
        source_location_alliance_eng: ["Zephras Isle", "Ashenvale", "Ironforge"],
        source_location_alliance_ru: ["Остров Зефрис", "Ясеневый лес", "Стальгорн"],
        source_location_horde_eng: ["Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Остров Зефрис", "Подгород"],
    },
    // Строка Excel 230; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Stalker's Leather Belt",
        name_ru: "Кожаный пояс ловчего",
        id: 252521,
        spell_id: 1255079,
        required_skill: 150,
        orange_end: 155,
        yellow_end: 155,
        green_end: 155,
        gray_at: 155,
        materials: {
            "4234": 8, // 8 × Толстая кожа / Heavy Leather
            "4233": 2, // 2 × Обработанная средняя шкура / Cured Medium Hide
            "7069": 1, // 1 × Первородный воздух / Elemental Air
        },
        output_quantity: 1,
        source: "Teacher",
        source_methods: ["Teacher", "Recipe"],
        source_location_alliance_eng: ["Zephras Isle", "Ironforge"],
        source_location_alliance_ru: ["Остров Зефрис", "Стальгорн"],
        source_location_horde_eng: ["Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Остров Зефрис", "Подгород"],
    },
    // Строка Excel 231; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Skycaller's Leather Belt",
        name_ru: "Кожаный пояс призывателя небес",
        id: 252522,
        spell_id: 1255076,
        required_skill: 150,
        orange_end: 155,
        yellow_end: 155,
        green_end: 155,
        gray_at: 155,
        materials: {
            "4234": 8, // 8 × Толстая кожа / Heavy Leather
            "4233": 2, // 2 × Обработанная средняя шкура / Cured Medium Hide
            "7070": 1, // 1 × Первородная вода / Elemental Water
        },
        output_quantity: 1,
        source: "Teacher",
        source_methods: ["Teacher", "Recipe"],
        source_location_alliance_eng: ["Zephras Isle", "Ashenvale", "Ironforge"],
        source_location_alliance_ru: ["Остров Зефрис", "Ясеневый лес", "Стальгорн"],
        source_location_horde_eng: ["Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Остров Зефрис", "Подгород"],
    },
    // Строка Excel 232; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Warden's Leather Belt",
        name_ru: "Кожаный пояс стража",
        id: 252460,
        spell_id: 1255078,
        required_skill: 150,
        orange_end: 155,
        yellow_end: 155,
        green_end: 155,
        gray_at: 155,
        materials: {
            "4234": 8, // 8 × Толстая кожа / Heavy Leather
            "4233": 2, // 2 × Обработанная средняя шкура / Cured Medium Hide
            "7067": 1, // 1 × Первородная земля / Elemental Earth
        },
        output_quantity: 1,
        source: "Teacher",
        source_methods: ["Teacher", "Recipe"],
        source_location_alliance_eng: ["Zephras Isle", "Ashenvale", "Ironforge"],
        source_location_alliance_ru: ["Остров Зефрис", "Ясеневый лес", "Стальгорн"],
        source_location_horde_eng: ["Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Остров Зефрис", "Подгород"],
    },
    // Строка Excel 233; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Skulker's Leather Belt",
        name_ru: "Кожаный пояс тихоступа",
        id: 252520,
        spell_id: 1255080,
        required_skill: 150,
        orange_end: 155,
        yellow_end: 155,
        green_end: 155,
        gray_at: 155,
        materials: {
            "4234": 8, // 8 × Толстая кожа / Heavy Leather
            "4233": 2, // 2 × Обработанная средняя шкура / Cured Medium Hide
            "3182": 1, // 1 × Паутина / Spider's Silk
        },
        output_quantity: 1,
        source: "Teacher",
        source_methods: ["Teacher", "Recipe"],
        source_location_alliance_eng: ["Zephras Isle", "Ashenvale", "Ironforge"],
        source_location_alliance_ru: ["Остров Зефрис", "Ясеневый лес", "Стальгорн"],
        source_location_horde_eng: ["Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Остров Зефрис", "Подгород"],
    },
    // Строка Excel 234; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Prowler's Leather Belt",
        name_ru: "Кожаный пояс хищника",
        id: 252459,
        spell_id: 1255081,
        required_skill: 150,
        orange_end: 155,
        yellow_end: 155,
        green_end: 155,
        gray_at: 155,
        materials: {
            "4234": 8, // 8 × Толстая кожа / Heavy Leather
            "4233": 2, // 2 × Обработанная средняя шкура / Cured Medium Hide
            "1529": 1, // 1 × Нефрит / Jade
        },
        output_quantity: 1,
        source: "Teacher",
        source_methods: ["Teacher", "Recipe"],
        source_location_alliance_eng: ["Zephras Isle", "Ashenvale", "Ironforge"],
        source_location_alliance_ru: ["Остров Зефрис", "Ясеневый лес", "Стальгорн"],
        source_location_horde_eng: ["Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Остров Зефрис", "Подгород"],
    },
    // Строка Excel 235; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Mender's Leather Belt",
        name_ru: "Кожаный пояс целителя",
        id: 252523,
        spell_id: 1255075,
        required_skill: 150,
        orange_end: 155,
        yellow_end: 155,
        green_end: 155,
        gray_at: 155,
        materials: {
            "4234": 8, // 8 × Толстая кожа / Heavy Leather
            "4233": 2, // 2 × Обработанная средняя шкура / Cured Medium Hide
            "5500": 1, // 1 × Радужная жемчужина / Iridescent Pearl
        },
        output_quantity: 1,
        source: "Teacher",
        source_methods: ["Teacher", "Recipe"],
        source_location_alliance_eng: ["Zephras Isle", "Ashenvale", "Ironforge"],
        source_location_alliance_ru: ["Остров Зефрис", "Ясеневый лес", "Стальгорн"],
        source_location_horde_eng: ["Zephras Isle", "Undercity"],
        source_location_horde_ru: ["Остров Зефрис", "Подгород"],
    },
    // Строка Excel 236; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Dusky Leather Armor",
        name_ru: "Мглистый кожаный доспех",
        id: 7374,
        spell_id: 9196,
        required_skill: 150,
        orange_end: 170,
        yellow_end: 180,
        green_end: 190,
        gray_at: 190,
        materials: {
            "4234": 10, // 10 × Толстая кожа / Heavy Leather
            "3824": 1, // 1 × Масло Тьмы / Shadow Oil
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands", "Darnassus"],
        source_location_alliance_ru: ["Внутренние земли", "Дарнасс"],
        source_location_horde_eng: ["Thunder Bluff", "Feralas"],
        source_location_horde_ru: ["Громовой Утёс", "Фералас"],
    },
    // Строка Excel 237; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Green Leather Bracers",
        name_ru: "Зеленые кожаные наручи",
        id: 4259,
        spell_id: 3776,
        required_skill: 155,
        orange_end: 175,
        yellow_end: 185,
        green_end: 195,
        gray_at: 195,
        materials: {
            "4236": 2, // 2 × Обработанная тяжелая шкура / Cured Heavy Hide
            "4234": 6, // 6 × Толстая кожа / Heavy Leather
            "2605": 1, // 1 × Зеленая краска / Green Dye
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands", "Darnassus"],
        source_location_alliance_ru: ["Внутренние земли", "Дарнасс"],
        source_location_horde_eng: ["Thunder Bluff", "Feralas"],
        source_location_horde_ru: ["Громовой Утёс", "Фералас"],
    },
    // Строка Excel 238; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Frost Leather Cloak",
        name_ru: "Ледяной кожаный плащ",
        id: 7377,
        spell_id: 9198,
        required_skill: 155,
        orange_end: 175,
        yellow_end: 185,
        green_end: 195,
        gray_at: 195,
        materials: {
            "4234": 6, // 6 × Толстая кожа / Heavy Leather
            "7067": 2, // 2 × Первородная земля / Elemental Earth
            "7070": 2, // 2 × Первородная вода / Elemental Water
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands", "Darnassus"],
        source_location_alliance_ru: ["Внутренние земли", "Дарнасс"],
        source_location_horde_eng: ["Thunder Bluff", "Feralas"],
        source_location_horde_ru: ["Громовой Утёс", "Фералас"],
    },
    // Строка Excel 239; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Dusky Bracers",
        name_ru: "Мглистые наручи",
        id: 7378,
        spell_id: 9201,
        required_skill: 160,
        orange_end: 180,
        yellow_end: 190,
        green_end: 200,
        gray_at: 200,
        materials: {
            "4234": 16, // 16 × Толстая кожа / Heavy Leather
            "2325": 1, // 1 × Черная краска / Black Dye
            "4291": 2, // 2 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands", "Darnassus"],
        source_location_alliance_ru: ["Внутренние земли", "Дарнасс"],
        source_location_horde_eng: ["Thunder Bluff", "Feralas"],
        source_location_horde_ru: ["Громовой Утёс", "Фералас"],
    },
    // Строка Excel 240; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Gem-studded Leather Belt",
        name_ru: "Украшенный самоцветами кожаный пояс",
        id: 4262,
        spell_id: 3778,
        required_skill: 160,
        orange_end: 180,
        yellow_end: 190,
        green_end: 200,
        gray_at: 200,
        materials: {
            "4236": 4, // 4 × Обработанная тяжелая шкура / Cured Heavy Hide
            "5500": 2, // 2 × Радужная жемчужина / Iridescent Pearl
            "1529": 2, // 2 × Нефрит / Jade
            "3864": 1, // 1 × Цитрин / Citrine
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stranglethorn Vale"],
        source_location_alliance_ru: ["Тернистая долина"],
        source_location_horde_eng: ["Stranglethorn Vale"],
        source_location_horde_ru: ["Тернистая долина"],
    },
    // Строка Excel 241; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Barbaric Harness",
        name_ru: "Варварская портупея",
        id: 5739,
        spell_id: 6661,
        required_skill: 165,
        orange_end: 185,
        yellow_end: 195,
        green_end: 205,
        gray_at: 205,
        materials: {
            "4234": 14, // 14 × Толстая кожа / Heavy Leather
            "2321": 2, // 2 × Тонкая нить / Fine Thread
            "7071": 1, // 1 × Железная скоба / Iron Buckle
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands", "Darnassus"],
        source_location_alliance_ru: ["Внутренние земли", "Дарнасс"],
        source_location_horde_eng: ["Thunder Bluff", "Feralas"],
        source_location_horde_ru: ["Громовой Утёс", "Фералас"],
    },
    // Строка Excel 242; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Green Whelp Bracers",
        name_ru: "Наручи из чешуи зеленого дракончика",
        id: 7386,
        spell_id: 9202,
        required_skill: 165,
        orange_end: 185,
        yellow_end: 195,
        green_end: 205,
        gray_at: 205,
        materials: {
            "7392": 6, // 6 × Чешуя зеленого дракончика / Green Whelp Scale
            "4234": 8, // 8 × Толстая кожа / Heavy Leather
            "4291": 2, // 2 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Darnassus", "Desolace", "Feralas"],
        source_location_alliance_ru: ["Дарнасс", "Пустоши", "Фералас"],
        source_location_horde_eng: ["Undercity", "Desolace", "Feralas"],
        source_location_horde_ru: ["Подгород", "Пустоши", "Фералас"],
    },
    // Строка Excel 243; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Murloc Scale Bracers",
        name_ru: "Наручи из чешуи мурлока",
        id: 5783,
        spell_id: 6705,
        required_skill: 165,
        orange_end: 185,
        yellow_end: 195,
        green_end: 205,
        gray_at: 205,
        materials: {
            "5785": 16, // 16 × Толстая чешуя мурлока / Thick Murloc Scale
            "4236": 1, // 1 × Обработанная тяжелая шкура / Cured Heavy Hide
            "4234": 14, // 14 × Толстая кожа / Heavy Leather
            "4291": 1, // 1 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Пылевые топи", "Тернистая долина"],
        source_location_horde_eng: ["Stranglethorn Vale"],
        source_location_horde_ru: ["Тернистая долина"],
    },
    // Строка Excel 244; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Guardian Gloves",
        name_ru: "Перчатки стража",
        id: 5966,
        spell_id: 7156,
        required_skill: 165,
        orange_end: 185,
        yellow_end: 195,
        green_end: 205,
        gray_at: 205,
        materials: {
            "4234": 4, // 4 × Толстая кожа / Heavy Leather
            "4236": 1, // 1 × Обработанная тяжелая шкура / Cured Heavy Hide
            "4291": 1, // 1 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands", "Darnassus"],
        source_location_alliance_ru: ["Внутренние земли", "Дарнасс"],
        source_location_horde_eng: ["Thunder Bluff", "Feralas"],
        source_location_horde_ru: ["Громовой Утёс", "Фералас"],
    },
    // Строка Excel 245; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Dusky Belt",
        name_ru: "Мглистый пояс",
        id: 7387,
        spell_id: 9206,
        required_skill: 170,
        orange_end: 190,
        yellow_end: 200,
        green_end: 210,
        gray_at: 210,
        materials: {
            "4234": 10, // 10 × Толстая кожа / Heavy Leather
            "4305": 2, // 2 × Рулон шелка / Bolt of Silk Cloth
            "2325": 2, // 2 × Черная краска / Black Dye
            "7071": 1, // 1 × Железная скоба / Iron Buckle
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands", "Darnassus"],
        source_location_alliance_ru: ["Внутренние земли", "Дарнасс"],
        source_location_horde_eng: ["Thunder Bluff", "Feralas"],
        source_location_horde_ru: ["Громовой Утёс", "Фералас"],
    },
    // Строка Excel 246; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Thick Armor Kit",
        name_ru: "Накладки из плотной кожи",
        id: 8173,
        spell_id: 10487,
        required_skill: 175,
        orange_end: 195,
        yellow_end: 205,
        green_end: 215,
        gray_at: 215,
        materials: {
            "4304": 5, // 5 × Плотная кожа / Thick Leather
            "4291": 1, // 1 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands", "Darnassus"],
        source_location_alliance_ru: ["Внутренние земли", "Дарнасс"],
        source_location_horde_eng: ["Thunder Bluff", "Feralas"],
        source_location_horde_ru: ["Громовой Утёс", "Фералас"],
    },
    // Строка Excel 247; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Cured Thick Hide",
        name_ru: "Обработанная плотная шкура",
        id: 8172,
        spell_id: 10482,
        required_skill: 175,
        orange_end: 175,
        yellow_end: 175,
        green_end: 175,
        gray_at: 175,
        materials: {
            "8169": 1, // 1 × Плотная шкура / Thick Hide
            "8150": 1, // 1 × Глубокоскальная соль / Deeprock Salt
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands", "Darnassus"],
        source_location_alliance_ru: ["Внутренние земли", "Дарнасс"],
        source_location_horde_eng: ["Thunder Bluff", "Feralas"],
        source_location_horde_ru: ["Громовой Утёс", "Фералас"],
    },
    // Строка Excel 248; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Thick Leather",
        name_ru: "Плотная кожа",
        id: 4304,
        spell_id: 20650,
        required_skill: 175,
        orange_end: 175,
        yellow_end: 177,
        green_end: 180,
        gray_at: 180,
        materials: {
            "4234": 6, // 6 × Толстая кожа / Heavy Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands", "Darnassus"],
        source_location_alliance_ru: ["Внутренние земли", "Дарнасс"],
        source_location_horde_eng: ["Thunder Bluff", "Feralas"],
        source_location_horde_ru: ["Громовой Утёс", "Фералас"],
    },
    // Строка Excel 249; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Shadowskin Gloves",
        name_ru: "Тенекожаные перчатки",
        id: 18238,
        spell_id: 22711,
        required_skill: 175,
        orange_end: 185,
        yellow_end: 195,
        green_end: 205,
        gray_at: 205,
        materials: {
            "4304": 6, // 6 × Плотная кожа / Thick Leather
            "7428": 8, // 8 × Шкура тенекота / Shadowcat Hide
            "7971": 2, // 2 × Черная жемчужина / Black Pearl
            "4236": 2, // 2 × Обработанная тяжелая шкура / Cured Heavy Hide
            "1210": 4, // 4 × Камень теней / Shadowgem
            "8343": 1, // 1 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stranglethorn Vale"],
        source_location_alliance_ru: ["Тернистая долина"],
        source_location_horde_eng: ["Stranglethorn Vale"],
        source_location_horde_ru: ["Тернистая долина"],
    },
    // Строка Excel 250; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Nightscape Headband",
        name_ru: "Ночная головная повязка",
        id: 8176,
        spell_id: 10507,
        required_skill: 180,
        orange_end: 200,
        yellow_end: 210,
        green_end: 220,
        gray_at: 220,
        materials: {
            "4304": 5, // 5 × Плотная кожа / Thick Leather
            "4291": 2, // 2 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands", "Darnassus"],
        source_location_alliance_ru: ["Внутренние земли", "Дарнасс"],
        source_location_horde_eng: ["Thunder Bluff", "Feralas"],
        source_location_horde_ru: ["Громовой Утёс", "Фералас"],
    },
    // Строка Excel 251; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Nightscape Tunic",
        name_ru: "Ночной мундир",
        id: 8175,
        spell_id: 10499,
        required_skill: 180,
        orange_end: 200,
        yellow_end: 210,
        green_end: 220,
        gray_at: 220,
        materials: {
            "4304": 7, // 7 × Плотная кожа / Thick Leather
            "4291": 2, // 2 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands", "Darnassus"],
        source_location_alliance_ru: ["Внутренние земли", "Дарнасс"],
        source_location_horde_eng: ["Thunder Bluff", "Feralas"],
        source_location_horde_ru: ["Громовой Утёс", "Фералас"],
    },
    // Строка Excel 252; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Turtle Scale Gloves",
        name_ru: "Перчатки из черепашьего панциря",
        id: 8187,
        spell_id: 10509,
        required_skill: 180,
        orange_end: 200,
        yellow_end: 210,
        green_end: 220,
        gray_at: 220,
        materials: {
            "4304": 6, // 6 × Плотная кожа / Thick Leather
            "8167": 8, // 8 × Черепаший панцирь / Turtle Scale
            "8343": 1, // 1 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Feralas"],
        source_location_alliance_ru: ["Фералас"],
        source_location_horde_eng: ["Feralas"],
        source_location_horde_ru: ["Фералас"],
    },
    // Строка Excel 253; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Turtle Scale Breastplate",
        name_ru: "Кираса из черепашьего панциря",
        id: 8189,
        spell_id: 10511,
        required_skill: 185,
        orange_end: 205,
        yellow_end: 215,
        green_end: 225,
        gray_at: 225,
        materials: {
            "4304": 6, // 6 × Плотная кожа / Thick Leather
            "8167": 12, // 12 × Черепаший панцирь / Turtle Scale
            "8343": 1, // 1 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands", "Darnassus"],
        source_location_alliance_ru: ["Внутренние земли", "Дарнасс"],
        source_location_horde_eng: ["Thunder Bluff", "Feralas"],
        source_location_horde_ru: ["Громовой Утёс", "Фералас"],
    },
    // Строка Excel 254; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Turtle Scale Bracers",
        name_ru: "Наручи из черепашьего панциря",
        id: 8198,
        spell_id: 10518,
        required_skill: 185,
        orange_end: 205,
        yellow_end: 215,
        green_end: 225,
        gray_at: 225,
        materials: {
            "4304": 8, // 8 × Плотная кожа / Thick Leather
            "8167": 12, // 12 × Черепаший панцирь / Turtle Scale
            "8343": 1, // 1 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands", "Darnassus"],
        source_location_alliance_ru: ["Внутренние земли", "Дарнасс"],
        source_location_horde_eng: ["Thunder Bluff", "Feralas"],
        source_location_horde_ru: ["Громовой Утёс", "Фералас"],
    },
    // Строка Excel 255; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Nightscape Shoulders",
        name_ru: "Ночные наплечники",
        id: 8192,
        spell_id: 10516,
        required_skill: 185,
        orange_end: 205,
        yellow_end: 215,
        green_end: 225,
        gray_at: 225,
        materials: {
            "4304": 8, // 8 × Плотная кожа / Thick Leather
            "4338": 6, // 6 × Магическая ткань / Mageweave Cloth
            "4291": 3, // 3 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["The Hinterlands"],
        source_location_alliance_ru: ["Внутренние земли"],
        source_location_horde_eng: ["Feralas"],
        source_location_horde_ru: ["Фералас"],
    },
    // Строка Excel 256; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Quickdraw Quiver",
        name_ru: "Колчан быстрой тетивы",
        id: 8217,
        spell_id: 14930,
        required_skill: 200,
        orange_end: 220,
        yellow_end: 230,
        green_end: 240,
        gray_at: 240,
        materials: {
            "4304": 12, // 12 × Плотная кожа / Thick Leather
            "8172": 1, // 1 × Обработанная плотная шкура / Cured Thick Hide
            "8949": 1, // 1 × Эликсир Ловкости / Elixir of Agility
            "4291": 4, // 4 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands", "Darnassus"],
        source_location_alliance_ru: ["Внутренние земли", "Дарнасс"],
        source_location_horde_eng: ["Thunder Bluff", "Feralas"],
        source_location_horde_ru: ["Громовой Утёс", "Фералас"],
    },
    // Строка Excel 257; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Thick Leather Ammo Pouch",
        name_ru: "Подсумок из плотной кожи",
        id: 8218,
        spell_id: 14932,
        required_skill: 200,
        orange_end: 220,
        yellow_end: 230,
        green_end: 240,
        gray_at: 240,
        materials: {
            "4304": 10, // 10 × Плотная кожа / Thick Leather
            "8172": 1, // 1 × Обработанная плотная шкура / Cured Thick Hide
            "8951": 1, // 1 × Эликсир защиты / Elixir of Defense
            "4291": 6, // 6 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands", "Darnassus"],
        source_location_alliance_ru: ["Внутренние земли", "Дарнасс"],
        source_location_horde_eng: ["Thunder Bluff", "Feralas"],
        source_location_horde_ru: ["Громовой Утёс", "Фералас"],
    },
    // Строка Excel 258; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Nightscape Pants",
        name_ru: "Ночные штаны",
        id: 8193,
        spell_id: 10548,
        required_skill: 205,
        orange_end: 225,
        yellow_end: 235,
        green_end: 245,
        gray_at: 245,
        materials: {
            "4304": 14, // 14 × Плотная кожа / Thick Leather
            "4291": 4, // 4 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands"],
        source_location_alliance_ru: ["Внутренние земли"],
        source_location_horde_eng: ["Feralas"],
        source_location_horde_ru: ["Фералас"],
    },
    // Строка Excel 259; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Turtle Scale Helm",
        name_ru: "Шлем из черепашьего панциря",
        id: 8191,
        spell_id: 10552,
        required_skill: 205,
        orange_end: 225,
        yellow_end: 235,
        green_end: 245,
        gray_at: 245,
        materials: {
            "4304": 14, // 14 × Плотная кожа / Thick Leather
            "8167": 24, // 24 × Черепаший панцирь / Turtle Scale
            "8343": 1, // 1 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands"],
        source_location_alliance_ru: ["Внутренние земли"],
        source_location_horde_eng: ["Feralas"],
        source_location_horde_ru: ["Фералас"],
    },
    // Строка Excel 260; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Nightscape Boots",
        name_ru: "Ночные сапоги",
        id: 8197,
        spell_id: 10558,
        required_skill: 210,
        orange_end: 230,
        yellow_end: 240,
        green_end: 250,
        gray_at: 250,
        materials: {
            "4304": 16, // 16 × Плотная кожа / Thick Leather
            "8343": 2, // 2 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands"],
        source_location_alliance_ru: ["Внутренние земли"],
        source_location_horde_eng: ["Feralas"],
        source_location_horde_ru: ["Фералас"],
    },
    // Строка Excel 261; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Turtle Scale Leggings",
        name_ru: "Поножи из черепашьего панциря",
        id: 8185,
        spell_id: 10556,
        required_skill: 210,
        orange_end: 230,
        yellow_end: 240,
        green_end: 250,
        gray_at: 250,
        materials: {
            "4304": 14, // 14 × Плотная кожа / Thick Leather
            "8167": 28, // 28 × Черепаший панцирь / Turtle Scale
            "8343": 1, // 1 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands"],
        source_location_alliance_ru: ["Внутренние земли"],
        source_location_horde_eng: ["Feralas"],
        source_location_horde_ru: ["Фералас"],
    },
    // Строка Excel 262; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Rugged Leather",
        name_ru: "Грубая кожа",
        id: 8170,
        spell_id: 22331,
        required_skill: 225,
        orange_end: 225,
        yellow_end: 225,
        green_end: 225,
        gray_at: 225,
        materials: {
            "4304": 6, // 6 × Плотная кожа / Thick Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands"],
        source_location_alliance_ru: ["Внутренние земли"],
        source_location_horde_eng: ["Feralas"],
        source_location_horde_ru: ["Фералас"],
    },
    // Строка Excel 263; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Rugged Armor Kit",
        name_ru: "Накладки из грубой кожи",
        id: 15564,
        spell_id: 19058,
        required_skill: 225,
        orange_end: 225,
        yellow_end: 235,
        green_end: 245,
        gray_at: 245,
        materials: {
            "8170": 5, // 5 × Грубая кожа / Rugged Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands"],
        source_location_alliance_ru: ["Внутренние земли"],
        source_location_horde_eng: ["Feralas"],
        source_location_horde_ru: ["Фералас"],
    },
    // Строка Excel 264; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Cured Rugged Hide",
        name_ru: "Обработанная грубая шкура",
        id: 15407,
        spell_id: 19047,
        required_skill: 225,
        orange_end: 225,
        yellow_end: 230,
        green_end: 235,
        gray_at: 235,
        materials: {
            "8171": 1, // 1 × Прочная шкура / Rugged Hide
            "15409": 1, // 1 × Очищенная глубокоскальная соль / Refined Deeprock Salt
        },
        output_quantity: 2,
        source: "Teacher",
        source_location_alliance_eng: ["The Hinterlands"],
        source_location_alliance_ru: ["Внутренние земли"],
        source_location_horde_eng: ["Feralas"],
        source_location_horde_ru: ["Фералас"],
    },
    // Строка Excel 265; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Wicked Leather Gauntlets",
        name_ru: "Гибельные кожаные рукавицы",
        id: 15083,
        spell_id: 19049,
        required_skill: 235,
        orange_end: 255,
        yellow_end: 265,
        green_end: 275,
        gray_at: 275,
        materials: {
            "8170": 8, // 8 × Грубая кожа / Rugged Leather
            "2325": 1, // 1 × Черная краска / Black Dye
            "14341": 1, // 1 × Руническая нить / Rune Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Western Plaguelands"],
        source_location_alliance_ru: ["Западные Чумные земли"],
        source_location_horde_eng: ["Western Plaguelands", "Tirisfal Glades"],
        source_location_horde_ru: ["Западные Чумные земли", "Тирисфальские леса"],
    },
    // Строка Excel 266; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Tooled Leather Armor",
        name_ru: "Выделанные кожаные доспехи",
        id: 252552,
        spell_id: 1255030,
        required_skill: 255,
        orange_end: 275,
        yellow_end: 285,
        green_end: 295,
        gray_at: 295,
        materials: {
            "8170": 16, // 16 × Грубая кожа / Rugged Leather
            "14341": 1, // 1 × Руническая нить / Rune Thread
            "6261": 3, // 3 × Оранжевая краска / Orange Dye
            "15407": 2, // 2 × Обработанная грубая шкура / Cured Rugged Hide
            "13423": 6, // 6 × Масло каменного угря / Stonescale Oil
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Mount Hyjal"],
        source_location_alliance_ru: ["Гора Хиджал"],
        source_location_horde_eng: ["Mount Hyjal"],
        source_location_horde_ru: ["Гора Хиджал"],
    },
    // Строка Excel 267; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Heavy Scorpid Bracers",
        name_ru: "Наручи из толстой чешуи скорпида",
        id: 15077,
        spell_id: 19048,
        required_skill: 255,
        orange_end: 250,
        yellow_end: 260,
        green_end: 270,
        gray_at: 270,
        materials: {
            "8170": 4, // 4 × Грубая кожа / Rugged Leather
            "15408": 4, // 4 × Толстая чешуя скорпида / Heavy Scorpid Scale
            "14341": 1, // 1 × Руническая нить / Rune Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Silithus"],
        source_location_alliance_ru: ["Силитус"],
        source_location_horde_eng: ["Silithus"],
        source_location_horde_ru: ["Силитус"],
    },
    // Строка Excel 268; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Runic Leather Headband",
        name_ru: "Руническая кожаная головная повязка",
        id: 15094,
        spell_id: 19082,
        required_skill: 265,
        orange_end: 285,
        yellow_end: 295,
        green_end: 305,
        gray_at: 305,
        materials: {
            "8170": 14, // 14 × Грубая кожа / Rugged Leather
            "14047": 10, // 10 × Рунная ткань / Runecloth
            "14341": 1, // 1 × Руническая нить / Rune Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Eastern Plaguelands"],
        source_location_alliance_ru: ["Восточные Чумные земли"],
        source_location_horde_eng: ["Eastern Plaguelands"],
        source_location_horde_ru: ["Восточные Чумные земли"],
    },
    // Строка Excel 269; реагенты: RecipeData.lua.
    {
        profession: "leatherworking",
        name_eng: "Supple Scorpid Vest",
        name_ru: "Удобный жилет из чешуи скорпида",
        id: 252599,
        spell_id: 1254974,
        required_skill: 270,
        orange_end: 290,
        yellow_end: 300,
        green_end: 310,
        gray_at: 310,
        materials: {
            "8170": 20, // 20 × Грубая кожа / Rugged Leather
            "15408": 10, // 10 × Толстая чешуя скорпида / Heavy Scorpid Scale
            "14341": 1, // 1 × Руническая нить / Rune Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Mount Hyjal"],
        source_location_alliance_ru: ["Гора Хиджал"],
        source_location_horde_eng: ["Mount Hyjal"],
        source_location_horde_ru: ["Гора Хиджал"],
    },
    // Строка Excel 270; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "leatherworking",
        name_eng: "Heavy Scorpid Helm",
        name_ru: "Шлем из толстой чешуи скорпида",
        id: 15080,
        spell_id: 19088,
        required_skill: 270,
        orange_end: 290,
        yellow_end: 300,
        green_end: 310,
        gray_at: 310,
        materials: {
            "8170": 8, // 8 × Грубая кожа / Rugged Leather
            "15408": 12, // 12 × Толстая чешуя скорпида / Heavy Scorpid Scale
            "15407": 1, // 1 × Обработанная грубая шкура / Cured Rugged Hide
            "14341": 1, // 1 × Руническая нить / Rune Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Silithus"],
        source_location_alliance_ru: ["Силитус"],
        source_location_horde_eng: ["Silithus"],
        source_location_horde_ru: ["Силитус"],
    },
    // blacksmithing
    // Строка Excel 271; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Rough Weightstone",
        name_ru: "Грубое грузило",
        id: 3239,
        spell_id: 3115,
        required_skill: 1,
        orange_end: 15,
        yellow_end: 35,
        green_end: 55,
        gray_at: 55,
        materials: {
            "2835": 1, // 1 × Грубый камень / Rough Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dun Morogh", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Дун Морог", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 272; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Rough Sharpening Stone",
        name_ru: "Грубое точило",
        id: 2862,
        spell_id: 2660,
        required_skill: 1,
        orange_end: 15,
        yellow_end: 35,
        green_end: 55,
        gray_at: 55,
        materials: {
            "2835": 1, // 1 × Грубый камень / Rough Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dun Morogh", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Дун Морог", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 273; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Rough Copper Vest",
        name_ru: "Грубый медный жилет",
        id: 10421,
        spell_id: 12260,
        required_skill: 1,
        orange_end: 15,
        yellow_end: 35,
        green_end: 55,
        gray_at: 55,
        materials: {
            "2840": 4, // 4 × Медный слиток / Copper Bar
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dun Morogh", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Дун Морог", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 274; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Copper Bracers",
        name_ru: "Медные наручи",
        id: 2853,
        spell_id: 2663,
        required_skill: 1,
        orange_end: 20,
        yellow_end: 40,
        green_end: 60,
        gray_at: 60,
        materials: {
            "2840": 2, // 2 × Медный слиток / Copper Bar
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dun Morogh", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Дун Морог", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 275; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Copper Rod",
        name_ru: "Медный жезл",
        id: 6217,
        spell_id: 1245287,
        required_skill: 1,
        orange_end: 10,
        yellow_end: 12,
        green_end: 15,
        gray_at: 15,
        materials: {
            "2840": 1, // 1 × Медный слиток / Copper Bar
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dun Morogh", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Дун Морог", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 276; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Copper Mace",
        name_ru: "Медная палица",
        id: 2844,
        spell_id: 2737,
        required_skill: 15,
        orange_end: 55,
        yellow_end: 75,
        green_end: 95,
        gray_at: 95,
        materials: {
            "2840": 6, // 6 × Медный слиток / Copper Bar
            "2880": 1, // 1 × Слабый плавень / Weak Flux
            "2589": 2, // 2 × Льняной материал / Linen Cloth
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Dun Morogh", "Riverglades", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дун Морог", "Лесоречье", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 277; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Copper Chain Pants",
        name_ru: "Медные плетеные штаны",
        id: 2852,
        spell_id: 2662,
        required_skill: 15,
        orange_end: 50,
        yellow_end: 70,
        green_end: 90,
        gray_at: 90,
        materials: {
            "2840": 4, // 4 × Медный слиток / Copper Bar
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Dun Morogh", "Riverglades", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дун Морог", "Лесоречье", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 278; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Sharpening Wheel",
        name_ru: "Круг для заточки",
        id: 279944,
        spell_id: 1230171,
        required_skill: 20,
        orange_end: 20,
        yellow_end: 22,
        green_end: 25,
        gray_at: 25,
        materials: {
            "2835": 1, // 1 × Грубый камень / Rough Stone
            "2840": 1, // 1 × Медный слиток / Copper Bar
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Dun Morogh", "Riverglades", "Zephras Isle", "Ironforge", "Duskwood", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дун Морог", "Лесоречье", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тирисфальские леса"],
    },
    // Строка Excel 279; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Copper Chain Boots",
        name_ru: "Медные плетеные сапоги",
        id: 3469,
        spell_id: 3319,
        required_skill: 20,
        orange_end: 60,
        yellow_end: 80,
        green_end: 100,
        gray_at: 100,
        materials: {
            "2840": 8, // 8 × Медный слиток / Copper Bar
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Dun Morogh", "Riverglades", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дун Морог", "Лесоречье", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 280; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Copper Axe",
        name_ru: "Медный топор",
        id: 2845,
        spell_id: 2738,
        required_skill: 20,
        orange_end: 60,
        yellow_end: 80,
        green_end: 100,
        gray_at: 100,
        materials: {
            "2840": 6, // 6 × Медный слиток / Copper Bar
            "2880": 1, // 1 × Слабый плавень / Weak Flux
            "2589": 2, // 2 × Льняной материал / Linen Cloth
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Dun Morogh", "Riverglades", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дун Морог", "Лесоречье", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 281; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Rough Grinding Stone",
        name_ru: "Грубый шлифовальный камень",
        id: 3470,
        spell_id: 3320,
        required_skill: 25,
        orange_end: 45,
        yellow_end: 65,
        green_end: 85,
        gray_at: 85,
        materials: {
            "2835": 2, // 2 × Грубый камень / Rough Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Dun Morogh", "Riverglades", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дун Морог", "Лесоречье", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 282; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Copper Dagger",
        name_ru: "Медный кинжал",
        id: 7166,
        spell_id: 8880,
        required_skill: 25,
        orange_end: 65,
        yellow_end: 85,
        green_end: 105,
        gray_at: 105,
        materials: {
            "2840": 6, // 6 × Медный слиток / Copper Bar
            "2880": 1, // 1 × Слабый плавень / Weak Flux
            "3470": 1, // 1 × Грубый шлифовальный камень / Rough Grinding Stone
            "2318": 1, // 1 × Тонкая кожа / Light Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Dun Morogh", "Riverglades", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дун Морог", "Лесоречье", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 283; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Copper Claymore",
        name_ru: "Медный клеймор",
        id: 7955,
        spell_id: 9983,
        required_skill: 25,
        orange_end: 65,
        yellow_end: 85,
        green_end: 105,
        gray_at: 105,
        materials: {
            "2840": 10, // 10 × Медный слиток / Copper Bar
            "2880": 2, // 2 × Слабый плавень / Weak Flux
            "3470": 1, // 1 × Грубый шлифовальный камень / Rough Grinding Stone
            "2318": 1, // 1 × Тонкая кожа / Light Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Dun Morogh", "Riverglades", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дун Морог", "Лесоречье", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 284; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Copper Shortsword",
        name_ru: "Медный короткий меч",
        id: 2847,
        spell_id: 2739,
        required_skill: 25,
        orange_end: 65,
        yellow_end: 85,
        green_end: 105,
        gray_at: 105,
        materials: {
            "2840": 6, // 6 × Медный слиток / Copper Bar
            "2880": 1, // 1 × Слабый плавень / Weak Flux
            "2589": 2, // 2 × Льняной материал / Linen Cloth
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Dun Morogh", "Riverglades", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дун Морог", "Лесоречье", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 285; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Copper Battle Axe",
        name_ru: "Медный боевой топор",
        id: 3488,
        spell_id: 3293,
        required_skill: 30,
        orange_end: 70,
        yellow_end: 90,
        green_end: 110,
        gray_at: 110,
        materials: {
            "2840": 12, // 12 × Медный слиток / Copper Bar
            "2880": 2, // 2 × Слабый плавень / Weak Flux
            "774": 2, // 2 × Малахит / Malachite
            "3470": 2, // 2 × Грубый шлифовальный камень / Rough Grinding Stone
            "2318": 2, // 2 × Тонкая кожа / Light Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Dun Morogh", "Riverglades", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дун Морог", "Лесоречье", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 286; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Copper Chain Belt",
        name_ru: "Медный плетеный пояс",
        id: 2851,
        spell_id: 2661,
        required_skill: 30,
        orange_end: 70,
        yellow_end: 90,
        green_end: 110,
        gray_at: 110,
        materials: {
            "2840": 6, // 6 × Медный слиток / Copper Bar
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Dun Morogh", "Riverglades", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дун Морог", "Лесоречье", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 287; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Gemmed Copper Boots",
        name_ru: "Инкрустированные медные сапоги",
        id: 250620,
        spell_id: 1252229,
        required_skill: 35,
        orange_end: 40,
        yellow_end: 40,
        green_end: 40,
        gray_at: 40,
        materials: {
            "2840": 2, // 2 × Медный слиток / Copper Bar
            "818": 2, // 2 × Тигровый глаз / Tigerseye
            "774": 2, // 2 × Малахит / Malachite
            "2318": 4, // 4 × Тонкая кожа / Light Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Dun Morogh", "Riverglades", "Zephras Isle", "Ironforge", "Duskwood", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дун Морог", "Лесоречье", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тирисфальские леса"],
    },
    // Строка Excel 288; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Runed Copper Gauntlets",
        name_ru: "Рунические медные рукавицы",
        id: 3472,
        spell_id: 3323,
        required_skill: 35,
        orange_end: 75,
        yellow_end: 95,
        green_end: 115,
        gray_at: 115,
        materials: {
            "2840": 8, // 8 × Медный слиток / Copper Bar
            "3470": 2, // 2 × Грубый шлифовальный камень / Rough Grinding Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Dun Morogh", "Riverglades", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дун Морог", "Лесоречье", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 289; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Runed Copper Pants",
        name_ru: "Рунические медные штаны",
        id: 3473,
        spell_id: 3324,
        required_skill: 35,
        orange_end: 75,
        yellow_end: 95,
        green_end: 115,
        gray_at: 115,
        materials: {
            "2840": 8, // 8 × Медный слиток / Copper Bar
            "2320": 3, // 3 × Грубая нить / Coarse Thread
            "3470": 3, // 3 × Грубый шлифовальный камень / Rough Grinding Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Dun Morogh", "Riverglades", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дун Морог", "Лесоречье", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 290; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Glowing Copper Boots",
        name_ru: "Сияющие медные сапоги",
        id: 250482,
        spell_id: 1252231,
        required_skill: 35,
        orange_end: 40,
        yellow_end: 40,
        green_end: 40,
        gray_at: 40,
        materials: {
            "2840": 2, // 2 × Медный слиток / Copper Bar
            "10938": 4, // 4 × Малая магическая субстанция / Lesser Magic Essence
            "2318": 2, // 2 × Тонкая кожа / Light Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Dun Morogh", "Riverglades", "Zephras Isle", "Ironforge", "Duskwood", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дун Морог", "Лесоречье", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тирисфальские леса"],
    },
    // Строка Excel 291; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Strange Copper Boots",
        name_ru: "Странные медные сапоги",
        id: 250621,
        spell_id: 1252230,
        required_skill: 35,
        orange_end: 40,
        yellow_end: 40,
        green_end: 40,
        gray_at: 40,
        materials: {
            "2840": 2, // 2 × Медный слиток / Copper Bar
            "10940": 4, // 4 × Странная пыль / Strange Dust
            "2318": 2, // 2 × Тонкая кожа / Light Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Dun Morogh", "Riverglades", "Zephras Isle", "Ironforge", "Duskwood", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дун Морог", "Лесоречье", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тирисфальские леса"],
    },
    // Строка Excel 292; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Coarse Weightstone",
        name_ru: "Зернистое грузило",
        id: 3240,
        spell_id: 3116,
        required_skill: 40,
        orange_end: 40,
        yellow_end: 47,
        green_end: 55,
        gray_at: 55,
        materials: {
            "2836": 1, // 1 × Необработанный камень / Coarse Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Dun Morogh", "Riverglades", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дун Морог", "Лесоречье", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 293; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Coarse Sharpening Stone",
        name_ru: "Зернистое точило",
        id: 2863,
        spell_id: 2665,
        required_skill: 40,
        orange_end: 40,
        yellow_end: 47,
        green_end: 55,
        gray_at: 55,
        materials: {
            "2836": 1, // 1 × Необработанный камень / Coarse Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Dun Morogh", "Riverglades", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дун Морог", "Лесоречье", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 294; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Heavy Copper Maul",
        name_ru: "Тяжелая медная кувалда",
        id: 6214,
        spell_id: 7408,
        required_skill: 40,
        orange_end: 80,
        yellow_end: 100,
        green_end: 120,
        gray_at: 120,
        materials: {
            "2840": 12, // 12 × Медный слиток / Copper Bar
            "2880": 2, // 2 × Слабый плавень / Weak Flux
            "2318": 2, // 2 × Тонкая кожа / Light Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Dun Morogh", "Riverglades", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дун Морог", "Лесоречье", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 295; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Runed Copper Belt",
        name_ru: "Рунический медный пояс",
        id: 2857,
        spell_id: 2666,
        required_skill: 45,
        orange_end: 85,
        yellow_end: 105,
        green_end: 125,
        gray_at: 125,
        materials: {
            "2840": 10, // 10 × Медный слиток / Copper Bar
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Dun Morogh", "Riverglades", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дун Морог", "Лесоречье", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 296; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Thick War Axe",
        name_ru: "Утолщенная секира",
        id: 3489,
        spell_id: 3294,
        required_skill: 45,
        orange_end: 85,
        yellow_end: 105,
        green_end: 125,
        gray_at: 125,
        materials: {
            "2840": 10, // 10 × Медный слиток / Copper Bar
            "2880": 2, // 2 × Слабый плавень / Weak Flux
            "2842": 2, // 2 × Серебряный слиток / Silver Bar
            "3470": 2, // 2 × Грубый шлифовальный камень / Rough Grinding Stone
            "2318": 2, // 2 × Тонкая кожа / Light Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Dun Morogh", "Riverglades", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дун Морог", "Лесоречье", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 297; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Coarse Grinding Stone",
        name_ru: "Зернистый шлифовальный камень",
        id: 3478,
        spell_id: 3326,
        required_skill: 50,
        orange_end: 50,
        yellow_end: 70,
        green_end: 90,
        gray_at: 90,
        materials: {
            "2836": 2, // 2 × Необработанный камень / Coarse Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Dun Morogh", "Riverglades", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дун Морог", "Лесоречье", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 298; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Runed Copper Bracers",
        name_ru: "Рунические медные наручи",
        id: 2854,
        spell_id: 2664,
        required_skill: 65,
        orange_end: 90,
        yellow_end: 102,
        green_end: 115,
        gray_at: 115,
        materials: {
            "2840": 10, // 10 × Медный слиток / Copper Bar
            "3470": 3, // 3 × Грубый шлифовальный камень / Rough Grinding Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 299; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Rough Bronze Boots",
        name_ru: "Грубые бронзовые сапоги",
        id: 6350,
        spell_id: 7817,
        required_skill: 70,
        orange_end: 100,
        yellow_end: 115,
        green_end: 130,
        gray_at: 130,
        materials: {
            "2841": 6, // 6 × Бронзовый слиток / Bronze Bar
            "3470": 6, // 6 × Грубый шлифовальный камень / Rough Grinding Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 300; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Heavy Copper Broadsword",
        name_ru: "Тяжелый медный палаш",
        id: 3487,
        spell_id: 3292,
        required_skill: 70,
        orange_end: 110,
        yellow_end: 130,
        green_end: 150,
        gray_at: 150,
        materials: {
            "2840": 14, // 14 × Медный слиток / Copper Bar
            "2880": 2, // 2 × Слабый плавень / Weak Flux
            "818": 2, // 2 × Тигровый глаз / Tigerseye
            "2319": 2, // 2 × Жесткая кожа / Medium Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 301; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Silver Skeleton Key",
        name_ru: "Серебряная отмычка",
        id: 15869,
        spell_id: 19666,
        required_skill: 75,
        orange_end: 75,
        yellow_end: 85,
        green_end: 95,
        gray_at: 95,
        materials: {
            "2842": 1, // 1 × Серебряный слиток / Silver Bar
            "3470": 1, // 1 × Грубый шлифовальный камень / Rough Grinding Stone
        },
        output_quantity: 2,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 302; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Silver Rod",
        name_ru: "Серебряный жезл",
        id: 6338,
        spell_id: 7818,
        required_skill: 75,
        orange_end: 80,
        yellow_end: 82,
        green_end: 85,
        gray_at: 85,
        materials: {
            "2842": 1, // 1 × Серебряный слиток / Silver Bar
            "3470": 2, // 2 × Грубый шлифовальный камень / Rough Grinding Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 303; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Big Bronze Knife",
        name_ru: "Большой бронзовый нож",
        id: 3848,
        spell_id: 3491,
        required_skill: 80,
        orange_end: 110,
        yellow_end: 125,
        green_end: 140,
        gray_at: 140,
        materials: {
            "2841": 6, // 6 × Бронзовый слиток / Bronze Bar
            "2880": 4, // 4 × Слабый плавень / Weak Flux
            "3470": 2, // 2 × Грубый шлифовальный камень / Rough Grinding Stone
            "818": 1, // 1 × Тигровый глаз / Tigerseye
            "2319": 1, // 1 × Жесткая кожа / Medium Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 304; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Rough Bronze Cuirass",
        name_ru: "Грубая бронзовая кираса",
        id: 2866,
        spell_id: 2670,
        required_skill: 80,
        orange_end: 120,
        yellow_end: 135,
        green_end: 150,
        gray_at: 150,
        materials: {
            "2841": 7, // 7 × Бронзовый слиток / Bronze Bar
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 305; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Rough Bronze Leggings",
        name_ru: "Грубые бронзовые поножи",
        id: 2865,
        spell_id: 2668,
        required_skill: 80,
        orange_end: 120,
        yellow_end: 135,
        green_end: 150,
        gray_at: 150,
        materials: {
            "2841": 6, // 6 × Бронзовый слиток / Bronze Bar
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 306; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Bronze Mace",
        name_ru: "Бронзовая палица",
        id: 2848,
        spell_id: 2740,
        required_skill: 85,
        orange_end: 115,
        yellow_end: 130,
        green_end: 145,
        gray_at: 145,
        materials: {
            "2841": 6, // 6 × Бронзовый слиток / Bronze Bar
            "2880": 4, // 4 × Слабый плавень / Weak Flux
            "2319": 1, // 1 × Жесткая кожа / Medium Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 307; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Rough Bronze Shoulders",
        name_ru: "Грубые бронзовые наплечники",
        id: 3480,
        spell_id: 3328,
        required_skill: 85,
        orange_end: 115,
        yellow_end: 130,
        green_end: 145,
        gray_at: 145,
        materials: {
            "2841": 5, // 5 × Бронзовый слиток / Bronze Bar
            "1210": 1, // 1 × Камень теней / Shadowgem
            "3478": 1, // 1 × Зернистый шлифовальный камень / Coarse Grinding Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 308; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Pearl-handled Dagger",
        name_ru: "Кинжал с жемчужной рукояткой",
        id: 5540,
        spell_id: 6517,
        required_skill: 85,
        orange_end: 115,
        yellow_end: 130,
        green_end: 145,
        gray_at: 145,
        materials: {
            "2841": 6, // 6 × Бронзовый слиток / Bronze Bar
            "3466": 1, // 1 × Сильный плавень / Strong Flux
            "5498": 2, // 2 × Маленькая блестящая жемчужина / Small Lustrous Pearl
            "3478": 2, // 2 × Зернистый шлифовальный камень / Coarse Grinding Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 309; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Bronze Axe",
        name_ru: "Бронзовый топор",
        id: 2849,
        spell_id: 2741,
        required_skill: 90,
        orange_end: 120,
        yellow_end: 135,
        green_end: 150,
        gray_at: 150,
        materials: {
            "2841": 7, // 7 × Бронзовый слиток / Bronze Bar
            "2880": 4, // 4 × Слабый плавень / Weak Flux
            "2319": 1, // 1 × Жесткая кожа / Medium Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 310; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Bronze Shortsword",
        name_ru: "Бронзовый короткий меч",
        id: 2850,
        spell_id: 2742,
        required_skill: 95,
        orange_end: 125,
        yellow_end: 140,
        green_end: 155,
        gray_at: 155,
        materials: {
            "2841": 5, // 5 × Бронзовый слиток / Bronze Bar
            "2880": 4, // 4 × Слабый плавень / Weak Flux
            "2319": 2, // 2 × Жесткая кожа / Medium Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 311; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Patterned Bronze Bracers",
        name_ru: "Украшенные узором бронзовые наручи",
        id: 2868,
        spell_id: 2672,
        required_skill: 95,
        orange_end: 125,
        yellow_end: 140,
        green_end: 155,
        gray_at: 155,
        materials: {
            "2841": 5, // 5 × Бронзовый слиток / Bronze Bar
            "3478": 2, // 2 × Зернистый шлифовальный камень / Coarse Grinding Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 312; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Bronze Warhammer",
        name_ru: "Бронзовый боевой молот",
        id: 7956,
        spell_id: 9985,
        required_skill: 100,
        orange_end: 155,
        yellow_end: 170,
        green_end: 185,
        gray_at: 185,
        materials: {
            "2841": 8, // 8 × Бронзовый слиток / Bronze Bar
            "3466": 1, // 1 × Сильный плавень / Strong Flux
            "2319": 1, // 1 × Жесткая кожа / Medium Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 313; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Heavy Weightstone",
        name_ru: "Тяжелое грузило",
        id: 3241,
        spell_id: 3117,
        required_skill: 100,
        orange_end: 100,
        yellow_end: 107,
        green_end: 115,
        gray_at: 115,
        materials: {
            "2838": 1, // 1 × Тяжелый камень / Heavy Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 314; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Heavy Sharpening Stone",
        name_ru: "Тяжелое точило",
        id: 2871,
        spell_id: 2674,
        required_skill: 100,
        orange_end: 100,
        yellow_end: 107,
        green_end: 115,
        gray_at: 115,
        materials: {
            "2838": 1, // 1 × Тяжелый камень / Heavy Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 315; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Heavy Grinding Stone",
        name_ru: "Тяжелый шлифовальный камень",
        id: 3486,
        spell_id: 3337,
        required_skill: 100,
        orange_end: 100,
        yellow_end: 112,
        green_end: 125,
        gray_at: 125,
        materials: {
            "2838": 3, // 3 × Тяжелый камень / Heavy Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 316; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Bronze Greatsword",
        name_ru: "Бронзовый длинный меч",
        id: 7957,
        spell_id: 9986,
        required_skill: 105,
        orange_end: 135,
        yellow_end: 150,
        green_end: 165,
        gray_at: 165,
        materials: {
            "2841": 12, // 12 × Бронзовый слиток / Bronze Bar
            "3466": 2, // 2 × Сильный плавень / Strong Flux
            "2319": 2, // 2 × Жесткая кожа / Medium Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 317; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Silvered Bronze Boots",
        name_ru: "Посеребренные бронзовые сапоги",
        id: 3482,
        spell_id: 3331,
        required_skill: 105,
        orange_end: 135,
        yellow_end: 150,
        green_end: 165,
        gray_at: 165,
        materials: {
            "2841": 6, // 6 × Бронзовый слиток / Bronze Bar
            "2842": 1, // 1 × Серебряный слиток / Silver Bar
            "3478": 2, // 2 × Зернистый шлифовальный камень / Coarse Grinding Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 318; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Heavy Bronze Mace",
        name_ru: "Тяжелая бронзовая палица",
        id: 3491,
        spell_id: 3296,
        required_skill: 105,
        orange_end: 135,
        yellow_end: 150,
        green_end: 165,
        gray_at: 165,
        materials: {
            "2841": 8, // 8 × Бронзовый слиток / Bronze Bar
            "3466": 1, // 1 × Сильный плавень / Strong Flux
            "1206": 1, // 1 × Моховой агат / Moss Agate
            "1210": 1, // 1 × Камень теней / Shadowgem
            "3478": 2, // 2 × Зернистый шлифовальный камень / Coarse Grinding Stone
            "2319": 2, // 2 × Жесткая кожа / Medium Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 319; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Bronze Battle Axe",
        name_ru: "Бронзовый боевой топор",
        id: 7958,
        spell_id: 9987,
        required_skill: 110,
        orange_end: 140,
        yellow_end: 155,
        green_end: 170,
        gray_at: 170,
        materials: {
            "2841": 14, // 14 × Бронзовый слиток / Bronze Bar
            "3466": 1, // 1 × Сильный плавень / Strong Flux
            "2319": 2, // 2 × Жесткая кожа / Medium Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 320; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Silvered Bronze Gauntlets",
        name_ru: "Посеребренные бронзовые рукавицы",
        id: 3483,
        spell_id: 3333,
        required_skill: 110,
        orange_end: 140,
        yellow_end: 155,
        green_end: 170,
        gray_at: 170,
        materials: {
            "2841": 8, // 8 × Бронзовый слиток / Bronze Bar
            "2842": 1, // 1 × Серебряный слиток / Silver Bar
            "3478": 2, // 2 × Зернистый шлифовальный камень / Coarse Grinding Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 321; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Shining Silver Breastplate",
        name_ru: "Сияющая серебряная кираса",
        id: 2870,
        spell_id: 2675,
        required_skill: 120,
        orange_end: 150,
        yellow_end: 165,
        green_end: 180,
        gray_at: 180,
        materials: {
            "2841": 20, // 20 × Бронзовый слиток / Bronze Bar
            "1206": 2, // 2 × Моховой агат / Moss Agate
            "1705": 2, // 2 × Малый лунный камень / Lesser Moonstone
            "5500": 2, // 2 × Радужная жемчужина / Iridescent Pearl
            "2842": 4, // 4 × Серебряный слиток / Silver Bar
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 322; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Iron Buckle",
        name_ru: "Железная скоба",
        id: 7071,
        spell_id: 8768,
        required_skill: 125,
        orange_end: 125,
        yellow_end: 127,
        green_end: 130,
        gray_at: 130,
        materials: {
            "3575": 1, // 1 × Железный слиток / Iron Bar
        },
        output_quantity: 2,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 323; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Golden Skeleton Key",
        name_ru: "Золотая отмычка",
        id: 15870,
        spell_id: 19667,
        required_skill: 125,
        orange_end: 125,
        yellow_end: 135,
        green_end: 145,
        gray_at: 145,
        materials: {
            "3577": 1, // 1 × Золотой слиток / Gold Bar
            "3486": 1, // 1 × Тяжелый шлифовальный камень / Heavy Grinding Stone
        },
        output_quantity: 2,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 324; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Golden Rod",
        name_ru: "Золотой жезл",
        id: 11128,
        spell_id: 14379,
        required_skill: 125,
        orange_end: 130,
        yellow_end: 132,
        green_end: 135,
        gray_at: 135,
        materials: {
            "3577": 1, // 1 × Золотой слиток / Gold Bar
            "3478": 2, // 2 × Зернистый шлифовальный камень / Coarse Grinding Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Stranglethorn Vale", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тернистая долина", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 325; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Green Iron Leggings",
        name_ru: "Зеленые железные поножи",
        id: 3842,
        spell_id: 3506,
        required_skill: 130,
        orange_end: 155,
        yellow_end: 167,
        green_end: 180,
        gray_at: 180,
        materials: {
            "3575": 8, // 8 × Железный слиток / Iron Bar
            "3486": 1, // 1 × Тяжелый шлифовальный камень / Heavy Grinding Stone
            "2605": 1, // 1 × Зеленая краска / Green Dye
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Ironforge", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Альтеракские горы", "Стальгорн", "Тернистая долина"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 326; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "blacksmithing",
        name_eng: "Solid Iron Maul",
        name_ru: "Прочная железная кувалда",
        id: 3851,
        spell_id: 3494,
        required_skill: 130,
        orange_end: 155,
        yellow_end: 167,
        green_end: 180,
        gray_at: 180,
        materials: {
            "3575": 8, // 8 × Железный слиток / Iron Bar
            "3466": 2, // 2 × Сильный плавень / Strong Flux
            "3486": 1, // 1 × Тяжелый шлифовальный камень / Heavy Grinding Stone
            "2842": 4, // 4 × Серебряный слиток / Silver Bar
            "4234": 2, // 2 × Толстая кожа / Heavy Leather
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Badlands", "Arathi Highlands"],
        source_location_alliance_ru: ["Бесплодные земли", "Нагорье Арати"],
        source_location_horde_eng: ["Badlands", "Desolace"],
        source_location_horde_ru: ["Бесплодные земли", "Пустоши"],
    },
    // Строка Excel 327; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Hardened Iron Shortsword",
        name_ru: "Закаленный железный короткий меч",
        id: 3849,
        spell_id: 3492,
        required_skill: 135,
        orange_end: 160,
        yellow_end: 172,
        green_end: 185,
        gray_at: 185,
        materials: {
            "3575": 6, // 6 × Железный слиток / Iron Bar
            "3466": 2, // 2 × Сильный плавень / Strong Flux
            "3486": 1, // 1 × Тяжелый шлифовальный камень / Heavy Grinding Stone
            "1705": 2, // 2 × Малый лунный камень / Lesser Moonstone
            "4234": 3, // 3 × Толстая кожа / Heavy Leather
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stranglethorn Vale", "Stormwind"],
        source_location_alliance_ru: ["Тернистая долина", "Штормград"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 328; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Green Iron Bracers",
        name_ru: "Зеленые железные наручи",
        id: 3835,
        spell_id: 3501,
        required_skill: 140,
        orange_end: 165,
        yellow_end: 177,
        green_end: 190,
        gray_at: 190,
        materials: {
            "3575": 6, // 6 × Железный слиток / Iron Bar
            "2605": 1, // 1 × Зеленая краска / Green Dye
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Ironforge", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Альтеракские горы", "Стальгорн", "Тернистая долина"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 329; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Green Iron Helm",
        name_ru: "Зеленый железный шлем",
        id: 3836,
        spell_id: 3502,
        required_skill: 145,
        orange_end: 170,
        yellow_end: 182,
        green_end: 195,
        gray_at: 195,
        materials: {
            "3575": 12, // 12 × Железный слиток / Iron Bar
            "3864": 1, // 1 × Цитрин / Citrine
            "2605": 1, // 1 × Зеленая краска / Green Dye
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Ironforge", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Альтеракские горы", "Стальгорн", "Тернистая долина"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 330; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Justicar's Belt",
        name_ru: "Пояс вершителя правосудия",
        id: 250560,
        spell_id: 1252309,
        required_skill: 150,
        orange_end: 155,
        yellow_end: 155,
        green_end: 155,
        gray_at: 155,
        materials: {
            "3575": 6, // 6 × Железный слиток / Iron Bar
            "3486": 2, // 2 × Тяжелый шлифовальный камень / Heavy Grinding Stone
            "7079": 2, // 2 × Магическая сфера воды / Globe of Water
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тирисфальские леса"],
    },
    // Строка Excel 331; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Officer's Belt",
        name_ru: "Пояс офицера",
        id: 250556,
        spell_id: 1252305,
        required_skill: 150,
        orange_end: 155,
        yellow_end: 155,
        green_end: 155,
        gray_at: 155,
        materials: {
            "3575": 6, // 6 × Железный слиток / Iron Bar
            "3486": 2, // 2 × Тяжелый шлифовальный камень / Heavy Grinding Stone
            "1529": 2, // 2 × Нефрит / Jade
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тирисфальские леса"],
    },
    // Строка Excel 332; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Prefect's Belt",
        name_ru: "Пояс префекта",
        id: 250559,
        spell_id: 1252308,
        required_skill: 150,
        orange_end: 155,
        yellow_end: 155,
        green_end: 155,
        gray_at: 155,
        materials: {
            "3575": 6, // 6 × Железный слиток / Iron Bar
            "3486": 2, // 2 × Тяжелый шлифовальный камень / Heavy Grinding Stone
            "13926": 2, // 2 × Золотая жемчужина / Golden Pearl
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тирисфальские леса"],
    },
    // Строка Excel 333; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Warder's Belt",
        name_ru: "Пояс хранителя",
        id: 250558,
        spell_id: 1252307,
        required_skill: 150,
        orange_end: 155,
        yellow_end: 155,
        green_end: 155,
        gray_at: 155,
        materials: {
            "3575": 6, // 6 × Железный слиток / Iron Bar
            "3486": 2, // 2 × Тяжелый шлифовальный камень / Heavy Grinding Stone
            "7971": 2, // 2 × Черная жемчужина / Black Pearl
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тирисфальские леса"],
    },
    // Строка Excel 334; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Sentinel's Belt",
        name_ru: "Пояс часового",
        id: 250557,
        spell_id: 1252306,
        required_skill: 150,
        orange_end: 155,
        yellow_end: 155,
        green_end: 155,
        gray_at: 155,
        materials: {
            "3575": 6, // 6 × Железный слиток / Iron Bar
            "3486": 2, // 2 × Тяжелый шлифовальный камень / Heavy Grinding Stone
            "8831": 2, // 2 × Лиловый лотос / Purple Lotus
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Zephras Isle", "Ironforge", "Duskwood", "Tirisfal Glades", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Тирисфальские леса", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тирисфальские леса"],
    },
    // Строка Excel 335; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Glinting Steel Dagger",
        name_ru: "Блистающий стальной кинжал",
        id: 12259,
        spell_id: 15972,
        required_skill: 155,
        orange_end: 180,
        yellow_end: 192,
        green_end: 205,
        gray_at: 205,
        materials: {
            "3859": 10, // 10 × Стальной слиток / Steel Bar
            "3466": 2, // 2 × Сильный плавень / Strong Flux
            "1206": 1, // 1 × Моховой агат / Moss Agate
            "7067": 1, // 1 × Первородная земля / Elemental Earth
            "4234": 1, // 1 × Толстая кожа / Heavy Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Ironforge", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Альтеракские горы", "Стальгорн", "Тернистая долина"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 336; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Green Iron Hauberk",
        name_ru: "Зеленый железный хауберк",
        id: 3844,
        spell_id: 3508,
        required_skill: 155,
        orange_end: 180,
        yellow_end: 192,
        green_end: 205,
        gray_at: 205,
        materials: {
            "3575": 20, // 20 × Железный слиток / Iron Bar
            "3486": 4, // 4 × Тяжелый шлифовальный камень / Heavy Grinding Stone
            "1529": 2, // 2 × Нефрит / Jade
            "1206": 2, // 2 × Моховой агат / Moss Agate
            "4255": 1, // 1 × Зеленый кожаный доспех / Green Leather Armor
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Ironforge", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Альтеракские горы", "Стальгорн", "Тернистая долина"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 337; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Moonsteel Broadsword",
        name_ru: "Палаш лунной стали",
        id: 3853,
        spell_id: 3496,
        required_skill: 155,
        orange_end: 180,
        yellow_end: 192,
        green_end: 205,
        gray_at: 205,
        materials: {
            "3859": 8, // 8 × Стальной слиток / Steel Bar
            "3466": 2, // 2 × Сильный плавень / Strong Flux
            "3486": 2, // 2 × Тяжелый шлифовальный камень / Heavy Grinding Stone
            "1705": 3, // 3 × Малый лунный камень / Lesser Moonstone
            "4234": 3, // 3 × Толстая кожа / Heavy Leather
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stranglethorn Vale"],
        source_location_alliance_ru: ["Тернистая долина"],
        source_location_horde_eng: ["Stranglethorn Vale"],
        source_location_horde_ru: ["Тернистая долина"],
    },
    // Строка Excel 338; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Golden Scale Bracers",
        name_ru: "Золотые чешуйчатые наручи",
        id: 6040,
        spell_id: 7223,
        required_skill: 160,
        orange_end: 185,
        yellow_end: 197,
        green_end: 210,
        gray_at: 210,
        materials: {
            "3859": 5, // 5 × Стальной слиток / Steel Bar
            "3486": 2, // 2 × Тяжелый шлифовальный камень / Heavy Grinding Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Ironforge", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Альтеракские горы", "Стальгорн", "Тернистая долина"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 339; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "blacksmithing",
        name_eng: "Massive Iron Axe",
        name_ru: "Массивный железный топор",
        id: 3855,
        spell_id: 3498,
        required_skill: 160,
        orange_end: 185,
        yellow_end: 197,
        green_end: 210,
        gray_at: 210,
        materials: {
            "3575": 14, // 14 × Железный слиток / Iron Bar
            "3466": 2, // 2 × Сильный плавень / Strong Flux
            "3486": 2, // 2 × Тяжелый шлифовальный камень / Heavy Grinding Stone
            "3577": 4, // 4 × Золотой слиток / Gold Bar
            "4234": 2, // 2 × Толстая кожа / Heavy Leather
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stranglethorn Vale"],
        source_location_alliance_ru: ["Тернистая долина"],
        source_location_horde_eng: ["Stranglethorn Vale"],
        source_location_horde_ru: ["Тернистая долина"],
    },
    // Строка Excel 340; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Golden Scale Coif",
        name_ru: "Золотой чешуйчатый капюшон",
        id: 3837,
        spell_id: 3503,
        required_skill: 165,
        orange_end: 190,
        yellow_end: 202,
        green_end: 215,
        gray_at: 215,
        materials: {
            "3859": 8, // 8 × Стальной слиток / Steel Bar
            "3577": 2, // 2 × Золотой слиток / Gold Bar
            "3486": 2, // 2 × Тяжелый шлифовальный камень / Heavy Grinding Stone
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Tanaris"],
        source_location_alliance_ru: ["Танарис"],
        source_location_horde_eng: ["Tanaris"],
        source_location_horde_ru: ["Танарис"],
    },
    // Строка Excel 341; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Truesilver Rod",
        name_ru: "Жезл из истинного серебра",
        id: 11144,
        spell_id: 14380,
        required_skill: 175,
        orange_end: 180,
        yellow_end: 182,
        green_end: 185,
        gray_at: 185,
        materials: {
            "6037": 1, // 1 × Слиток истинного серебра / Truesilver Bar
            "3486": 1, // 1 × Тяжелый шлифовальный камень / Heavy Grinding Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Ironforge", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Альтеракские горы", "Стальгорн", "Тернистая долина"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 342; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Truesilver Skeleton Key",
        name_ru: "Отмычка из истинного серебра",
        id: 15871,
        spell_id: 19668,
        required_skill: 175,
        orange_end: 175,
        yellow_end: 185,
        green_end: 195,
        gray_at: 195,
        materials: {
            "6037": 1, // 1 × Слиток истинного серебра / Truesilver Bar
            "7966": 1, // 1 × Твердый шлифовальный камень / Solid Grinding Stone
        },
        output_quantity: 2,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Ironforge", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Альтеракские горы", "Стальгорн", "Тернистая долина"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 343; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Steel Breastplate",
        name_ru: "Стальная кираса",
        id: 7963,
        spell_id: 9916,
        required_skill: 175,
        orange_end: 200,
        yellow_end: 212,
        green_end: 225,
        gray_at: 225,
        materials: {
            "3859": 16, // 16 × Стальной слиток / Steel Bar
            "3486": 3, // 3 × Тяжелый шлифовальный камень / Heavy Grinding Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Ironforge", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Альтеракские горы", "Стальгорн", "Тернистая долина"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 344; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Solid Weightstone",
        name_ru: "Твердое грузило",
        id: 7965,
        spell_id: 9921,
        required_skill: 175,
        orange_end: 175,
        yellow_end: 180,
        green_end: 185,
        gray_at: 185,
        materials: {
            "7912": 1, // 1 × Твердый камень / Solid Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Ironforge", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Альтеракские горы", "Стальгорн", "Тернистая долина"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 345; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Solid Sharpening Stone",
        name_ru: "Твердое точило",
        id: 7964,
        spell_id: 9918,
        required_skill: 175,
        orange_end: 175,
        yellow_end: 180,
        green_end: 185,
        gray_at: 185,
        materials: {
            "7912": 1, // 1 × Твердый камень / Solid Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Ironforge", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Альтеракские горы", "Стальгорн", "Тернистая долина"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 346; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Solid Grinding Stone",
        name_ru: "Твердый шлифовальный камень",
        id: 7966,
        spell_id: 9920,
        required_skill: 175,
        orange_end: 175,
        yellow_end: 180,
        green_end: 185,
        gray_at: 185,
        materials: {
            "7912": 4, // 4 × Твердый камень / Solid Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Ironforge", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Альтеракские горы", "Стальгорн", "Тернистая долина"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 347; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Heavy Mithril Gauntlet",
        name_ru: "Тяжелые мифриловые латные рукавицы",
        id: 7919,
        spell_id: 9928,
        required_skill: 180,
        orange_end: 200,
        yellow_end: 210,
        green_end: 220,
        gray_at: 220,
        materials: {
            "3860": 6, // 6 × Мифриловый слиток / Mithril Bar
            "4338": 4, // 4 × Магическая ткань / Mageweave Cloth
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Ironforge", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Альтеракские горы", "Стальгорн", "Тернистая долина"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 348; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Heavy Mithril Shoulder",
        name_ru: "Тяжелый мифриловый наплечник",
        id: 7918,
        spell_id: 9926,
        required_skill: 180,
        orange_end: 200,
        yellow_end: 210,
        green_end: 220,
        gray_at: 220,
        materials: {
            "3860": 8, // 8 × Мифриловый слиток / Mithril Bar
            "4234": 6, // 6 × Толстая кожа / Heavy Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Ironforge", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Альтеракские горы", "Стальгорн", "Тернистая долина"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 349; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Mithril Plate Pants",
        name_ru: "Мифриловые латные штаны",
        id: 7920,
        spell_id: 9931,
        required_skill: 185,
        orange_end: 205,
        yellow_end: 215,
        green_end: 225,
        gray_at: 225,
        materials: {
            "3860": 12, // 12 × Мифриловый слиток / Mithril Bar
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Ironforge", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Альтеракские горы", "Стальгорн", "Тернистая долина"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 350; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Heavy Mithril Axe",
        name_ru: "Тяжелый мифриловый топор",
        id: 7941,
        spell_id: 9993,
        required_skill: 185,
        orange_end: 210,
        yellow_end: 222,
        green_end: 235,
        gray_at: 235,
        materials: {
            "3860": 12, // 12 × Мифриловый слиток / Mithril Bar
            "3864": 2, // 2 × Цитрин / Citrine
            "7966": 1, // 1 × Твердый шлифовальный камень / Solid Grinding Stone
            "4234": 4, // 4 × Толстая кожа / Heavy Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Ironforge", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Альтеракские горы", "Стальгорн", "Тернистая долина"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 351; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "blacksmithing",
        name_eng: "Mithril Plate Bracers",
        name_ru: "Мифриловые латные наручи",
        id: 7924,
        spell_id: 9937,
        required_skill: 190,
        orange_end: 210,
        yellow_end: 220,
        green_end: 230,
        gray_at: 230,
        materials: {
            "3860": 8, // 8 × Мифриловый слиток / Mithril Bar
            "3864": 2, // 2 × Цитрин / Citrine
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["The Hinterlands"],
        source_location_alliance_ru: ["Внутренние земли"],
        source_location_horde_eng: ["Swamp of Sorrows"],
        source_location_horde_ru: ["Болото Печали"],
    },
    // Строка Excel 352; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "blacksmithing",
        name_eng: "Mithril Warhammer",
        name_ru: "Мифриловый боевой молот",
        id: 250608,
        spell_id: 1252357,
        required_skill: 190,
        orange_end: 210,
        yellow_end: 220,
        green_end: 230,
        gray_at: 230,
        materials: {
            "3860": 12, // 12 × Мифриловый слиток / Mithril Bar
            "3864": 2, // 2 × Цитрин / Citrine
            "7966": 1, // 1 × Твердый шлифовальный камень / Solid Grinding Stone
            "4234": 4, // 4 × Толстая кожа / Heavy Leather
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Riverglades"],
        source_location_alliance_ru: ["Лесоречье"],
        source_location_horde_eng: ["Riverglades"],
        source_location_horde_ru: ["Лесоречье"],
    },
    // Строка Excel 353; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Steel Plate Helm",
        name_ru: "Стальной латный шлем",
        id: 7922,
        spell_id: 9935,
        required_skill: 190,
        orange_end: 210,
        yellow_end: 220,
        green_end: 230,
        gray_at: 230,
        materials: {
            "3859": 14, // 14 × Стальной слиток / Steel Bar
            "7966": 1, // 1 × Твердый шлифовальный камень / Solid Grinding Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Ironforge", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Альтеракские горы", "Стальгорн", "Тернистая долина"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 354; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Big Black Mace",
        name_ru: "Большая черная палица",
        id: 7945,
        spell_id: 10001,
        required_skill: 205,
        orange_end: 230,
        yellow_end: 242,
        green_end: 255,
        gray_at: 255,
        materials: {
            "3860": 16, // 16 × Мифриловый слиток / Mithril Bar
            "7971": 1, // 1 × Черная жемчужина / Black Pearl
            "1210": 4, // 4 × Камень теней / Shadowgem
            "7966": 1, // 1 × Твердый шлифовальный камень / Solid Grinding Stone
            "4304": 2, // 2 × Плотная кожа / Thick Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Stranglethorn Vale"],
        source_location_alliance_ru: ["Тернистая долина"],
        source_location_horde_eng: ["Stranglethorn Vale"],
        source_location_horde_ru: ["Тернистая долина"],
    },
    // Строка Excel 355; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Mithril Coif",
        name_ru: "Мифриловый капюшон",
        id: 7931,
        spell_id: 9961,
        required_skill: 205,
        orange_end: 225,
        yellow_end: 235,
        green_end: 245,
        gray_at: 245,
        materials: {
            "3860": 10, // 10 × Мифриловый слиток / Mithril Bar
            "4338": 6, // 6 × Магическая ткань / Mageweave Cloth
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stranglethorn Vale", "Stormwind"],
        source_location_alliance_ru: ["Стальгорн", "Тернистая долина", "Штормград"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 356; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Heavy Mithril Breastplate",
        name_ru: "Тяжелая мифриловая кираса",
        id: 7930,
        spell_id: 9959,
        required_skill: 205,
        orange_end: 225,
        yellow_end: 235,
        green_end: 245,
        gray_at: 245,
        materials: {
            "3860": 16, // 16 × Мифриловый слиток / Mithril Bar
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stranglethorn Vale", "Stormwind"],
        source_location_alliance_ru: ["Стальгорн", "Тернистая долина", "Штормград"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 357; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Heavy Mithril Boots",
        name_ru: "Тяжелые мифриловые сапоги",
        id: 7933,
        spell_id: 9968,
        required_skill: 210,
        orange_end: 230,
        yellow_end: 240,
        green_end: 250,
        gray_at: 250,
        materials: {
            "3860": 14, // 14 × Мифриловый слиток / Mithril Bar
            "4304": 4, // 4 × Плотная кожа / Thick Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stranglethorn Vale", "Stormwind"],
        source_location_alliance_ru: ["Стальгорн", "Тернистая долина", "Штормград"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 358; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Dense Weightstone",
        name_ru: "Массивное грузило",
        id: 12643,
        spell_id: 16640,
        required_skill: 225,
        orange_end: 230,
        yellow_end: 232,
        green_end: 235,
        gray_at: 235,
        materials: {
            "12365": 1, // 1 × Массивный камень / Dense Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stranglethorn Vale", "Stormwind"],
        source_location_alliance_ru: ["Стальгорн", "Тернистая долина", "Штормград"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 359; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Dense Sharpening Stone",
        name_ru: "Массивное точило",
        id: 12404,
        spell_id: 16641,
        required_skill: 225,
        orange_end: 230,
        yellow_end: 232,
        green_end: 235,
        gray_at: 235,
        materials: {
            "12365": 1, // 1 × Массивный камень / Dense Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stranglethorn Vale", "Stormwind"],
        source_location_alliance_ru: ["Стальгорн", "Тернистая долина", "Штормград"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 360; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Dense Grinding Stone",
        name_ru: "Массивный шлифовальный камень",
        id: 12644,
        spell_id: 16639,
        required_skill: 225,
        orange_end: 230,
        yellow_end: 232,
        green_end: 235,
        gray_at: 235,
        materials: {
            "12365": 4, // 4 × Массивный камень / Dense Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stranglethorn Vale", "Stormwind"],
        source_location_alliance_ru: ["Стальгорн", "Тернистая долина", "Штормград"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 361; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Arcanite Skeleton Key",
        name_ru: "Арканитовая отмычка",
        id: 15872,
        spell_id: 19669,
        required_skill: 250,
        orange_end: 250,
        yellow_end: 255,
        green_end: 260,
        gray_at: 260,
        materials: {
            "12360": 1, // 1 × Арканитовый слиток / Arcanite Bar
            "12644": 1, // 1 × Массивный шлифовальный камень / Dense Grinding Stone
        },
        output_quantity: 2,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stranglethorn Vale", "Stormwind"],
        source_location_alliance_ru: ["Стальгорн", "Тернистая долина", "Штормград"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 362; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Arcanite Rod",
        name_ru: "Арканитовый жезл",
        id: 16206,
        spell_id: 20201,
        required_skill: 250,
        orange_end: 250,
        yellow_end: 255,
        green_end: 260,
        gray_at: 260,
        materials: {
            "12360": 3, // 3 × Арканитовый слиток / Arcanite Bar
            "12644": 1, // 1 × Массивный шлифовальный камень / Dense Grinding Stone
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stranglethorn Vale", "Stormwind"],
        source_location_alliance_ru: ["Стальгорн", "Тернистая долина", "Штормград"],
        source_location_horde_eng: ["Orgrimmar", "Stranglethorn Vale"],
        source_location_horde_ru: ["Оргриммар", "Тернистая долина"],
    },
    // Строка Excel 363; реагенты: RecipeData.lua.
    {
        profession: "blacksmithing",
        name_eng: "Bold Dirk",
        name_ru: "Броский кортик",
        id: 250616,
        spell_id: 1252365,
        required_skill: 270,
        orange_end: 290,
        yellow_end: 300,
        green_end: 310,
        gray_at: 310,
        materials: {
            "12359": 30, // 30 × Ториевый слиток / Thorium Bar
            "7082": 4, // 4 × Субстанция Воздуха / Essence of Air
            "249726": 10, // 10 × Слиток азеротия / Azerothium Bar
            "8170": 4, // 4 × Грубая кожа / Rugged Leather
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Mount Hyjal"],
        source_location_alliance_ru: ["Гора Хиджал"],
        source_location_horde_eng: ["Mount Hyjal"],
        source_location_horde_ru: ["Гора Хиджал"],
    },
    // cooking
    // Строка Excel 364; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Brilliant Smallfish",
        name_ru: "Блестящая рыбка",
        id: 6290,
        spell_id: 7751,
        required_skill: 1,
        orange_end: 45,
        yellow_end: 65,
        green_end: 85,
        gray_at: 85,
        materials: {
            "6291": 1, // 1 × Сырая блестящая рыбка / Raw Brilliant Smallfish
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Dun Morogh", "Loch Modan", "Zephras Isle", "Teldrassil", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Дун Морог", "Лок Модан", "Остров Зефрис", "Тельдрассил", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Mulgore", "Zephras Isle", "Undercity", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Мулгор", "Остров Зефрис", "Подгород", "Тирисфальские леса"],
    },
    // Строка Excel 365; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Charred Wolf Meat",
        name_ru: "Волчатина на углях",
        id: 2679,
        spell_id: 2538,
        required_skill: 1,
        orange_end: 45,
        yellow_end: 65,
        green_end: 85,
        gray_at: 85,
        materials: {
            "2672": 1, // 1 × Жилистая волчатина / Stringy Wolf Meat
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Darnassus", "Dun Morogh", "Redridge Mountains", "Zephras Isle", "Ironforge", "Teldrassil", "Tirisfal Glades", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Дарнасс", "Дун Морог", "Красногорье", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Тирисфальские леса", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Mulgore", "Arathi Highlands", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Мулгор", "Нагорье Арати", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 366; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Roasted Boar Meat",
        name_ru: "Жареная кабанина",
        id: 2681,
        spell_id: 2540,
        required_skill: 1,
        orange_end: 45,
        yellow_end: 65,
        green_end: 85,
        gray_at: 85,
        materials: {
            "769": 1, // 1 × Кусок кабанины / Chunk of Boar Meat
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Darnassus", "Dun Morogh", "Redridge Mountains", "Zephras Isle", "Ironforge", "Teldrassil", "Tirisfal Glades", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Дарнасс", "Дун Морог", "Красногорье", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Тирисфальские леса", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Mulgore", "Arathi Highlands", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Мулгор", "Нагорье Арати", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 367; реагенты: CampData.lua.
    {
        profession: "cooking",
        name_eng: "Basic Campfire",
        name_ru: "Набор для разведения костра",
        id: 279981,
        spell_id: 1229737,
        required_skill: 1,
        orange_end: 1,
        yellow_end: 3,
        green_end: 5,
        gray_at: 5,
        materials: {
            "4470": 1, // 1 × Простая древесина / Simple Wood
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Mount Hyjal", "Darnassus", "Dun Morogh", "Redridge Mountains", "Zephras Isle", "Ironforge", "Teldrassil", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Гора Хиджал", "Дарнасс", "Дун Морог", "Красногорье", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Mount Hyjal", "Thunder Bluff", "Durotar", "Riverglades", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Гора Хиджал", "Громовой Утёс", "Дуротар", "Лесоречье", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 368; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Slitherskin Mackerel",
        name_ru: "Скользкая скумбрия",
        id: 787,
        spell_id: 7752,
        required_skill: 1,
        orange_end: 45,
        yellow_end: 65,
        green_end: 85,
        gray_at: 85,
        materials: {
            "6303": 1, // 1 × Сырая скользкая скумбрия / Raw Slitherskin Mackerel
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Westfall", "Zephras Isle", "Ironforge", "Teldrassil"],
        source_location_alliance_ru: ["Западный Край", "Остров Зефрис", "Стальгорн", "Тельдрассил"],
        source_location_horde_eng: ["Durotar", "Zephras Isle", "Tirisfal Glades"],
        source_location_horde_ru: ["Дуротар", "Остров Зефрис", "Тирисфальские леса"],
    },
    // Строка Excel 369; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Crispy Bat Wing",
        name_ru: "Хрустящее крылышко летучей мыши",
        id: 12224,
        spell_id: 15935,
        required_skill: 1,
        orange_end: 45,
        yellow_end: 65,
        green_end: 85,
        gray_at: 85,
        materials: {
            "12223": 1, // 1 × Мясистое крыло летучей мыши / Meaty Bat Wing
            "2678": 1, // 1 × Пряные травы / Mild Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: [],
        source_location_alliance_ru: [],
        source_location_horde_eng: ["Tirisfal Glades"],
        source_location_horde_ru: ["Тирисфальские леса"],
    },
    // Строка Excel 370; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Herb Baked Egg",
        name_ru: "Яйцо с травами",
        id: 6888,
        spell_id: 8604,
        required_skill: 1,
        orange_end: 45,
        yellow_end: 65,
        green_end: 85,
        gray_at: 85,
        materials: {
            "6889": 1, // 1 × Небольшое яйцо / Small Egg
            "2678": 1, // 1 × Пряные травы / Mild Spices
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Darnassus", "Dun Morogh", "Redridge Mountains", "Zephras Isle", "Ironforge", "Teldrassil", "Tirisfal Glades", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Дарнасс", "Дун Морог", "Красногорье", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Тирисфальские леса", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Mulgore", "Arathi Highlands", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Мулгор", "Нагорье Арати", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 371; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Spiced Wolf Meat",
        name_ru: "Волчатина с пряностями",
        id: 2680,
        spell_id: 2539,
        required_skill: 10,
        orange_end: 50,
        yellow_end: 70,
        green_end: 90,
        gray_at: 90,
        materials: {
            "2672": 1, // 1 × Жилистая волчатина / Stringy Wolf Meat
            "2678": 1, // 1 × Пряные травы / Mild Spices
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Mount Hyjal", "Darnassus", "Dun Morogh", "Redridge Mountains", "Zephras Isle", "Ironforge", "Teldrassil", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Гора Хиджал", "Дарнасс", "Дун Морог", "Красногорье", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Mount Hyjal", "Thunder Bluff", "Durotar", "Riverglades", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Гора Хиджал", "Громовой Утёс", "Дуротар", "Лесоречье", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 372; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Scorpid Surprise",
        name_ru: "Десерт из скорпида",
        id: 5473,
        spell_id: 6413,
        required_skill: 20,
        orange_end: 60,
        yellow_end: 80,
        green_end: 100,
        gray_at: 100,
        materials: {
            "5466": 1, // 1 × Жало скорпида / Scorpid Stinger
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Riverglades"],
        source_location_alliance_ru: ["Лесоречье"],
        source_location_horde_eng: ["Durotar", "Riverglades"],
        source_location_horde_ru: ["Дуротар", "Лесоречье"],
    },
    // Строка Excel 373; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Beer Basted Boar Ribs",
        name_ru: "Кабаньи ребрышки в пиве",
        id: 2888,
        spell_id: 2795,
        required_skill: 25,
        orange_end: 60,
        yellow_end: 80,
        green_end: 100,
        gray_at: 100,
        materials: {
            "2886": 1, // 1 × Ребро скального вепря / Crag Boar Rib
            "2894": 1, // 1 × Болтливое пиво / Rhapsody Malt
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stormwind"],
        source_location_alliance_ru: ["Штормград"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 374; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Roasted Kodo Meat",
        name_ru: "Жареное мясо кодо",
        id: 5474,
        spell_id: 6414,
        required_skill: 35,
        orange_end: 75,
        yellow_end: 95,
        green_end: 115,
        gray_at: 115,
        materials: {
            "5467": 1, // 1 × Мясо кодо / Kodo Meat
            "2678": 1, // 1 × Пряные травы / Mild Spices
        },
        output_quantity: 2,
        source: "Recipe",
        source_location_alliance_eng: [],
        source_location_alliance_ru: [],
        source_location_horde_eng: ["Mulgore"],
        source_location_horde_ru: ["Мулгор"],
    },
    // Строка Excel 375; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Smoked Bear Meat",
        name_ru: "Копченая медвежатина",
        id: 6890,
        spell_id: 8607,
        required_skill: 40,
        orange_end: 80,
        yellow_end: 100,
        green_end: 120,
        gray_at: 120,
        materials: {
            "3173": 1, // 1 × Медвежатина / Bear Meat
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Loch Modan"],
        source_location_alliance_ru: ["Лок Модан"],
        source_location_horde_eng: ["Silverpine Forest"],
        source_location_horde_ru: ["Серебряный бор"],
    },
    // Строка Excel 376; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Loch Frenzy Delight",
        name_ru: "Деликатес из бешенки",
        id: 6316,
        spell_id: 7754,
        required_skill: 50,
        orange_end: 90,
        yellow_end: 110,
        green_end: 130,
        gray_at: 130,
        materials: {
            "6317": 1, // 1 × Сырая озерная бешенка / Raw Loch Frenzy
            "2678": 1, // 1 × Пряные травы / Mild Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Loch Modan"],
        source_location_alliance_ru: ["Лок Модан"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 377; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Longjaw Mud Snapper",
        name_ru: "Илистый луциан",
        id: 4592,
        spell_id: 7753,
        required_skill: 50,
        orange_end: 90,
        yellow_end: 110,
        green_end: 130,
        gray_at: 130,
        materials: {
            "6289": 1, // 1 × Сырой илистый луциан / Raw Longjaw Mud Snapper
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Loch Modan", "Zephras Isle", "Ironforge", "Teldrassil", "Elwynn Forest"],
        source_location_alliance_ru: ["Лок Модан", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Mulgore", "Zephras Isle", "Undercity", "Silverpine Forest"],
        source_location_horde_ru: ["Громовой Утёс", "Мулгор", "Остров Зефрис", "Подгород", "Серебряный бор"],
    },
    // Строка Excel 378; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Boiled Clams",
        name_ru: "Отварные мидии",
        id: 5525,
        spell_id: 6499,
        required_skill: 50,
        orange_end: 90,
        yellow_end: 110,
        green_end: 130,
        gray_at: 130,
        materials: {
            "5503": 1, // 1 × Мясо моллюска / Clam Meat
            "159": 1, // 1 × Освежающая ключевая вода / Refreshing Spring Water
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Mount Hyjal", "Darnassus", "Dun Morogh", "Redridge Mountains", "Zephras Isle", "Ironforge", "Teldrassil", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Гора Хиджал", "Дарнасс", "Дун Морог", "Красногорье", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Mount Hyjal", "Thunder Bluff", "Durotar", "Riverglades", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Гора Хиджал", "Громовой Утёс", "Дуротар", "Лесоречье", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 379; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Goretusk Liver Pie",
        name_ru: "Пирожок из печени жутеклыка",
        id: 724,
        spell_id: 2542,
        required_skill: 50,
        orange_end: 90,
        yellow_end: 110,
        green_end: 130,
        gray_at: 130,
        materials: {
            "723": 1, // 1 × Печень жутеклыка / Goretusk Liver
            "2678": 1, // 1 × Пряные травы / Mild Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stormwind"],
        source_location_alliance_ru: ["Штормград"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 380; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Strider Stew",
        name_ru: "Похлебка из долгонога",
        id: 5477,
        spell_id: 6416,
        required_skill: 50,
        orange_end: 90,
        yellow_end: 110,
        green_end: 130,
        gray_at: 130,
        materials: {
            "5469": 1, // 1 × Мясо долгонога / Strider Meat
            "4536": 1, // 1 × Спелое красное яблоко / Shiny Red Apple
        },
        output_quantity: 2,
        source: "Recipe",
        source_location_alliance_eng: [],
        source_location_alliance_ru: [],
        source_location_horde_eng: ["The Barrens"],
        source_location_horde_ru: ["Степи"],
    },
    // Строка Excel 381; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Rainbow Fin Albacore",
        name_ru: "Радужный тунец",
        id: 5095,
        spell_id: 7827,
        required_skill: 50,
        orange_end: 90,
        yellow_end: 110,
        green_end: 130,
        gray_at: 130,
        materials: {
            "6361": 1, // 1 × Сырой радужный тунец / Raw Rainbow Fin Albacore
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Wetlands", "Westfall", "Riverglades", "The Barrens", "Teldrassil", "Darkshore", "Stormwind"],
        source_location_alliance_ru: ["Болотина", "Западный Край", "Лесоречье", "Степи", "Тельдрассил", "Тёмные берега", "Штормград"],
        source_location_horde_eng: ["Durotar", "Riverglades", "Orgrimmar", "Undercity", "Silverpine Forest", "The Barrens"],
        source_location_horde_ru: ["Дуротар", "Лесоречье", "Оргриммар", "Подгород", "Серебряный бор", "Степи"],
    },
    // Строка Excel 382; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Coyote Steak",
        name_ru: "Стейк из койота",
        id: 2684,
        spell_id: 2541,
        required_skill: 50,
        orange_end: 90,
        yellow_end: 110,
        green_end: 130,
        gray_at: 130,
        materials: {
            "2673": 1, // 1 × Мясо койота / Coyote Meat
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Mount Hyjal", "Darnassus", "Dun Morogh", "Redridge Mountains", "Zephras Isle", "Ironforge", "Teldrassil", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Гора Хиджал", "Дарнасс", "Дун Морог", "Красногорье", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Mount Hyjal", "Thunder Bluff", "Durotar", "Riverglades", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Гора Хиджал", "Громовой Утёс", "Дуротар", "Лесоречье", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 383; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Fillet of Frenzy",
        name_ru: "Филе бешенки",
        id: 5476,
        spell_id: 6415,
        required_skill: 50,
        orange_end: 90,
        yellow_end: 110,
        green_end: 130,
        gray_at: 130,
        materials: {
            "5468": 1, // 1 × Мягкое мясо бешенки / Soft Frenzy Flesh
            "2678": 1, // 1 × Пряные травы / Mild Spices
        },
        output_quantity: 2,
        source: "Recipe",
        source_location_alliance_eng: ["Darkshore"],
        source_location_alliance_ru: ["Тёмные берега"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 384; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Thistle Tea",
        name_ru: "Артишоковый чай",
        id: 7676,
        spell_id: 9513,
        required_skill: 60,
        orange_end: 100,
        yellow_end: 120,
        green_end: 140,
        gray_at: 140,
        materials: {
            "2452": 1, // 1 × Скорополох / Swiftthistle
            "159": 1, // 1 × Освежающая ключевая вода / Refreshing Spring Water
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Alterac Mountains"],
        source_location_alliance_ru: ["Альтеракские горы"],
        source_location_horde_eng: ["Alterac Mountains"],
        source_location_horde_ru: ["Альтеракские горы"],
    },
    // Строка Excel 385; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Blood Sausage",
        name_ru: "Кровяная колбаса",
        id: 3220,
        spell_id: 3371,
        required_skill: 60,
        orange_end: 100,
        yellow_end: 120,
        green_end: 140,
        gray_at: 140,
        materials: {
            "3173": 1, // 1 × Медвежатина / Bear Meat
            "3172": 1, // 1 × Кишки вепря / Boar Intestines
            "3174": 1, // 1 × Паучья лимфа / Spider Ichor
        },
        output_quantity: 2,
        source: "Recipe",
        source_location_alliance_eng: ["Stormwind"],
        source_location_alliance_ru: ["Штормград"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 386; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Crab Cake",
        name_ru: "Пирожок с мясом краба",
        id: 2683,
        spell_id: 2544,
        required_skill: 75,
        orange_end: 115,
        yellow_end: 135,
        green_end: 155,
        gray_at: 155,
        materials: {
            "2674": 1, // 1 × Крабовое мясо / Crawler Meat
            "2678": 1, // 1 × Пряные травы / Mild Spices
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Mount Hyjal", "Darnassus", "Dun Morogh", "Redridge Mountains", "Zephras Isle", "Ironforge", "Teldrassil", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Гора Хиджал", "Дарнасс", "Дун Морог", "Красногорье", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Mount Hyjal", "Thunder Bluff", "Durotar", "Riverglades", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Гора Хиджал", "Громовой Утёс", "Дуротар", "Лесоречье", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 387; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Westfall Stew",
        name_ru: "Похлебка Западного Края",
        id: 733,
        spell_id: 2543,
        required_skill: 75,
        orange_end: 115,
        yellow_end: 135,
        green_end: 155,
        gray_at: 155,
        materials: {
            "729": 1, // 1 × Жилистое мясо стервятника / Stringy Vulture Meat
            "730": 1, // 1 × Глаз мурлока / Murloc Eye
            "731": 1, // 1 × Рыло жутеклыка / Goretusk Snout
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stormwind"],
        source_location_alliance_ru: ["Штормград"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 388; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Smoked Sagefish",
        name_ru: "Копченый шалфокунь",
        id: 21072,
        spell_id: 25704,
        required_skill: 80,
        orange_end: 120,
        yellow_end: 140,
        green_end: 160,
        gray_at: 160,
        materials: {
            "21071": 1, // 1 × Сырой шалфокунь / Raw Sagefish
            "2678": 1, // 1 × Пряные травы / Mild Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Westfall", "Durotar", "Elwynn Forest", "Alterac Mountains", "The Hinterlands", "Eastern Plaguelands", "Darnassus", "Dun Morogh", "Redridge Mountains", "Riverglades", "Zephras Isle", "Hillsbrad Foothills", "Ironforge", "Teldrassil", "Stranglethorn Vale", "Stormwind"],
        source_location_alliance_ru: ["Западный Край", "Дуротар", "Элвиннский лес", "Альтеракские горы", "Внутренние земли", "Восточные Чумные земли", "Дарнасс", "Дун Морог", "Красногорье", "Лесоречье", "Остров Зефрис", "Предгорья Хилсбрада", "Стальгорн", "Тельдрассил", "Тернистая долина", "Штормград"],
        source_location_horde_eng: ["Westfall", "Durotar", "Elwynn Forest", "Alterac Mountains", "The Hinterlands", "Eastern Plaguelands", "Thunder Bluff", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Hillsbrad Foothills", "Desolace", "Silverpine Forest", "The Barrens", "Stranglethorn Vale"],
        source_location_horde_ru: ["Западный Край", "Дуротар", "Элвиннский лес", "Альтеракские горы", "Внутренние земли", "Восточные Чумные земли", "Громовой Утёс", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Предгорья Хилсбрада", "Пустоши", "Серебряный бор", "Степи", "Тернистая долина"],
    },
    // Строка Excel 389; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Crocolisk Steak",
        name_ru: "Стейк из кроколиска",
        id: 3662,
        spell_id: 3370,
        required_skill: 80,
        orange_end: 120,
        yellow_end: 140,
        green_end: 160,
        gray_at: 160,
        materials: {
            "2924": 1, // 1 × Мясо кроколиска / Crocolisk Meat
            "2678": 1, // 1 × Пряные травы / Mild Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stormwind"],
        source_location_alliance_ru: ["Штормград"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 390; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Dry Pork Ribs",
        name_ru: "Сушеные свиные ребрышки",
        id: 2687,
        spell_id: 2546,
        required_skill: 80,
        orange_end: 120,
        yellow_end: 140,
        green_end: 160,
        gray_at: 160,
        materials: {
            "2677": 1, // 1 × Ребра вепря / Boar Ribs
            "2678": 1, // 1 × Пряные травы / Mild Spices
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Mount Hyjal", "Darnassus", "Dun Morogh", "Redridge Mountains", "Zephras Isle", "Ironforge", "Teldrassil", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Гора Хиджал", "Дарнасс", "Дун Морог", "Красногорье", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Mount Hyjal", "Thunder Bluff", "Durotar", "Riverglades", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Гора Хиджал", "Громовой Утёс", "Дуротар", "Лесоречье", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 391; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Cooked Crab Claw",
        name_ru: "Вареная клешня краба",
        id: 2682,
        spell_id: 2545,
        required_skill: 85,
        orange_end: 125,
        yellow_end: 145,
        green_end: 165,
        gray_at: 165,
        materials: {
            "2675": 1, // 1 × Клешня краба / Crawler Claw
            "2678": 1, // 1 × Пряные травы / Mild Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stormwind"],
        source_location_alliance_ru: ["Штормград"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 392; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Clam Chowder",
        name_ru: "Похлебка из моллюсков",
        id: 5526,
        spell_id: 6501,
        required_skill: 90,
        orange_end: 130,
        yellow_end: 150,
        green_end: 170,
        gray_at: 170,
        materials: {
            "5503": 1, // 1 × Мясо моллюска / Clam Meat
            "1179": 1, // 1 × Ледяное молоко / Ice Cold Milk
            "2678": 1, // 1 × Пряные травы / Mild Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Westfall", "Darkshore"],
        source_location_alliance_ru: ["Западный Край", "Тёмные берега"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 393; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Murloc Fin Soup",
        name_ru: "Суп из плавников мурлока",
        id: 3663,
        spell_id: 3372,
        required_skill: 90,
        orange_end: 130,
        yellow_end: 150,
        green_end: 170,
        gray_at: 170,
        materials: {
            "1468": 2, // 2 × Плавник мурлока / Murloc Fin
            "2692": 1, // 1 × Острые специи / Hot Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stormwind"],
        source_location_alliance_ru: ["Штормград"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 394; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Redridge Goulash",
        name_ru: "Гуляш по-красногорски",
        id: 1082,
        spell_id: 2547,
        required_skill: 100,
        orange_end: 135,
        yellow_end: 155,
        green_end: 175,
        gray_at: 175,
        materials: {
            "1081": 1, // 1 × Хрустящее паучье мясо / Crisp Spider Meat
            "1080": 1, // 1 × Жесткое мясо кондора / Tough Condor Meat
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stormwind"],
        source_location_alliance_ru: ["Штормград"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 395; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Bristle Whisker Catfish",
        name_ru: "Зубатка ощетиненная",
        id: 4593,
        spell_id: 7755,
        required_skill: 100,
        orange_end: 140,
        yellow_end: 160,
        green_end: 180,
        gray_at: 180,
        materials: {
            "6308": 1, // 1 × Сырая зубатка ощетиненная / Raw Bristle Whisker Catfish
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Riverglades", "Hillsbrad Foothills", "The Barrens", "Stormwind"],
        source_location_alliance_ru: ["Лесоречье", "Предгорья Хилсбрада", "Степи", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Riverglades", "Undercity", "Hillsbrad Foothills", "The Barrens"],
        source_location_horde_ru: ["Громовой Утёс", "Лесоречье", "Подгород", "Предгорья Хилсбрада", "Степи"],
    },
    // Строка Excel 396; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Seasoned Wolf Kabob",
        name_ru: "Приправленная котлета из волчатины",
        id: 1017,
        spell_id: 2549,
        required_skill: 100,
        orange_end: 140,
        yellow_end: 160,
        green_end: 180,
        gray_at: 180,
        materials: {
            "1015": 2, // 2 × Постный волчий бок / Lean Wolf Flank
            "2678": 1, // 1 × Пряные травы / Mild Spices
        },
        output_quantity: 3,
        source: "Recipe",
        source_location_alliance_eng: ["Stormwind"],
        source_location_alliance_ru: ["Штормград"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 397; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Crispy Lizard Tail",
        name_ru: "Хрустящий хвост ящерицы",
        id: 5479,
        spell_id: 6418,
        required_skill: 100,
        orange_end: 140,
        yellow_end: 160,
        green_end: 180,
        gray_at: 180,
        materials: {
            "5470": 1, // 1 × Хвост рокочущей ящерицы / Thunder Lizard Tail
            "2692": 1, // 1 × Острые специи / Hot Spices
        },
        output_quantity: 2,
        source: "Recipe",
        source_location_alliance_eng: [],
        source_location_alliance_ru: [],
        source_location_horde_eng: ["The Barrens"],
        source_location_horde_ru: ["Степи"],
    },
    // Строка Excel 398; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Gooey Spider Cake",
        name_ru: "Пирожок из паучатины",
        id: 3666,
        spell_id: 3377,
        required_skill: 110,
        orange_end: 150,
        yellow_end: 170,
        green_end: 190,
        gray_at: 190,
        materials: {
            "2251": 2, // 2 × Липкая паучья лапка / Gooey Spider Leg
            "2692": 1, // 1 × Острые специи / Hot Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stormwind"],
        source_location_alliance_ru: ["Штормград"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 399; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Lean Venison",
        name_ru: "Постная оленина",
        id: 5480,
        spell_id: 6419,
        required_skill: 110,
        orange_end: 150,
        yellow_end: 170,
        green_end: 190,
        gray_at: 190,
        materials: {
            "5471": 1, // 1 × Оленина / Stag Meat
            "2678": 4, // 4 × Пряные травы / Mild Spices
        },
        output_quantity: 2,
        source: "Recipe",
        source_location_alliance_eng: ["Desolace", "Ashenvale"],
        source_location_alliance_ru: ["Пустоши", "Ясеневый лес"],
        source_location_horde_eng: ["Desolace"],
        source_location_horde_ru: ["Пустоши"],
    },
    // Строка Excel 400; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Succulent Pork Ribs",
        name_ru: "Сочные свиные ребрышки",
        id: 2685,
        spell_id: 2548,
        required_skill: 110,
        orange_end: 130,
        yellow_end: 150,
        green_end: 170,
        gray_at: 170,
        materials: {
            "2677": 2, // 2 × Ребра вепря / Boar Ribs
            "2692": 1, // 1 × Острые специи / Hot Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stormwind"],
        source_location_alliance_ru: ["Штормград"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 401; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Big Bear Steak",
        name_ru: "Стейк из мяса большого медведя",
        id: 3726,
        spell_id: 3397,
        required_skill: 110,
        orange_end: 150,
        yellow_end: 170,
        green_end: 190,
        gray_at: 190,
        materials: {
            "3730": 1, // 1 × Мясо большого медведя / Big Bear Meat
            "2692": 1, // 1 × Острые специи / Hot Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Desolace", "Ashenvale"],
        source_location_alliance_ru: ["Пустоши", "Ясеневый лес"],
        source_location_horde_eng: ["Desolace"],
        source_location_horde_ru: ["Пустоши"],
    },
    // Строка Excel 402; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Crocolisk Gumbo",
        name_ru: "Суп из кроколиска",
        id: 3664,
        spell_id: 3373,
        required_skill: 120,
        orange_end: 160,
        yellow_end: 180,
        green_end: 200,
        gray_at: 200,
        materials: {
            "3667": 1, // 1 × Нежное мясо кроколиска / Tender Crocolisk Meat
            "2692": 1, // 1 × Острые специи / Hot Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stormwind"],
        source_location_alliance_ru: ["Штормград"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 403; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Goblin Deviled Clams",
        name_ru: "Мидии по-гоблински",
        id: 5527,
        spell_id: 6500,
        required_skill: 125,
        orange_end: 165,
        yellow_end: 185,
        green_end: 205,
        gray_at: 205,
        materials: {
            "5504": 1, // 1 × Пикантное мясо моллюска / Tangy Clam Meat
            "2692": 1, // 1 × Острые специи / Hot Spices
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Mount Hyjal", "Darnassus", "Dun Morogh", "Redridge Mountains", "Zephras Isle", "Ironforge", "Teldrassil", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Гора Хиджал", "Дарнасс", "Дун Морог", "Красногорье", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Mount Hyjal", "Thunder Bluff", "Durotar", "Riverglades", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Гора Хиджал", "Громовой Утёс", "Дуротар", "Лесоречье", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 404; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Hot Lion Chops",
        name_ru: "Острая отбивная из мяса льва",
        id: 3727,
        spell_id: 3398,
        required_skill: 125,
        orange_end: 175,
        yellow_end: 195,
        green_end: 215,
        gray_at: 215,
        materials: {
            "3731": 1, // 1 × Мясо льва / Lion Meat
            "2692": 1, // 1 × Острые специи / Hot Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Desolace"],
        source_location_alliance_ru: ["Пустоши"],
        source_location_horde_eng: ["Desolace", "The Barrens"],
        source_location_horde_ru: ["Пустоши", "Степи"],
    },
    // Строка Excel 405; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Lean Wolf Steak",
        name_ru: "Постный стейк из волчатины",
        id: 12209,
        spell_id: 15853,
        required_skill: 125,
        orange_end: 165,
        yellow_end: 185,
        green_end: 205,
        gray_at: 205,
        materials: {
            "1015": 1, // 1 × Постный волчий бок / Lean Wolf Flank
            "2678": 1, // 1 × Пряные травы / Mild Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Desolace"],
        source_location_alliance_ru: ["Пустоши"],
        source_location_horde_eng: ["Desolace"],
        source_location_horde_ru: ["Пустоши"],
    },
    // Строка Excel 406; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Curiously Tasty Omelet",
        name_ru: "Невероятно вкусный омлет",
        id: 3665,
        spell_id: 3376,
        required_skill: 130,
        orange_end: 170,
        yellow_end: 190,
        green_end: 210,
        gray_at: 210,
        materials: {
            "3685": 1, // 1 × Яйцо ящера / Raptor Egg
            "2692": 1, // 1 × Острые специи / Hot Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stormwind"],
        source_location_alliance_ru: ["Штормград"],
        source_location_horde_eng: ["Arathi Highlands", "Stranglethorn Vale"],
        source_location_horde_ru: ["Нагорье Арати", "Тернистая долина"],
    },
    // Строка Excel 407; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Heavy Crocolisk Stew",
        name_ru: "Сытная похлебка из кроколиска",
        id: 20074,
        spell_id: 24418,
        required_skill: 150,
        orange_end: 160,
        yellow_end: 180,
        green_end: 200,
        gray_at: 200,
        materials: {
            "3667": 2, // 2 × Нежное мясо кроколиска / Tender Crocolisk Meat
            "3713": 1, // 1 × Ароматные специи / Soothing Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: [],
        source_location_alliance_ru: [],
        source_location_horde_eng: ["Dustwallow Marsh"],
        source_location_horde_ru: ["Пылевые топи"],
    },
    // Строка Excel 408; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Giant Clam Scorcho",
        name_ru: "Гигантский жареный моллюск",
        id: 6038,
        spell_id: 7213,
        required_skill: 175,
        orange_end: 215,
        yellow_end: 235,
        green_end: 255,
        gray_at: 255,
        materials: {
            "4655": 1, // 1 × Мясо гигантского моллюска / Giant Clam Meat
            "2692": 1, // 1 × Острые специи / Hot Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stranglethorn Vale"],
        source_location_alliance_ru: ["Тернистая долина"],
        source_location_horde_eng: ["Stranglethorn Vale"],
        source_location_horde_ru: ["Тернистая долина"],
    },
    // Строка Excel 409; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Sagefish Delight",
        name_ru: "Деликатес из шалфокуня",
        id: 21217,
        spell_id: 25954,
        required_skill: 175,
        orange_end: 215,
        yellow_end: 235,
        green_end: 255,
        gray_at: 255,
        materials: {
            "21153": 1, // 1 × Сырой большой шалфокунь / Raw Greater Sagefish
            "2692": 1, // 1 × Острые специи / Hot Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Westfall", "Durotar", "Elwynn Forest", "Alterac Mountains", "The Hinterlands", "Eastern Plaguelands", "Darnassus", "Dun Morogh", "Redridge Mountains", "Riverglades", "Zephras Isle", "Hillsbrad Foothills", "Ironforge", "Teldrassil", "Stranglethorn Vale", "Stormwind"],
        source_location_alliance_ru: ["Западный Край", "Дуротар", "Элвиннский лес", "Альтеракские горы", "Внутренние земли", "Восточные Чумные земли", "Дарнасс", "Дун Морог", "Красногорье", "Лесоречье", "Остров Зефрис", "Предгорья Хилсбрада", "Стальгорн", "Тельдрассил", "Тернистая долина", "Штормград"],
        source_location_horde_eng: ["Westfall", "Durotar", "Elwynn Forest", "Alterac Mountains", "The Hinterlands", "Eastern Plaguelands", "Thunder Bluff", "Riverglades", "Orgrimmar", "Zephras Isle", "Undercity", "Hillsbrad Foothills", "Desolace", "Silverpine Forest", "The Barrens", "Stranglethorn Vale"],
        source_location_horde_ru: ["Западный Край", "Дуротар", "Элвиннский лес", "Альтеракские горы", "Внутренние земли", "Восточные Чумные земли", "Громовой Утёс", "Лесоречье", "Оргриммар", "Остров Зефрис", "Подгород", "Предгорья Хилсбрада", "Пустоши", "Серебряный бор", "Степи", "Тернистая долина"],
    },
    // Строка Excel 410; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Carrion Surprise",
        name_ru: "Десерт из мертвечины",
        id: 12213,
        spell_id: 15863,
        required_skill: 175,
        orange_end: 215,
        yellow_end: 235,
        green_end: 255,
        gray_at: 255,
        materials: {
            "12037": 1, // 1 × Таинственное мясо / Mystery Meat
            "2692": 1, // 1 × Острые специи / Hot Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Desolace"],
        source_location_alliance_ru: ["Пустоши"],
        source_location_horde_eng: ["Swamp of Sorrows", "Desolace", "Dustwallow Marsh"],
        source_location_horde_ru: ["Болото Печали", "Пустоши", "Пылевые топи"],
    },
    // Строка Excel 411; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Barbecued Buzzard Wing",
        name_ru: "Жареное крыло канюка",
        id: 4457,
        spell_id: 4094,
        required_skill: 175,
        orange_end: 215,
        yellow_end: 235,
        green_end: 255,
        gray_at: 255,
        materials: {
            "3404": 1, // 1 × Крыло канюка / Buzzard Wing
            "2692": 1, // 1 × Острые специи / Hot Spices
        },
        output_quantity: 1,
        source: "Teacher",
        source_methods: ["Teacher", "Recipe"],
        source_location_alliance_eng: ["Arathi Highlands", "Desolace"],
        source_location_alliance_ru: ["Нагорье Арати", "Пустоши"],
        source_location_horde_eng: ["Arathi Highlands", "Desolace"],
        source_location_horde_ru: ["Нагорье Арати", "Пустоши"],
    },
    // Строка Excel 412; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Roast Raptor",
        name_ru: "Жареный ящер",
        id: 12210,
        spell_id: 15855,
        required_skill: 175,
        orange_end: 215,
        yellow_end: 235,
        green_end: 255,
        gray_at: 255,
        materials: {
            "12184": 1, // 1 × Плоть ящера / Raptor Flesh
            "2692": 1, // 1 × Острые специи / Hot Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Arathi Highlands", "Desolace", "Dustwallow Marsh", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Нагорье Арати", "Пустоши", "Пылевые топи", "Тернистая долина"],
        source_location_horde_eng: ["Arathi Highlands", "Desolace", "Dustwallow Marsh", "Stranglethorn Vale"],
        source_location_horde_ru: ["Нагорье Арати", "Пустоши", "Пылевые топи", "Тернистая долина"],
    },
    // Строка Excel 413; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Mystery Stew",
        name_ru: "Загадочная похлебка",
        id: 12214,
        spell_id: 15865,
        required_skill: 175,
        orange_end: 215,
        yellow_end: 235,
        green_end: 255,
        gray_at: 255,
        materials: {
            "12037": 1, // 1 × Таинственное мясо / Mystery Meat
            "2596": 1, // 1 × Мех дворфийского эля / Skin of Dwarven Stout
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Desolace", "Dustwallow Marsh"],
        source_location_alliance_ru: ["Пустоши", "Пылевые топи"],
        source_location_horde_eng: ["Desolace"],
        source_location_horde_ru: ["Пустоши"],
    },
    // Строка Excel 414; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Rockscale Cod",
        name_ru: "Каменношкурая треска",
        id: 4594,
        spell_id: 7828,
        required_skill: 175,
        orange_end: 190,
        yellow_end: 210,
        green_end: 230,
        gray_at: 230,
        materials: {
            "6362": 1, // 1 × Сырая каменношкурая треска / Raw Rockscale Cod
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Wetlands", "Hillsbrad Foothills", "Ironforge", "Stranglethorn Vale", "Darkshore"],
        source_location_alliance_ru: ["Болотина", "Предгорья Хилсбрада", "Стальгорн", "Тернистая долина", "Тёмные берега"],
        source_location_horde_eng: ["Orgrimmar", "Undercity", "Desolace", "Stranglethorn Vale", "Ashenvale"],
        source_location_horde_ru: ["Оргриммар", "Подгород", "Пустоши", "Тернистая долина", "Ясеневый лес"],
    },
    // Строка Excel 415; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Mithril Headed Trout",
        name_ru: "Мифрилоголовая форель",
        id: 8364,
        spell_id: 20916,
        required_skill: 175,
        orange_end: 215,
        yellow_end: 235,
        green_end: 255,
        gray_at: 255,
        materials: {
            "8365": 1, // 1 × Сырая мифрилоголовая форель / Raw Mithril Head Trout
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Wetlands", "Hillsbrad Foothills", "Ironforge", "Stranglethorn Vale", "Darkshore"],
        source_location_alliance_ru: ["Болотина", "Предгорья Хилсбрада", "Стальгорн", "Тернистая долина", "Тёмные берега"],
        source_location_horde_eng: ["Orgrimmar", "Undercity", "Desolace", "Stranglethorn Vale", "Ashenvale"],
        source_location_horde_ru: ["Оргриммар", "Подгород", "Пустоши", "Тернистая долина", "Ясеневый лес"],
    },
    // Строка Excel 416; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Hot Wolf Ribs",
        name_ru: "Острая волчья грудинка",
        id: 13851,
        spell_id: 15856,
        required_skill: 175,
        orange_end: 215,
        yellow_end: 235,
        green_end: 255,
        gray_at: 255,
        materials: {
            "12203": 1, // 1 × Красное волчье мясо / Red Wolf Meat
            "2692": 1, // 1 × Острые специи / Hot Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Desolace", "Feralas"],
        source_location_alliance_ru: ["Пустоши", "Фералас"],
        source_location_horde_eng: ["Desolace", "Feralas"],
        source_location_horde_ru: ["Пустоши", "Фералас"],
    },
    // Строка Excel 417; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Jungle Stew",
        name_ru: "Похлебка \"Джунгли\"",
        id: 12212,
        spell_id: 15861,
        required_skill: 175,
        orange_end: 215,
        yellow_end: 235,
        green_end: 255,
        gray_at: 255,
        materials: {
            "12202": 1, // 1 × Мясо тигра / Tiger Meat
            "159": 1, // 1 × Освежающая ключевая вода / Refreshing Spring Water
            "4536": 2, // 2 × Спелое красное яблоко / Shiny Red Apple
        },
        output_quantity: 2,
        source: "Recipe",
        source_location_alliance_eng: ["Desolace", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Пустоши", "Тернистая долина"],
        source_location_horde_eng: ["Desolace", "Stranglethorn Vale"],
        source_location_horde_ru: ["Пустоши", "Тернистая долина"],
    },
    // Строка Excel 418; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Plain Ol' Paletusk",
        name_ru: "Старый добрый бледноклык",
        id: 274976,
        spell_id: 1295834,
        required_skill: 185,
        orange_end: 200,
        yellow_end: 215,
        green_end: 230,
        gray_at: 230,
        materials: {
            "769": 2, // 2 × Кусок кабанины / Chunk of Boar Meat
            "2678": 1, // 1 × Пряные травы / Mild Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Riverglades"],
        source_location_alliance_ru: ["Лесоречье"],
        source_location_horde_eng: ["Riverglades"],
        source_location_horde_ru: ["Лесоречье"],
    },
    // Строка Excel 419; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Dragonbreath Chili",
        name_ru: "Мясо в соусе \"Дыхание дракона\"",
        id: 12217,
        spell_id: 15906,
        required_skill: 200,
        orange_end: 240,
        yellow_end: 260,
        green_end: 280,
        gray_at: 280,
        materials: {
            "12037": 1, // 1 × Таинственное мясо / Mystery Meat
            "4402": 1, // 1 × Малая пламенная железа / Small Flame Sac
            "2692": 1, // 1 × Острые специи / Hot Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Desolace"],
        source_location_alliance_ru: ["Пустоши"],
        source_location_horde_eng: ["Desolace"],
        source_location_horde_ru: ["Пустоши"],
    },
    // Строка Excel 420; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Spider Sausage",
        name_ru: "Паучья колбаска",
        id: 17222,
        spell_id: 21175,
        required_skill: 200,
        orange_end: 240,
        yellow_end: 260,
        green_end: 280,
        gray_at: 280,
        materials: {
            "12205": 2, // 2 × Белое мясо паука / White Spider Meat
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Mount Hyjal", "Darnassus", "Dun Morogh", "Redridge Mountains", "Zephras Isle", "Ironforge", "Teldrassil", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Гора Хиджал", "Дарнасс", "Дун Морог", "Красногорье", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Mount Hyjal", "Thunder Bluff", "Durotar", "Riverglades", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Гора Хиджал", "Громовой Утёс", "Дуротар", "Лесоречье", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 421; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Heavy Kodo Stew",
        name_ru: "Сытная похлебка из кодо",
        id: 12215,
        spell_id: 15910,
        required_skill: 200,
        orange_end: 240,
        yellow_end: 260,
        green_end: 280,
        gray_at: 280,
        materials: {
            "12204": 2, // 2 × Мясо большого кодо / Heavy Kodo Meat
            "3713": 1, // 1 × Ароматные специи / Soothing Spices
            "159": 1, // 1 × Освежающая ключевая вода / Refreshing Spring Water
        },
        output_quantity: 2,
        source: "Recipe",
        source_location_alliance_eng: ["Desolace"],
        source_location_alliance_ru: ["Пустоши"],
        source_location_horde_eng: ["Desolace"],
        source_location_horde_ru: ["Пустоши"],
    },
    // Строка Excel 422; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Savory Stag Sliders",
        name_ru: "Вкусные сэндвичи с олениной",
        id: 250065,
        spell_id: 1250142,
        required_skill: 225,
        orange_end: 230,
        yellow_end: 237,
        green_end: 245,
        gray_at: 245,
        materials: {
            "5471": 2, // 2 × Оленина / Stag Meat
            "2692": 3, // 3 × Острые специи / Hot Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Winterspring"],
        source_location_alliance_ru: ["Зимние Ключи"],
        source_location_horde_eng: ["Winterspring"],
        source_location_horde_ru: ["Зимние Ключи"],
    },
    // Строка Excel 423; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Cooked Glossy Mightfish",
        name_ru: "Мощь-рыба в кляре",
        id: 13927,
        spell_id: 18239,
        required_skill: 225,
        orange_end: 265,
        yellow_end: 285,
        green_end: 305,
        gray_at: 305,
        materials: {
            "13754": 1, // 1 × Сырая блестящая мощь-рыба / Raw Glossy Mightfish
            "3713": 1, // 1 × Ароматные специи / Soothing Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stranglethorn Vale"],
        source_location_alliance_ru: ["Тернистая долина"],
        source_location_horde_eng: ["Stranglethorn Vale"],
        source_location_horde_ru: ["Тернистая долина"],
    },
    // Строка Excel 424; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Spiced Chili Crab",
        name_ru: "Острое крабовое чили",
        id: 12216,
        spell_id: 15915,
        required_skill: 225,
        orange_end: 265,
        yellow_end: 285,
        green_end: 305,
        gray_at: 305,
        materials: {
            "12206": 1, // 1 × Нежное крабовое мясо / Tender Crab Meat
            "2692": 2, // 2 × Острые специи / Hot Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Westfall"],
        source_location_alliance_ru: ["Западный Край"],
        source_location_horde_eng: ["Swamp of Sorrows", "Stranglethorn Vale"],
        source_location_horde_ru: ["Болото Печали", "Тернистая долина"],
    },
    // Строка Excel 425; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Spotted Yellowtail",
        name_ru: "Пятнистый желтохвост",
        id: 6887,
        spell_id: 18238,
        required_skill: 225,
        orange_end: 265,
        yellow_end: 285,
        green_end: 305,
        gray_at: 305,
        materials: {
            "4603": 1, // 1 × Сырой пятнистый желтохвост / Raw Spotted Yellowtail
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Tanaris"],
        source_location_alliance_ru: ["Танарис"],
        source_location_horde_eng: ["Tanaris"],
        source_location_horde_ru: ["Танарис"],
    },
    // Строка Excel 426; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Tender Wolf Steak",
        name_ru: "Сочный стейк из волчатины",
        id: 18045,
        spell_id: 22480,
        required_skill: 225,
        orange_end: 265,
        yellow_end: 285,
        green_end: 305,
        gray_at: 305,
        materials: {
            "12208": 1, // 1 × Нежная волчатина / Tender Wolf Meat
            "3713": 1, // 1 × Ароматные специи / Soothing Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["The Hinterlands", "Riverglades", "Tanaris"],
        source_location_alliance_ru: ["Внутренние земли", "Лесоречье", "Танарис"],
        source_location_horde_eng: ["Riverglades", "Tanaris"],
        source_location_horde_ru: ["Лесоречье", "Танарис"],
    },
    // Строка Excel 427; реагенты: RecipeData.lua.
    {
        profession: "cooking",
        name_eng: "Filet of Redgill",
        name_ru: "Филе красноперки",
        id: 13930,
        spell_id: 18241,
        required_skill: 225,
        orange_end: 265,
        yellow_end: 285,
        green_end: 305,
        gray_at: 305,
        materials: {
            "13758": 1, // 1 × Сырая краснобородка / Raw Redgill
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stranglethorn Vale"],
        source_location_alliance_ru: ["Тернистая долина"],
        source_location_horde_eng: ["Stranglethorn Vale"],
        source_location_horde_ru: ["Тернистая долина"],
    },
    // Строка Excel 428; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Monster Omelet",
        name_ru: "Чудовищный омлет",
        id: 12218,
        spell_id: 15933,
        required_skill: 225,
        orange_end: 265,
        yellow_end: 285,
        green_end: 305,
        gray_at: 305,
        materials: {
            "12207": 1, // 1 × Гигантское яйцо / Giant Egg
            "3713": 2, // 2 × Ароматные специи / Soothing Spices
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Winterspring", "Felwood"],
        source_location_alliance_ru: ["Зимние Ключи", "Осквернённый лес"],
        source_location_horde_eng: ["Winterspring", "Felwood"],
        source_location_horde_ru: ["Зимние Ключи", "Осквернённый лес"],
    },
    // Строка Excel 429; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "cooking",
        name_eng: "Undermine Clam Chowder",
        name_ru: "Шахтерская похлебка из моллюсков",
        id: 16766,
        spell_id: 20626,
        required_skill: 225,
        orange_end: 265,
        yellow_end: 285,
        green_end: 305,
        gray_at: 305,
        materials: {
            "7974": 2, // 2 × Острое мясо моллюска / Zesty Clam Meat
            "2692": 1, // 1 × Острые специи / Hot Spices
            "1179": 1, // 1 × Ледяное молоко / Ice Cold Milk
        },
        output_quantity: 2,
        source: "Recipe",
        source_location_alliance_eng: ["Riverglades", "Tanaris"],
        source_location_alliance_ru: ["Лесоречье", "Танарис"],
        source_location_horde_eng: ["Riverglades", "Tanaris"],
        source_location_horde_ru: ["Лесоречье", "Танарис"],
    },
    // enchanting
    // Строка Excel 430; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Runed Copper Rod",
        name_ru: "Рунический медный жезл",
        id: 6218,
        spell_id: 7421,
        required_skill: 1,
        orange_end: 5,
        yellow_end: 7,
        green_end: 10,
        gray_at: 10,
        materials: {
            "6217": 1, // 1 × Медный жезл / Copper Rod
            "247786": 1, // 1 × Частица магии / Mote of Magic
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Darnassus", "Durotar", "Zephras Isle", "Ironforge", "Teldrassil", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Дарнасс", "Дуротар", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Stonetalon Mountains", "Orgrimmar", "Zephras Isle", "Undercity", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Когтистые горы", "Оргриммар", "Остров Зефрис", "Подгород", "Тирисфальские леса"],
    },
    // Строка Excel 431; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Novice's Practice Wand",
        name_ru: "Тренировочный жезл новобранца",
        id: 247789,
        spell_id: 1245321,
        required_skill: 1,
        orange_end: 10,
        yellow_end: 12,
        green_end: 15,
        gray_at: 15,
        materials: {
            "4470": 1, // 1 × Простая древесина / Simple Wood
            "247786": 1, // 1 × Частица магии / Mote of Magic
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Darnassus", "Durotar", "Zephras Isle", "Ironforge", "Teldrassil", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Дарнасс", "Дуротар", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Stonetalon Mountains", "Orgrimmar", "Zephras Isle", "Undercity", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Когтистые горы", "Оргриммар", "Остров Зефрис", "Подгород", "Тирисфальские леса"],
    },
    // Строка Excel 432; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Bracer - Minor Deflect",
        name_ru: "Чары для браслетов: малое отражение",
        id: null,
        spell_id: 7428,
        required_skill: 1,
        orange_end: 80,
        yellow_end: 100,
        green_end: 120,
        gray_at: 120,
        materials: {
            "10938": 1, // 1 × Малая магическая субстанция / Lesser Magic Essence
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Darnassus", "Durotar", "Zephras Isle", "Ironforge", "Teldrassil", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Дарнасс", "Дуротар", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Stonetalon Mountains", "Orgrimmar", "Zephras Isle", "Undercity", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Когтистые горы", "Оргриммар", "Остров Зефрис", "Подгород", "Тирисфальские леса"],
    },
    // Строка Excel 433; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Bracer - Inferior Stamina",
        name_ru: "Чары для наручей: низшая выносливость",
        id: null,
        spell_id: 7418,
        required_skill: 1,
        orange_end: 20,
        yellow_end: 22,
        green_end: 25,
        gray_at: 25,
        materials: {
            "247786": 1, // 1 × Частица магии / Mote of Magic
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Darnassus", "Durotar", "Zephras Isle", "Ironforge", "Teldrassil", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Дарнасс", "Дуротар", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Stonetalon Mountains", "Orgrimmar", "Zephras Isle", "Undercity", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Когтистые горы", "Оргриммар", "Остров Зефрис", "Подгород", "Тирисфальские леса"],
    },
    // Строка Excel 434; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Dust to Motes",
        name_ru: "Частица магии",
        id: 247786,
        spell_id: 1245320,
        required_skill: 1,
        orange_end: 10,
        yellow_end: 12,
        green_end: 15,
        gray_at: 15,
        materials: {
            "10940": 1, // 1 × Странная пыль / Strange Dust
        },
        output_quantity: 3,
        source: "Teacher",
        source_location_alliance_eng: ["Darnassus", "Durotar", "Zephras Isle", "Ironforge", "Teldrassil", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Дарнасс", "Дуротар", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Stonetalon Mountains", "Orgrimmar", "Zephras Isle", "Undercity", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Когтистые горы", "Оргриммар", "Остров Зефрис", "Подгород", "Тирисфальские леса"],
    },
    // Строка Excel 435; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "enchanting",
        name_eng: "Minor Wizard Oil",
        name_ru: "Слабое волшебное масло",
        id: 20744,
        spell_id: 25124,
        required_skill: 5,
        orange_end: 30,
        yellow_end: 47,
        green_end: 65,
        gray_at: 65,
        materials: {
            "10940": 1, // 1 × Странная пыль / Strange Dust
            "17034": 1, // 1 × Семена клена / Maple Seed
            "3371": 1, // 1 × Пустая колба / Empty Vial
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Darnassus", "Zephras Isle", "Silithus", "Ironforge", "Stormwind"],
        source_location_alliance_ru: ["Дарнасс", "Остров Зефрис", "Силитус", "Стальгорн", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "Silithus"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Силитус"],
    },
    // Строка Excel 436; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Lesser Magic Wand",
        name_ru: "Малый магический жезл",
        id: 11287,
        spell_id: 14293,
        required_skill: 10,
        orange_end: 75,
        yellow_end: 95,
        green_end: 115,
        gray_at: 115,
        materials: {
            "4470": 1, // 1 × Простая древесина / Simple Wood
            "10938": 1, // 1 × Малая магическая субстанция / Lesser Magic Essence
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Zephras Isle", "Ironforge", "Teldrassil", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Stonetalon Mountains", "Orgrimmar", "Zephras Isle", "Undercity", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Когтистые горы", "Оргриммар", "Остров Зефрис", "Подгород", "Тирисфальские леса"],
    },
    // Строка Excel 437; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Chest - Inferior Stamina",
        name_ru: "Чары для нагрудника: низшая выносливость",
        id: null,
        spell_id: 7420,
        required_skill: 15,
        orange_end: 70,
        yellow_end: 90,
        green_end: 110,
        gray_at: 110,
        materials: {
            "10940": 1, // 1 × Странная пыль / Strange Dust
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Zephras Isle", "Ironforge", "Teldrassil", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Stonetalon Mountains", "Orgrimmar", "Zephras Isle", "Undercity", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Когтистые горы", "Оргриммар", "Остров Зефрис", "Подгород", "Тирисфальские леса"],
    },
    // Строка Excel 438; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchanted Lute",
        name_ru: "Зачарованная лютня",
        id: 279976,
        spell_id: 1230643,
        required_skill: 20,
        orange_end: 20,
        yellow_end: 22,
        green_end: 25,
        gray_at: 25,
        materials: {
            "4470": 1, // 1 × Простая древесина / Simple Wood
            "10940": 1, // 1 × Странная пыль / Strange Dust
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Zephras Isle", "Ironforge", "Teldrassil", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Stonetalon Mountains", "Orgrimmar", "Zephras Isle", "Undercity", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Когтистые горы", "Оргриммар", "Остров Зефрис", "Подгород", "Тирисфальские леса"],
    },
    // Строка Excel 439; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "enchanting",
        name_eng: "Enchant Chest - Minor Intellect",
        name_ru: "Чары для нагрудника: слабый интеллект",
        id: null,
        spell_id: 7443,
        required_skill: 20,
        orange_end: 80,
        yellow_end: 100,
        green_end: 120,
        gray_at: 120,
        materials: {
            "10938": 1, // 1 × Малая магическая субстанция / Lesser Magic Essence
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Darnassus", "Zephras Isle", "Silithus", "Ironforge", "Stormwind"],
        source_location_alliance_ru: ["Дарнасс", "Остров Зефрис", "Силитус", "Стальгорн", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "Silithus", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Силитус", "Тирисфальские леса"],
    },
    // Строка Excel 440; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Chest - Minor Absorption",
        name_ru: "Чары для нагрудника: малое поглощение",
        id: null,
        spell_id: 7426,
        required_skill: 40,
        orange_end: 90,
        yellow_end: 110,
        green_end: 130,
        gray_at: 130,
        materials: {
            "10938": 1, // 1 × Малая магическая субстанция / Lesser Magic Essence
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Zephras Isle", "Ironforge", "Teldrassil", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Stonetalon Mountains", "Orgrimmar", "Zephras Isle", "Undercity", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Когтистые горы", "Оргриммар", "Остров Зефрис", "Подгород", "Тирисфальские леса"],
    },
    // Строка Excel 441; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Cloak - Minor Resistance",
        name_ru: "Чары для плаща: малое сопротивление магии",
        id: null,
        spell_id: 7454,
        required_skill: 45,
        orange_end: 95,
        yellow_end: 115,
        green_end: 135,
        gray_at: 135,
        materials: {
            "10940": 1, // 1 × Странная пыль / Strange Dust
            "10938": 1, // 1 × Малая магическая субстанция / Lesser Magic Essence
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Zephras Isle", "Ironforge", "Teldrassil", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Stonetalon Mountains", "Orgrimmar", "Zephras Isle", "Undercity", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Когтистые горы", "Оргриммар", "Остров Зефрис", "Подгород", "Тирисфальские леса"],
    },
    // Строка Excel 442; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Bracer - Minor Stamina",
        name_ru: "Чары для браслетов: малая выносливость",
        id: null,
        spell_id: 7457,
        required_skill: 50,
        orange_end: 100,
        yellow_end: 120,
        green_end: 140,
        gray_at: 140,
        materials: {
            "10940": 2, // 2 × Странная пыль / Strange Dust
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Zephras Isle", "Ironforge", "Teldrassil", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Stonetalon Mountains", "Orgrimmar", "Zephras Isle", "Undercity", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Когтистые горы", "Оргриммар", "Остров Зефрис", "Подгород", "Тирисфальские леса"],
    },
    // Строка Excel 443; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Chest - Lesser Stamina",
        name_ru: "Чары для нагрудника: малая выносливость",
        id: null,
        spell_id: 7748,
        required_skill: 60,
        orange_end: 105,
        yellow_end: 125,
        green_end: 145,
        gray_at: 145,
        materials: {
            "10940": 1, // 1 × Странная пыль / Strange Dust
            "10938": 1, // 1 × Малая магическая субстанция / Lesser Magic Essence
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Zephras Isle", "Ironforge", "Teldrassil", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Stonetalon Mountains", "Orgrimmar", "Zephras Isle", "Undercity", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Когтистые горы", "Оргриммар", "Остров Зефрис", "Подгород", "Тирисфальские леса"],
    },
    // Строка Excel 444; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Greater Magic Wand",
        name_ru: "Большой магический жезл",
        id: 11288,
        spell_id: 14807,
        required_skill: 70,
        orange_end: 110,
        yellow_end: 130,
        green_end: 150,
        gray_at: 150,
        materials: {
            "4470": 1, // 1 × Простая древесина / Simple Wood
            "10938": 2, // 2 × Малая магическая субстанция / Lesser Magic Essence
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Zephras Isle", "Ironforge", "Teldrassil", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Stonetalon Mountains", "Orgrimmar", "Zephras Isle", "Undercity", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Когтистые горы", "Оргриммар", "Остров Зефрис", "Подгород", "Тирисфальские леса"],
    },
    // Строка Excel 445; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Cloak - Minor Protection",
        name_ru: "Чары для плаща: слабая броня",
        id: null,
        spell_id: 7771,
        required_skill: 70,
        orange_end: 110,
        yellow_end: 130,
        green_end: 150,
        gray_at: 150,
        materials: {
            "10940": 2, // 2 × Странная пыль / Strange Dust
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Zephras Isle", "Ironforge", "Teldrassil", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Stonetalon Mountains", "Orgrimmar", "Zephras Isle", "Undercity", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Когтистые горы", "Оргриммар", "Остров Зефрис", "Подгород", "Тирисфальские леса"],
    },
    // Строка Excel 446; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Bracer - Minor Agility",
        name_ru: "Чары для браслетов: малая ловкость",
        id: null,
        spell_id: 7779,
        required_skill: 80,
        orange_end: 115,
        yellow_end: 135,
        green_end: 155,
        gray_at: 155,
        materials: {
            "10940": 1, // 1 × Странная пыль / Strange Dust
            "10938": 2, // 2 × Малая магическая субстанция / Lesser Magic Essence
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Ironforge", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Стальгорн", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Stonetalon Mountains", "Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Когтистые горы", "Оргриммар", "Подгород"],
    },
    // Строка Excel 447; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "enchanting",
        name_eng: "Enchant Chest - Lesser Intellect",
        name_ru: "Чары для нагрудника: малый интеллект",
        id: null,
        spell_id: 7776,
        required_skill: 80,
        orange_end: 115,
        yellow_end: 135,
        green_end: 155,
        gray_at: 155,
        materials: {
            "10938": 2, // 2 × Малая магическая субстанция / Lesser Magic Essence
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: [],
        source_location_alliance_ru: [],
        source_location_horde_eng: ["Orgrimmar", "Silverpine Forest"],
        source_location_horde_ru: ["Оргриммар", "Серебряный бор"],
    },
    // Строка Excel 448; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Weapon - Minor Striking",
        name_ru: "Чары для оружия: малый разящий удар",
        id: null,
        spell_id: 7788,
        required_skill: 90,
        orange_end: 120,
        yellow_end: 140,
        green_end: 160,
        gray_at: 160,
        materials: {
            "10940": 1, // 1 × Странная пыль / Strange Dust
            "10938": 1, // 1 × Малая магическая субстанция / Lesser Magic Essence
            "10978": 1, // 1 × Малый мерцающий осколок / Small Glimmering Shard
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Ironforge", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Стальгорн", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Stonetalon Mountains", "Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Когтистые горы", "Оргриммар", "Подгород"],
    },
    // Строка Excel 449; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Runed Silver Rod",
        name_ru: "Рунный серебряный жезл",
        id: 6339,
        spell_id: 7795,
        required_skill: 100,
        orange_end: 130,
        yellow_end: 150,
        green_end: 170,
        gray_at: 170,
        materials: {
            "6338": 1, // 1 × Серебряный жезл / Silver Rod
            "10940": 3, // 3 × Странная пыль / Strange Dust
            "10938": 4, // 4 × Малая магическая субстанция / Lesser Magic Essence
            "1210": 1, // 1 × Камень теней / Shadowgem
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Ironforge", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Стальгорн", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Stonetalon Mountains", "Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Когтистые горы", "Оргриммар", "Подгород"],
    },
    // Строка Excel 450; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant 2H Weapon - Minor Impact",
        name_ru: "Чары для двуручного оружия: малый импульс",
        id: null,
        spell_id: 7745,
        required_skill: 100,
        orange_end: 130,
        yellow_end: 150,
        green_end: 170,
        gray_at: 170,
        materials: {
            "10940": 1, // 1 × Странная пыль / Strange Dust
            "10978": 1, // 1 × Малый мерцающий осколок / Small Glimmering Shard
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Ironforge", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Стальгорн", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Stonetalon Mountains", "Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Когтистые горы", "Оргриммар", "Подгород"],
    },
    // Строка Excel 451; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant 2H Weapon - Lesser Intellect",
        name_ru: "Чары для двуручного оружия: малый интеллект",
        id: null,
        spell_id: 7793,
        required_skill: 100,
        orange_end: 130,
        yellow_end: 150,
        green_end: 170,
        gray_at: 170,
        materials: {
            "10938": 4, // 4 × Малая магическая субстанция / Lesser Magic Essence
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Silverpine Forest"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Серебряный бор"],
    },
    // Строка Excel 452; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Shield - Minor Stamina",
        name_ru: "Чары для щита: малая выносливость",
        id: null,
        spell_id: 13378,
        required_skill: 105,
        orange_end: 130,
        yellow_end: 150,
        green_end: 170,
        gray_at: 170,
        materials: {
            "10998": 1, // 1 × Малая астральная субстанция / Lesser Astral Essence
            "10940": 1, // 1 × Странная пыль / Strange Dust
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Ironforge", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Стальгорн", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Stonetalon Mountains", "Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Когтистые горы", "Оргриммар", "Подгород"],
    },
    // Строка Excel 453; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "enchanting",
        name_eng: "Enchant Cloak - Minor Agility",
        name_ru: "Чары для плаща: малая ловкость",
        id: null,
        spell_id: 13419,
        required_skill: 110,
        orange_end: 135,
        yellow_end: 155,
        green_end: 175,
        gray_at: 175,
        materials: {
            "10998": 1, // 1 × Малая астральная субстанция / Lesser Astral Essence
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Ashenvale"],
        source_location_alliance_ru: ["Ясеневый лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 454; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Cloak - Lesser Protection",
        name_ru: "Чары для плаща: малая защита",
        id: null,
        spell_id: 13421,
        required_skill: 115,
        orange_end: 140,
        yellow_end: 160,
        green_end: 180,
        gray_at: 180,
        materials: {
            "10940": 3, // 3 × Странная пыль / Strange Dust
            "10978": 1, // 1 × Малый мерцающий осколок / Small Glimmering Shard
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Ironforge", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Стальгорн", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Stonetalon Mountains", "Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Когтистые горы", "Оргриммар", "Подгород"],
    },
    // Строка Excel 455; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Chest - Stamina",
        name_ru: "Чары для нагрудника: выносливость",
        id: null,
        spell_id: 7857,
        required_skill: 120,
        orange_end: 145,
        yellow_end: 165,
        green_end: 185,
        gray_at: 185,
        materials: {
            "10940": 2, // 2 × Странная пыль / Strange Dust
            "10998": 1, // 1 × Малая астральная субстанция / Lesser Astral Essence
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Ironforge", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Стальгорн", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Stonetalon Mountains", "Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Когтистые горы", "Оргриммар", "Подгород"],
    },
    // Строка Excel 456; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Boots - Minor Stamina",
        name_ru: "Чары для обуви: малая выносливость",
        id: null,
        spell_id: 7863,
        required_skill: 125,
        orange_end: 150,
        yellow_end: 170,
        green_end: 190,
        gray_at: 190,
        materials: {
            "10940": 4, // 4 × Странная пыль / Strange Dust
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Ironforge", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Стальгорн", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Stonetalon Mountains", "Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Когтистые горы", "Оргриммар", "Подгород"],
    },
    // Строка Excel 457; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Boots - Minor Agility",
        name_ru: "Чары для обуви: малая ловкость",
        id: null,
        spell_id: 7867,
        required_skill: 125,
        orange_end: 150,
        yellow_end: 170,
        green_end: 190,
        gray_at: 190,
        materials: {
            "10940": 3, // 3 × Странная пыль / Strange Dust
            "10998": 1, // 1 × Малая астральная субстанция / Lesser Astral Essence
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Hillsbrad Foothills"],
        source_location_alliance_ru: ["Предгорья Хилсбрада"],
        source_location_horde_eng: ["Thunder Bluff", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Громовой Утёс", "Предгорья Хилсбрада"],
    },
    // Строка Excel 458; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Cloak - Lesser Fire Resistance",
        name_ru: "Чары для плаща: малое сопротивление огню",
        id: null,
        spell_id: 7861,
        required_skill: 125,
        orange_end: 150,
        yellow_end: 170,
        green_end: 190,
        gray_at: 190,
        materials: {
            "6371": 1, // 1 × Зажигательное масло / Fire Oil
            "10998": 1, // 1 × Малая астральная субстанция / Lesser Astral Essence
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Ironforge", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Стальгорн", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Stonetalon Mountains", "Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Когтистые горы", "Оргриммар", "Подгород"],
    },
    // Строка Excel 459; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Bracer - Lesser Stamina",
        name_ru: "Чары для браслетов: малая выносливость",
        id: null,
        spell_id: 13501,
        required_skill: 130,
        orange_end: 155,
        yellow_end: 175,
        green_end: 195,
        gray_at: 195,
        materials: {
            "11083": 1, // 1 × Пыль духа / Soul Dust
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Ironforge", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Стальгорн", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Stonetalon Mountains", "Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Когтистые горы", "Оргриммар", "Подгород"],
    },
    // Строка Excel 460; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Shield - Lesser Spirit",
        name_ru: "Чары для щита: малый дух",
        id: null,
        spell_id: 13485,
        required_skill: 130,
        orange_end: 155,
        yellow_end: 175,
        green_end: 195,
        gray_at: 195,
        materials: {
            "10998": 1, // 1 × Малая астральная субстанция / Lesser Astral Essence
            "10940": 2, // 2 × Странная пыль / Strange Dust
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Ironforge", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Стальгорн", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Stonetalon Mountains", "Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Когтистые горы", "Оргриммар", "Подгород"],
    },
    // Строка Excel 461; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "enchanting",
        name_eng: "Enchant Bracer - Lesser Strength",
        name_ru: "Чары для браслетов: малая сила",
        id: null,
        spell_id: 13536,
        required_skill: 140,
        orange_end: 165,
        yellow_end: 185,
        green_end: 205,
        gray_at: 205,
        materials: {
            "11083": 1, // 1 × Пыль духа / Soul Dust
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Ashenvale"],
        source_location_alliance_ru: ["Ясеневый лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 462; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Chest - Lesser Absorption",
        name_ru: "Чары для нагрудника: малое поглощение",
        id: null,
        spell_id: 13538,
        required_skill: 140,
        orange_end: 165,
        yellow_end: 185,
        green_end: 205,
        gray_at: 205,
        materials: {
            "10940": 1, // 1 × Странная пыль / Strange Dust
            "10998": 1, // 1 × Малая астральная субстанция / Lesser Astral Essence
            "11084": 1, // 1 × Большой мерцающий осколок / Large Glimmering Shard
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Ironforge", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Стальгорн", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Stonetalon Mountains", "Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Когтистые горы", "Оргриммар", "Подгород"],
    },
    // Строка Excel 463; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Weapon - Lesser Striking",
        name_ru: "Чары для оружия: малый разящий удар",
        id: null,
        spell_id: 13503,
        required_skill: 140,
        orange_end: 165,
        yellow_end: 185,
        green_end: 205,
        gray_at: 205,
        materials: {
            "11083": 1, // 1 × Пыль духа / Soul Dust
            "11084": 1, // 1 × Большой мерцающий осколок / Large Glimmering Shard
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Ironforge", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Стальгорн", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Stonetalon Mountains", "Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Когтистые горы", "Оргриммар", "Подгород"],
    },
    // Строка Excel 464; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant 2H Weapon - Lesser Impact",
        name_ru: "Чары для двуручного оружия: малый импульс",
        id: null,
        spell_id: 13529,
        required_skill: 145,
        orange_end: 170,
        yellow_end: 190,
        green_end: 210,
        gray_at: 210,
        materials: {
            "11083": 1, // 1 × Пыль духа / Soul Dust
            "11084": 1, // 1 × Большой мерцающий осколок / Large Glimmering Shard
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Ironforge", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Стальгорн", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Stonetalon Mountains", "Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Когтистые горы", "Оргриммар", "Подгород"],
    },
    // Строка Excel 465; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Chest - Intellect",
        name_ru: "Чары для нагрудника: интеллект",
        id: null,
        spell_id: 13607,
        required_skill: 145,
        orange_end: 170,
        yellow_end: 190,
        green_end: 210,
        gray_at: 210,
        materials: {
            "11082": 1, // 1 × Великая астральная субстанция / Greater Astral Essence
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Ironforge", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Стальгорн", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Stonetalon Mountains", "Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Когтистые горы", "Оргриммар", "Подгород"],
    },
    // Строка Excel 466; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Runed Golden Rod",
        name_ru: "Рунический золотой жезл",
        id: 11130,
        spell_id: 13628,
        required_skill: 150,
        orange_end: 175,
        yellow_end: 195,
        green_end: 215,
        gray_at: 215,
        materials: {
            "11128": 1, // 1 × Золотой жезл / Golden Rod
            "5500": 1, // 1 × Радужная жемчужина / Iridescent Pearl
            "11082": 1, // 1 × Великая астральная субстанция / Greater Astral Essence
            "11083": 1, // 1 × Пыль духа / Soul Dust
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Ironforge", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Стальгорн", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Stonetalon Mountains", "Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Когтистые горы", "Оргриммар", "Подгород"],
    },
    // Строка Excel 467; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "enchanting",
        name_eng: "Minor Mana Oil",
        name_ru: "Слабое масло маны",
        id: 20745,
        spell_id: 25125,
        required_skill: 150,
        orange_end: 160,
        yellow_end: 170,
        green_end: 180,
        gray_at: 180,
        materials: {
            "11083": 1, // 1 × Пыль духа / Soul Dust
            "17034": 2, // 2 × Семена клена / Maple Seed
            "3372": 1, // 1 × Освинцованная колба / Leaded Vial
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Darnassus", "Zephras Isle", "Silithus", "Ironforge", "Stormwind"],
        source_location_alliance_ru: ["Дарнасс", "Остров Зефрис", "Силитус", "Стальгорн", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "Silithus"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Силитус"],
    },
    // Строка Excel 468; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Bracer - Lesser Intellect",
        name_ru: "Чары для браслетов: малый интеллект",
        id: null,
        spell_id: 13622,
        required_skill: 150,
        orange_end: 175,
        yellow_end: 195,
        green_end: 215,
        gray_at: 215,
        materials: {
            "11082": 1, // 1 × Великая астральная субстанция / Greater Astral Essence
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Ironforge", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Стальгорн", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Stonetalon Mountains", "Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Когтистые горы", "Оргриммар", "Подгород"],
    },
    // Строка Excel 469; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Chest - Minor Stats",
        name_ru: "Чары для нагрудника: слабое повышение характеристик",
        id: null,
        spell_id: 13626,
        required_skill: 150,
        orange_end: 175,
        yellow_end: 195,
        green_end: 215,
        gray_at: 215,
        materials: {
            "10998": 1, // 1 × Малая астральная субстанция / Lesser Astral Essence
            "11083": 1, // 1 × Пыль духа / Soul Dust
            "11084": 1, // 1 × Большой мерцающий осколок / Large Glimmering Shard
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Darnassus", "Ironforge", "Feralas", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Дарнасс", "Стальгорн", "Фералас", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Stonetalon Mountains", "Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Громовой Утёс", "Когтистые горы", "Оргриммар", "Подгород"],
    },
    // Строка Excel 470; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Lesser Mystic Wand",
        name_ru: "Малый мистический жезл",
        id: 11289,
        spell_id: 14809,
        required_skill: 155,
        orange_end: 175,
        yellow_end: 195,
        green_end: 215,
        gray_at: 215,
        materials: {
            "11291": 1, // 1 × Звездная древесина / Star Wood
            "11134": 1, // 1 × Малая таинственная субстанция / Lesser Mystic Essence
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 471; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Cloak - Defense",
        name_ru: "Чары для плаща: защита III",
        id: null,
        spell_id: 13635,
        required_skill: 155,
        orange_end: 175,
        yellow_end: 195,
        green_end: 215,
        gray_at: 215,
        materials: {
            "11138": 1, // 1 × Малый светящийся осколок / Small Glowing Shard
            "11083": 1, // 1 × Пыль духа / Soul Dust
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 472; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Shield - Lesser Stamina",
        name_ru: "Чары для щита: малая выносливость",
        id: null,
        spell_id: 13631,
        required_skill: 155,
        orange_end: 175,
        yellow_end: 195,
        green_end: 215,
        gray_at: 215,
        materials: {
            "11134": 1, // 1 × Малая таинственная субстанция / Lesser Mystic Essence
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 473; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Chest - Greater Stamina",
        name_ru: "Чары для нагрудника: большая выносливость",
        id: null,
        spell_id: 13640,
        required_skill: 160,
        orange_end: 180,
        yellow_end: 200,
        green_end: 220,
        gray_at: 220,
        materials: {
            "11083": 2, // 2 × Пыль духа / Soul Dust
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 474; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Boots - Lesser Agility",
        name_ru: "Чары для обуви: малая ловкость",
        id: null,
        spell_id: 13637,
        required_skill: 160,
        orange_end: 180,
        yellow_end: 200,
        green_end: 220,
        gray_at: 220,
        materials: {
            "11083": 1, // 1 × Пыль духа / Soul Dust
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 475; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Bracer - Spirit",
        name_ru: "Чары для браслетов: дух III",
        id: null,
        spell_id: 13642,
        required_skill: 165,
        orange_end: 185,
        yellow_end: 205,
        green_end: 225,
        gray_at: 225,
        materials: {
            "11134": 1, // 1 × Малая таинственная субстанция / Lesser Mystic Essence
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 476; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Bracer - Stamina",
        name_ru: "Чары для браслетов: выносливость III",
        id: null,
        spell_id: 13648,
        required_skill: 170,
        orange_end: 190,
        yellow_end: 210,
        green_end: 230,
        gray_at: 230,
        materials: {
            "11083": 3, // 3 × Пыль духа / Soul Dust
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 477; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Bracer - Lesser Deflection",
        name_ru: "Чары для браслетов: малое отражение",
        id: null,
        spell_id: 13646,
        required_skill: 170,
        orange_end: 190,
        yellow_end: 210,
        green_end: 230,
        gray_at: 230,
        materials: {
            "11134": 1, // 1 × Малая таинственная субстанция / Lesser Mystic Essence
            "11083": 1, // 1 × Пыль духа / Soul Dust
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Hillsbrad Foothills"],
        source_location_alliance_ru: ["Предгорья Хилсбрада"],
        source_location_horde_eng: ["Arathi Highlands"],
        source_location_horde_ru: ["Нагорье Арати"],
    },
    // Строка Excel 478; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Boots - Lesser Stamina",
        name_ru: "Чары для обуви: малая выносливость",
        id: null,
        spell_id: 13644,
        required_skill: 170,
        orange_end: 190,
        yellow_end: 210,
        green_end: 230,
        gray_at: 230,
        materials: {
            "11083": 2, // 2 × Пыль духа / Soul Dust
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 479; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Greater Mystic Wand",
        name_ru: "Большой таинственный жезл",
        id: 217287,
        spell_id: 14810,
        required_skill: 175,
        orange_end: 195,
        yellow_end: 215,
        green_end: 235,
        gray_at: 235,
        materials: {
            "11291": 1, // 1 × Звездная древесина / Star Wood
            "11134": 1, // 1 × Малая таинственная субстанция / Lesser Mystic Essence
            "11137": 1, // 1 × Пыль провидения / Vision Dust
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 480; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Cloak - Fire Resistance",
        name_ru: "Чары для плаща: сопротивление огню",
        id: null,
        spell_id: 13657,
        required_skill: 175,
        orange_end: 195,
        yellow_end: 215,
        green_end: 235,
        gray_at: 235,
        materials: {
            "11134": 1, // 1 × Малая таинственная субстанция / Lesser Mystic Essence
            "7068": 1, // 1 × Первородный огонь / Elemental Fire
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 481; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Bracer - Strength",
        name_ru: "Чары для браслетов: сила III",
        id: null,
        spell_id: 13661,
        required_skill: 180,
        orange_end: 200,
        yellow_end: 220,
        green_end: 240,
        gray_at: 240,
        materials: {
            "11137": 1, // 1 × Пыль провидения / Vision Dust
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 482; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Shield - Spirit",
        name_ru: "Чары для щита: дух",
        id: null,
        spell_id: 13659,
        required_skill: 180,
        orange_end: 200,
        yellow_end: 220,
        green_end: 240,
        gray_at: 240,
        materials: {
            "11134": 1, // 1 × Малая таинственная субстанция / Lesser Mystic Essence
            "11137": 1, // 1 × Пыль провидения / Vision Dust
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 483; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Chest - Greater Intellect",
        name_ru: "Чары для нагрудника: сильный интеллект",
        id: null,
        spell_id: 13663,
        required_skill: 185,
        orange_end: 205,
        yellow_end: 225,
        green_end: 245,
        gray_at: 245,
        materials: {
            "11134": 1, // 1 × Малая таинственная субстанция / Lesser Mystic Essence
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 484; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Weapon - Striking",
        name_ru: "Чары для оружия: удар III",
        id: null,
        spell_id: 13693,
        required_skill: 195,
        orange_end: 215,
        yellow_end: 235,
        green_end: 255,
        gray_at: 255,
        materials: {
            "11135": 1, // 1 × Великая таинственная субстанция / Greater Mystic Essence
            "11139": 1, // 1 × Большой светящийся осколок / Large Glowing Shard
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 485; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "enchanting",
        name_eng: "Lesser Wizard Oil",
        name_ru: "Малое волшебное масло",
        id: 20746,
        spell_id: 25126,
        required_skill: 200,
        orange_end: 210,
        yellow_end: 220,
        green_end: 230,
        gray_at: 230,
        materials: {
            "11137": 1, // 1 × Пыль провидения / Vision Dust
            "17035": 2, // 2 × Семя из Тернистой долины / Stranglethorn Seed
            "3372": 1, // 1 × Освинцованная колба / Leaded Vial
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Darnassus", "Zephras Isle", "Silithus", "Ironforge", "Stormwind"],
        source_location_alliance_ru: ["Дарнасс", "Остров Зефрис", "Силитус", "Стальгорн", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "Silithus"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Силитус"],
    },
    // Строка Excel 486; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Runed Truesilver Rod",
        name_ru: "Рунический жезл из истинного серебра",
        id: 11145,
        spell_id: 13702,
        required_skill: 200,
        orange_end: 220,
        yellow_end: 240,
        green_end: 260,
        gray_at: 260,
        materials: {
            "11144": 1, // 1 × Жезл из истинного серебра / Truesilver Rod
            "7971": 1, // 1 × Черная жемчужина / Black Pearl
            "11135": 1, // 1 × Великая таинственная субстанция / Greater Mystic Essence
            "11137": 1, // 1 × Пыль провидения / Vision Dust
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 487; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant 2H Weapon - Impact",
        name_ru: "Чары для двуручного оружия: импульс III",
        id: null,
        spell_id: 13695,
        required_skill: 200,
        orange_end: 220,
        yellow_end: 240,
        green_end: 260,
        gray_at: 260,
        materials: {
            "11137": 2, // 2 × Пыль провидения / Vision Dust
            "11139": 1, // 1 × Большой светящийся осколок / Large Glowing Shard
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 488; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Chest - Lesser Stats",
        name_ru: "Чары для нагрудника: малые характеристики",
        id: null,
        spell_id: 13700,
        required_skill: 200,
        orange_end: 220,
        yellow_end: 240,
        green_end: 260,
        gray_at: 260,
        materials: {
            "11135": 1, // 1 × Великая таинственная субстанция / Greater Mystic Essence
            "11137": 1, // 1 × Пыль провидения / Vision Dust
            "11139": 1, // 1 × Большой светящийся осколок / Large Glowing Shard
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 489; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Cloak - Greater Defense",
        name_ru: "Чары для плаща: защита IV",
        id: null,
        spell_id: 13746,
        required_skill: 205,
        orange_end: 225,
        yellow_end: 245,
        green_end: 265,
        gray_at: 265,
        materials: {
            "11137": 1, // 1 × Пыль провидения / Vision Dust
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 490; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Cloak - Resistance",
        name_ru: "Чары для плаща: сопротивление",
        id: null,
        spell_id: 13794,
        required_skill: 205,
        orange_end: 225,
        yellow_end: 245,
        green_end: 265,
        gray_at: 265,
        materials: {
            "11174": 1, // 1 × Малая субстанция Пустоты / Lesser Nether Essence
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 491; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Bracer - Intellect",
        name_ru: "Чары для браслетов: интеллект III",
        id: null,
        spell_id: 13822,
        required_skill: 210,
        orange_end: 230,
        yellow_end: 250,
        green_end: 270,
        gray_at: 270,
        materials: {
            "11174": 1, // 1 × Малая субстанция Пустоты / Lesser Nether Essence
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 492; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Gloves - Agility",
        name_ru: "Чары для перчаток: ловкость",
        id: null,
        spell_id: 13815,
        required_skill: 210,
        orange_end: 230,
        yellow_end: 250,
        green_end: 270,
        gray_at: 270,
        materials: {
            "11137": 1, // 1 × Пыль провидения / Vision Dust
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 493; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Boots - Stamina",
        name_ru: "Чары для обуви: выносливость III",
        id: null,
        spell_id: 13836,
        required_skill: 215,
        orange_end: 235,
        yellow_end: 255,
        green_end: 275,
        gray_at: 275,
        materials: {
            "11137": 2, // 2 × Пыль провидения / Vision Dust
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 494; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Chest - Superior Stamina",
        name_ru: "Чары для нагрудника: высшая выносливость",
        id: null,
        spell_id: 13858,
        required_skill: 220,
        orange_end: 240,
        yellow_end: 260,
        green_end: 280,
        gray_at: 280,
        materials: {
            "11137": 3, // 3 × Пыль провидения / Vision Dust
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 495; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Boots - Minor Speed",
        name_ru: "Чары для обуви: слабая скорость",
        id: null,
        spell_id: 13890,
        required_skill: 225,
        orange_end: 245,
        yellow_end: 265,
        green_end: 285,
        gray_at: 285,
        materials: {
            "11177": 1, // 1 × Малый светозарный осколок / Small Radiant Shard
            "7909": 1, // 1 × Аквамарин / Aquamarine
            "11174": 1, // 1 × Малая субстанция Пустоты / Lesser Nether Essence
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // Строка Excel 496; реагенты: RecipeData.lua.
    {
        profession: "enchanting",
        name_eng: "Enchant Gloves - Strength",
        name_ru: "Чары для перчаток: сила",
        id: null,
        spell_id: 13887,
        required_skill: 225,
        orange_end: 245,
        yellow_end: 265,
        green_end: 285,
        gray_at: 285,
        materials: {
            "11174": 1, // 1 × Малая субстанция Пустоты / Lesser Nether Essence
            "11137": 2, // 2 × Пыль провидения / Vision Dust
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Элвиннский лес"],
        source_location_horde_eng: ["Stonetalon Mountains"],
        source_location_horde_ru: ["Когтистые горы"],
    },
    // firstaid
    // Строка Excel 497; реагенты: RecipeData.lua.
    {
        profession: "firstaid",
        name_eng: "Linen Bandage",
        name_ru: "Льняные бинты",
        id: 1251,
        spell_id: 3275,
        required_skill: 1,
        orange_end: 30,
        yellow_end: 45,
        green_end: 60,
        gray_at: 60,
        materials: {
            "2589": 1, // 1 × Льняной материал / Linen Cloth
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Wetlands", "Darnassus", "Dun Morogh", "Zephras Isle", "Dustwallow Marsh", "Ironforge", "Teldrassil", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Болотина", "Дарнасс", "Дун Морог", "Остров Зефрис", "Пылевые топи", "Стальгорн", "Тельдрассил", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Mulgore", "Arathi Highlands", "Orgrimmar", "Zephras Isle", "Undercity", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Мулгор", "Нагорье Арати", "Оргриммар", "Остров Зефрис", "Подгород", "Тирисфальские леса"],
    },
    // Строка Excel 498; реагенты: RecipeData.lua.
    {
        profession: "firstaid",
        name_eng: "Minor Healing Potion",
        name_ru: "Слабое лечебное зелье",
        id: 118,
        spell_id: 1244431,
        required_skill: 1,
        orange_end: 55,
        yellow_end: 75,
        green_end: 95,
        gray_at: 95,
        materials: {
            "3371": 1, // 1 × Пустая колба / Empty Vial
            "2678": 1, // 1 × Пряные травы / Mild Spices
            "2447": 1, // 1 × Мироцвет / Peacebloom
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Teldrassil"],
        source_location_alliance_ru: ["Тельдрассил"],
        source_location_horde_eng: ["Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Оргриммар", "Подгород"],
    },
    // Строка Excel 499; реагенты: RecipeData.lua.
    {
        profession: "firstaid",
        name_eng: "First Aid Kit",
        name_ru: "Набор первой помощи",
        id: 279968,
        spell_id: 1230117,
        required_skill: 20,
        orange_end: 20,
        yellow_end: 22,
        green_end: 25,
        gray_at: 25,
        materials: {
            "1251": 3, // 3 × Льняные бинты / Linen Bandage
            "159": 1, // 1 × Освежающая ключевая вода / Refreshing Spring Water
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Wetlands", "Darnassus", "Dun Morogh", "Zephras Isle", "Ironforge", "Teldrassil", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Болотина", "Дарнасс", "Дун Морог", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Тирисфальские леса"],
    },
    // Строка Excel 500; реагенты: RecipeData.lua.
    {
        profession: "firstaid",
        name_eng: "Heavy Linen Bandage",
        name_ru: "Плотные льняные бинты",
        id: 2581,
        spell_id: 3276,
        required_skill: 40,
        orange_end: 50,
        yellow_end: 75,
        green_end: 100,
        gray_at: 100,
        materials: {
            "2589": 2, // 2 × Льняной материал / Linen Cloth
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Wetlands", "Darnassus", "Dun Morogh", "Zephras Isle", "Ironforge", "Teldrassil", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Болотина", "Дарнасс", "Дун Морог", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Тирисфальские леса"],
    },
    // Строка Excel 501; реагенты: RecipeData.lua.
    {
        profession: "firstaid",
        name_eng: "Lesser Healing Potion",
        name_ru: "Простое лечебное зелье",
        id: 858,
        spell_id: 1244432,
        required_skill: 55,
        orange_end: 85,
        yellow_end: 105,
        green_end: 125,
        gray_at: 125,
        materials: {
            "3371": 1, // 1 × Пустая колба / Empty Vial
            "2678": 2, // 2 × Пряные травы / Mild Spices
            "2450": 1, // 1 × Остротерн / Briarthorn
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Wetlands", "Darnassus", "Dun Morogh", "Zephras Isle", "Ironforge", "Teldrassil", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Болотина", "Дарнасс", "Дун Морог", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Тирисфальские леса"],
    },
    // Строка Excel 502; реагенты: RecipeData.lua.
    {
        profession: "firstaid",
        name_eng: "Anti-Venom",
        name_ru: "Противоядие",
        id: 6452,
        spell_id: 7934,
        required_skill: 80,
        orange_end: 80,
        yellow_end: 115,
        green_end: 150,
        gray_at: 150,
        materials: {
            "1475": 1, // 1 × Малая ядовитая железа / Small Venom Sac
        },
        output_quantity: 3,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Wetlands", "Darnassus", "Dun Morogh", "Zephras Isle", "Ironforge", "Teldrassil", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Болотина", "Дарнасс", "Дун Морог", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Тирисфальские леса"],
    },
    // Строка Excel 503; реагенты: RecipeData.lua.
    {
        profession: "firstaid",
        name_eng: "Wool Bandage",
        name_ru: "Шерстяные бинты",
        id: 3530,
        spell_id: 3277,
        required_skill: 80,
        orange_end: 80,
        yellow_end: 115,
        green_end: 150,
        gray_at: 150,
        materials: {
            "2592": 1, // 1 × Шерсть / Wool Cloth
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Teldrassil"],
        source_location_alliance_ru: ["Тельдрассил"],
        source_location_horde_eng: ["Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Оргриммар", "Подгород"],
    },
    // Строка Excel 504; реагенты: RecipeData.lua.
    {
        profession: "firstaid",
        name_eng: "Simple Poultice",
        name_ru: "Простой компресс",
        id: 255716,
        spell_id: 1259342,
        required_skill: 90,
        orange_end: 90,
        yellow_end: 125,
        green_end: 160,
        gray_at: 160,
        materials: {
            "3174": 1, // 1 × Паучья лимфа / Spider Ichor
            "2678": 1, // 1 × Пряные травы / Mild Spices
            "2723": 1, // 1 × Бутылка "Даларан нуар" / Bottle of Dalaran Noir
        },
        output_quantity: 3,
        source: "Teacher",
        source_location_alliance_eng: ["Teldrassil"],
        source_location_alliance_ru: ["Тельдрассил"],
        source_location_horde_eng: ["Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Оргриммар", "Подгород"],
    },
    // Строка Excel 505; реагенты: RecipeData.lua.
    {
        profession: "firstaid",
        name_eng: "Healing Potion",
        name_ru: "Лечебное зелье",
        id: 929,
        spell_id: 1244433,
        required_skill: 110,
        orange_end: 135,
        yellow_end: 155,
        green_end: 175,
        gray_at: 175,
        materials: {
            "3372": 1, // 1 × Освинцованная колба / Leaded Vial
            "2692": 1, // 1 × Острые специи / Hot Spices
            "2453": 1, // 1 × Синячник / Bruiseweed
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Wetlands", "Darnassus", "Dun Morogh", "Zephras Isle", "Ironforge", "Teldrassil", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Болотина", "Дарнасс", "Дун Морог", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Тирисфальские леса"],
    },
    // Строка Excel 506; реагенты: RecipeData.lua.
    {
        profession: "firstaid",
        name_eng: "Heavy Wool Bandage",
        name_ru: "Плотные шерстяные бинты",
        id: 3531,
        spell_id: 3278,
        required_skill: 115,
        orange_end: 115,
        yellow_end: 150,
        green_end: 185,
        gray_at: 185,
        materials: {
            "2592": 2, // 2 × Шерсть / Wool Cloth
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Alterac Mountains", "Wetlands", "Darnassus", "Dun Morogh", "Zephras Isle", "Ironforge", "Teldrassil", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Альтеракские горы", "Болотина", "Дарнасс", "Дун Морог", "Остров Зефрис", "Стальгорн", "Тельдрассил", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Durotar", "Mulgore", "Orgrimmar", "Zephras Isle", "Undercity", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Дуротар", "Мулгор", "Оргриммар", "Остров Зефрис", "Подгород", "Тирисфальские леса"],
    },
    // Строка Excel 507; реагенты: RecipeData.lua.
    {
        profession: "firstaid",
        name_eng: "Woolen Tourniquet",
        name_ru: "Шерстяной жгут",
        id: 255720,
        spell_id: 1259347,
        required_skill: 120,
        orange_end: 120,
        yellow_end: 155,
        green_end: 190,
        gray_at: 190,
        materials: {
            "2592": 2, // 2 × Шерсть / Wool Cloth
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Teldrassil"],
        source_location_alliance_ru: ["Тельдрассил"],
        source_location_horde_eng: ["Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Оргриммар", "Подгород"],
    },
    // Строка Excel 508; реагенты: RecipeData.lua.
    {
        profession: "firstaid",
        name_eng: "Silk Bandage",
        name_ru: "Шелковые бинты",
        id: 6450,
        spell_id: 7928,
        required_skill: 150,
        orange_end: 150,
        yellow_end: 180,
        green_end: 210,
        gray_at: 210,
        materials: {
            "4306": 1, // 1 × Шелковый материал / Silk Cloth
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Teldrassil"],
        source_location_alliance_ru: ["Тельдрассил"],
        source_location_horde_eng: ["Orgrimmar", "Undercity"],
        source_location_horde_ru: ["Оргриммар", "Подгород"],
    },
    // Строка Excel 509; реагенты: RecipeData.lua.
    {
        profession: "firstaid",
        name_eng: "Heavy Silk Bandage",
        name_ru: "Плотные шелковые бинты",
        id: 6451,
        spell_id: 7929,
        required_skill: 180,
        orange_end: 180,
        yellow_end: 210,
        green_end: 240,
        gray_at: 240,
        materials: {
            "4306": 2, // 2 × Шелковый материал / Silk Cloth
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Arathi Highlands"],
        source_location_alliance_ru: ["Нагорье Арати"],
        source_location_horde_eng: ["Dustwallow Marsh"],
        source_location_horde_ru: ["Пылевые топи"],
    },
    // Строка Excel 510; реагенты: RecipeData.lua.
    {
        profession: "firstaid",
        name_eng: "Mageweave Bandage",
        name_ru: "Бинты из магической ткани",
        id: 8544,
        spell_id: 10840,
        required_skill: 210,
        orange_end: 210,
        yellow_end: 240,
        green_end: 270,
        gray_at: 270,
        materials: {
            "4338": 1, // 1 × Магическая ткань / Mageweave Cloth
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Arathi Highlands"],
        source_location_alliance_ru: ["Нагорье Арати"],
        source_location_horde_eng: ["Dustwallow Marsh"],
        source_location_horde_ru: ["Пылевые топи"],
    },
    // tailoring
    // Строка Excel 511; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "White Linen Shirt",
        name_ru: "Белая льняная рубашка",
        id: 2576,
        spell_id: 2393,
        required_skill: 1,
        orange_end: 35,
        yellow_end: 47,
        green_end: 60,
        gray_at: 60,
        materials: {
            "2996": 1, // 1 × Рулон льняной ткани / Bolt of Linen Cloth
            "2320": 1, // 1 × Грубая нить / Coarse Thread
            "2324": 1, // 1 × Отбеливатель / Bleach
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Стальгорн", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 512; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Brown Linen Shirt",
        name_ru: "Коричневая льняная рубашка",
        id: 4344,
        spell_id: 3915,
        required_skill: 1,
        orange_end: 35,
        yellow_end: 47,
        green_end: 60,
        gray_at: 60,
        materials: {
            "2996": 1, // 1 × Рулон льняной ткани / Bolt of Linen Cloth
            "2320": 1, // 1 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Darnassus", "Zephras Isle", "Dustwallow Marsh", "Silverpine Forest", "Ironforge", "Stranglethorn Vale", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Дарнасс", "Остров Зефрис", "Пылевые топи", "Серебряный бор", "Стальгорн", "Тернистая долина", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "Hillsbrad Foothills", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Предгорья Хилсбрада", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 513; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Linen Bag",
        name_ru: "Льняная сумка",
        id: 4238,
        spell_id: 3755,
        required_skill: 1,
        orange_end: 30,
        yellow_end: 47,
        green_end: 65,
        gray_at: 65,
        materials: {
            "2996": 3, // 3 × Рулон льняной ткани / Bolt of Linen Cloth
            "2320": 3, // 3 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Orgrimmar"],
        source_location_horde_ru: ["Оргриммар"],
    },
    // Строка Excel 514; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Linen Cloak",
        name_ru: "Льняной плащ",
        id: 2570,
        spell_id: 2387,
        required_skill: 1,
        orange_end: 35,
        yellow_end: 47,
        green_end: 60,
        gray_at: 60,
        materials: {
            "2996": 1, // 1 × Рулон льняной ткани / Bolt of Linen Cloth
            "2320": 1, // 1 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Darnassus", "Zephras Isle", "Dustwallow Marsh", "Silverpine Forest", "Ironforge", "Stranglethorn Vale", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Дарнасс", "Остров Зефрис", "Пылевые топи", "Серебряный бор", "Стальгорн", "Тернистая долина", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "Hillsbrad Foothills", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Предгорья Хилсбрада", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 515; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Simple Linen Pants",
        name_ru: "Простые льняные штаны",
        id: 10045,
        spell_id: 12044,
        required_skill: 1,
        orange_end: 40,
        yellow_end: 50,
        green_end: 60,
        gray_at: 60,
        materials: {
            "2996": 1, // 1 × Рулон льняной ткани / Bolt of Linen Cloth
            "2320": 1, // 1 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Darnassus", "Zephras Isle", "Dustwallow Marsh", "Silverpine Forest", "Ironforge", "Stranglethorn Vale", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Дарнасс", "Остров Зефрис", "Пылевые топи", "Серебряный бор", "Стальгорн", "Тернистая долина", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "Hillsbrad Foothills", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Предгорья Хилсбрада", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 516; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Bolt of Linen Cloth",
        name_ru: "Рулон льняной ткани",
        id: 2996,
        spell_id: 2963,
        required_skill: 1,
        orange_end: 25,
        yellow_end: 37,
        green_end: 50,
        gray_at: 50,
        materials: {
            "2589": 2, // 2 × Льняной материал / Linen Cloth
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Darnassus", "Zephras Isle", "Dustwallow Marsh", "Silverpine Forest", "Ironforge", "Stranglethorn Vale", "Darkshore", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Дарнасс", "Остров Зефрис", "Пылевые топи", "Серебряный бор", "Стальгорн", "Тернистая долина", "Тёмные берега", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "Hillsbrad Foothills", "The Barrens", "Stranglethorn Vale", "Tirisfal Glades"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Предгорья Хилсбрада", "Степи", "Тернистая долина", "Тирисфальские леса"],
    },
    // Строка Excel 517; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "tailoring",
        name_eng: "Linen Reagent Bag",
        name_ru: "Льняная сумка с реагентами",
        id: 253664,
        spell_id: 1257013,
        required_skill: 5,
        orange_end: 30,
        yellow_end: 47,
        green_end: 65,
        gray_at: 65,
        materials: {
            "2996": 6, // 6 × Рулон льняной ткани / Bolt of Linen Cloth
            "2320": 6, // 6 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Alterac Mountains", "Wetlands", "Darnassus", "Dun Morogh", "Redridge Mountains", "Riverglades", "Loch Modan", "Moonglade", "Zephras Isle", "Ironforge", "Duskwood", "Tanaris", "Stranglethorn Vale", "Darkshore", "Feralas", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Болотина", "Дарнасс", "Дун Морог", "Красногорье", "Лесоречье", "Лок Модан", "Лунная поляна", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Танарис", "Тернистая долина", "Тёмные берега", "Фералас", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Redridge Mountains", "Riverglades", "Moonglade", "Arathi Highlands", "Orgrimmar", "Zephras Isle", "Undercity", "Hillsbrad Foothills", "Dustwallow Marsh", "Silverpine Forest", "The Barrens", "Tanaris", "Stranglethorn Vale"],
        source_location_horde_ru: ["Громовой Утёс", "Красногорье", "Лесоречье", "Лунная поляна", "Нагорье Арати", "Оргриммар", "Остров Зефрис", "Подгород", "Предгорья Хилсбрада", "Пылевые топи", "Серебряный бор", "Степи", "Танарис", "Тернистая долина"],
    },
    // Строка Excel 518; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Brown Linen Vest",
        name_ru: "Коричневый льняной жилет",
        id: 2568,
        spell_id: 2385,
        required_skill: 10,
        orange_end: 45,
        yellow_end: 57,
        green_end: 70,
        gray_at: 70,
        materials: {
            "2996": 1, // 1 × Рулон льняной ткани / Bolt of Linen Cloth
            "2320": 1, // 1 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Стальгорн", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 519; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Linen Belt",
        name_ru: "Льняной пояс",
        id: 7026,
        spell_id: 8776,
        required_skill: 15,
        orange_end: 50,
        yellow_end: 67,
        green_end: 85,
        gray_at: 85,
        materials: {
            "2996": 1, // 1 × Рулон льняной ткани / Bolt of Linen Cloth
            "2320": 1, // 1 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Orgrimmar"],
        source_location_horde_ru: ["Оргриммар"],
    },
    // Строка Excel 520; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Faction Banner",
        name_ru: "Знамя фракции",
        id: 279972,
        spell_id: 1229504,
        required_skill: 20,
        orange_end: 20,
        yellow_end: 22,
        green_end: 25,
        gray_at: 25,
        materials: {
            "2996": 1, // 1 × Рулон льняной ткани / Bolt of Linen Cloth
            "2320": 1, // 1 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Стальгорн", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 521; реагенты: RecipeData.lua.
    // Вариант знамени Альянса: ID предмета сохранён из Excel, spell_id уточнён по Wowhead.
    {
        profession: "tailoring",
        name_eng: "Faction Banner",
        name_ru: "Знамя фракции",
        id: 279973,
        spell_id: 1263425,
        required_skill: 20,
        orange_end: 20,
        yellow_end: 22,
        green_end: 25,
        gray_at: 25,
        materials: {
            "2996": 1, // 1 × Рулон льняной ткани / Bolt of Linen Cloth
            "2320": 1, // 1 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Стальгорн", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 522; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Simple Linen Boots",
        name_ru: "Простые льняные сапоги",
        id: 10046,
        spell_id: 12045,
        required_skill: 20,
        orange_end: 50,
        yellow_end: 67,
        green_end: 85,
        gray_at: 85,
        materials: {
            "2996": 2, // 2 × Рулон льняной ткани / Bolt of Linen Cloth
            "2318": 1, // 1 × Тонкая кожа / Light Leather
            "2320": 1, // 1 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Стальгорн", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 523; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "White Linen Robe",
        name_ru: "Белое льняное одеяние",
        id: 6241,
        spell_id: 7624,
        required_skill: 25,
        orange_end: 50,
        yellow_end: 67,
        green_end: 85,
        gray_at: 85,
        materials: {
            "2996": 3, // 3 × Рулон льняной ткани / Bolt of Linen Cloth
            "2320": 1, // 1 × Грубая нить / Coarse Thread
            "2324": 1, // 1 × Отбеливатель / Bleach
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Orgrimmar"],
        source_location_horde_ru: ["Оргриммар"],
    },
    // Строка Excel 524; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Brown Linen Robe",
        name_ru: "Коричневое льняное одеяние",
        id: 6238,
        spell_id: 7623,
        required_skill: 25,
        orange_end: 50,
        yellow_end: 67,
        green_end: 85,
        gray_at: 85,
        materials: {
            "2996": 3, // 3 × Рулон льняной ткани / Bolt of Linen Cloth
            "2320": 1, // 1 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Стальгорн", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 525; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Brown Linen Pants",
        name_ru: "Коричневые льняные штаны",
        id: 4343,
        spell_id: 3914,
        required_skill: 25,
        orange_end: 50,
        yellow_end: 67,
        green_end: 85,
        gray_at: 85,
        materials: {
            "2996": 2, // 2 × Рулон льняной ткани / Bolt of Linen Cloth
            "2320": 1, // 1 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Orgrimmar"],
        source_location_horde_ru: ["Оргриммар"],
    },
    // Строка Excel 526; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Red Linen Shirt",
        name_ru: "Красная льняная рубашка",
        id: 2575,
        spell_id: 2392,
        required_skill: 25,
        orange_end: 50,
        yellow_end: 67,
        green_end: 85,
        gray_at: 85,
        materials: {
            "2996": 2, // 2 × Рулон льняной ткани / Bolt of Linen Cloth
            "2320": 1, // 1 × Грубая нить / Coarse Thread
            "2604": 1, // 1 × Красная краска / Red Dye
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Стальгорн", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 527; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Simple Dress",
        name_ru: "Простое платье",
        id: 6786,
        spell_id: 8465,
        required_skill: 25,
        orange_end: 50,
        yellow_end: 67,
        green_end: 85,
        gray_at: 85,
        materials: {
            "2996": 2, // 2 × Рулон льняной ткани / Bolt of Linen Cloth
            "2320": 1, // 1 × Грубая нить / Coarse Thread
            "6260": 1, // 1 × Синяя краска / Blue Dye
            "2324": 1, // 1 × Отбеливатель / Bleach
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Стальгорн", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 528; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Blue Linen Shirt",
        name_ru: "Синяя льняная рубашка",
        id: 2577,
        spell_id: 2394,
        required_skill: 25,
        orange_end: 50,
        yellow_end: 67,
        green_end: 85,
        gray_at: 85,
        materials: {
            "2996": 2, // 2 × Рулон льняной ткани / Bolt of Linen Cloth
            "2320": 1, // 1 × Грубая нить / Coarse Thread
            "6260": 1, // 1 × Синяя краска / Blue Dye
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Стальгорн", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 529; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Heavy Linen Gloves",
        name_ru: "Тяжелые льняные перчатки",
        id: 4307,
        spell_id: 3840,
        required_skill: 25,
        orange_end: 50,
        yellow_end: 67,
        green_end: 85,
        gray_at: 85,
        materials: {
            "2996": 2, // 2 × Рулон льняной ткани / Bolt of Linen Cloth
            "2320": 1, // 1 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Orgrimmar"],
        source_location_horde_ru: ["Оргриммар"],
    },
    // Строка Excel 530; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Green Linen Bracers",
        name_ru: "Зеленые льняные наручи",
        id: 4308,
        spell_id: 3841,
        required_skill: 35,
        orange_end: 60,
        yellow_end: 77,
        green_end: 95,
        gray_at: 95,
        materials: {
            "2996": 3, // 3 × Рулон льняной ткани / Bolt of Linen Cloth
            "2320": 2, // 2 × Грубая нить / Coarse Thread
            "2605": 1, // 1 × Зеленая краска / Green Dye
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Orgrimmar"],
        source_location_horde_ru: ["Оргриммар"],
    },
    // Строка Excel 531; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Novice Ardent's Sash",
        name_ru: "Кушак начинающего ревнителя",
        id: 253887,
        spell_id: 1257369,
        required_skill: 35,
        orange_end: 55,
        yellow_end: 55,
        green_end: 55,
        gray_at: 55,
        materials: {
            "2996": 12, // 12 × Рулон льняной ткани / Bolt of Linen Cloth
            "2321": 2, // 2 × Тонкая нить / Fine Thread
            "118": 2, // 2 × Слабое лечебное зелье / Minor Healing Potion
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Orgrimmar"],
        source_location_horde_ru: ["Оргриммар"],
    },
    // Строка Excel 532; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Novice Arcanist's Sash",
        name_ru: "Кушак начинающего чародея",
        id: 253885,
        spell_id: 1257368,
        required_skill: 35,
        orange_end: 55,
        yellow_end: 55,
        green_end: 55,
        gray_at: 55,
        materials: {
            "2996": 8, // 8 × Рулон льняной ткани / Bolt of Linen Cloth
            "2321": 2, // 2 × Тонкая нить / Fine Thread
            "2455": 2, // 2 × Слабое зелье маны / Minor Mana Potion
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Стальгорн", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 533; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Blue Linen Vest",
        name_ru: "Синий льняной жилет",
        id: 6240,
        spell_id: 7630,
        required_skill: 35,
        orange_end: 60,
        yellow_end: 77,
        green_end: 95,
        gray_at: 95,
        materials: {
            "2996": 3, // 3 × Рулон льняной ткани / Bolt of Linen Cloth
            "2320": 1, // 1 × Грубая нить / Coarse Thread
            "6260": 1, // 1 × Синяя краска / Blue Dye
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Darkshore", "Elwynn Forest"],
        source_location_alliance_ru: ["Тёмные берега", "Элвиннский лес"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens", "Tirisfal Glades"],
        source_location_horde_ru: ["Оргриммар", "Степи", "Тирисфальские леса"],
    },
    // Строка Excel 534; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Reinforced Linen Cape",
        name_ru: "Усиленная льняная накидка",
        id: 2580,
        spell_id: 2397,
        required_skill: 35,
        orange_end: 60,
        yellow_end: 77,
        green_end: 95,
        gray_at: 95,
        materials: {
            "2996": 2, // 2 × Рулон льняной ткани / Bolt of Linen Cloth
            "2320": 3, // 3 × Грубая нить / Coarse Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Orgrimmar"],
        source_location_horde_ru: ["Оргриммар"],
    },
    // Строка Excel 535; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Barbaric Linen Vest",
        name_ru: "Варварский льняной жилет",
        id: 2578,
        spell_id: 2395,
        required_skill: 40,
        orange_end: 65,
        yellow_end: 82,
        green_end: 100,
        gray_at: 100,
        materials: {
            "2996": 4, // 4 × Рулон льняной ткани / Bolt of Linen Cloth
            "2318": 1, // 1 × Тонкая кожа / Light Leather
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Orgrimmar"],
        source_location_horde_ru: ["Оргриммар"],
    },
    // Строка Excel 536; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Green Linen Shirt",
        name_ru: "Зеленая льняная рубашка",
        id: 2579,
        spell_id: 2396,
        required_skill: 40,
        orange_end: 65,
        yellow_end: 82,
        green_end: 100,
        gray_at: 100,
        materials: {
            "2996": 3, // 3 × Рулон льняной ткани / Bolt of Linen Cloth
            "2321": 1, // 1 × Тонкая нить / Fine Thread
            "2605": 1, // 1 × Зеленая краска / Green Dye
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Стальгорн", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 537; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Linen Boots",
        name_ru: "Льняные сапоги",
        id: 2569,
        spell_id: 2386,
        required_skill: 40,
        orange_end: 65,
        yellow_end: 82,
        green_end: 100,
        gray_at: 100,
        materials: {
            "2996": 3, // 3 × Рулон льняной ткани / Bolt of Linen Cloth
            "2320": 1, // 1 × Грубая нить / Coarse Thread
            "2318": 1, // 1 × Тонкая кожа / Light Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Стальгорн", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 538; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Blue Linen Robe",
        name_ru: "Синее льняное одеяние",
        id: 6242,
        spell_id: 7633,
        required_skill: 45,
        orange_end: 70,
        yellow_end: 87,
        green_end: 105,
        gray_at: 105,
        materials: {
            "2996": 4, // 4 × Рулон льняной ткани / Bolt of Linen Cloth
            "2320": 2, // 2 × Грубая нить / Coarse Thread
            "6260": 2, // 2 × Синяя краска / Blue Dye
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Darnassus", "The Barrens", "Elwynn Forest"],
        source_location_alliance_ru: ["Дарнасс", "Степи", "Элвиннский лес"],
        source_location_horde_eng: ["Silverpine Forest", "The Barrens"],
        source_location_horde_ru: ["Серебряный бор", "Степи"],
    },
    // Строка Excel 539; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Handstitched Linen Britches",
        name_ru: "Сшитые вручную льняные брюки",
        id: 4309,
        spell_id: 3842,
        required_skill: 45,
        orange_end: 70,
        yellow_end: 87,
        green_end: 105,
        gray_at: 105,
        materials: {
            "2996": 4, // 4 × Рулон льняной ткани / Bolt of Linen Cloth
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Штормград", "Элвиннский лес"],
        source_location_horde_eng: ["Orgrimmar"],
        source_location_horde_ru: ["Оргриммар"],
    },
    // Строка Excel 540; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Red Linen Bag",
        name_ru: "Красная льняная сумка",
        id: 5762,
        spell_id: 6686,
        required_skill: 50,
        orange_end: 75,
        yellow_end: 92,
        green_end: 110,
        gray_at: 110,
        materials: {
            "2996": 4, // 4 × Рулон льняной ткани / Bolt of Linen Cloth
            "2321": 1, // 1 × Тонкая нить / Fine Thread
            "2604": 1, // 1 × Красная краска / Red Dye
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Westfall", "Darkshore"],
        source_location_alliance_ru: ["Западный Край", "Тёмные берега"],
        source_location_horde_eng: ["Thunder Bluff", "Silverpine Forest"],
        source_location_horde_ru: ["Громовой Утёс", "Серебряный бор"],
    },
    // Строка Excel 541; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Simple Kilt",
        name_ru: "Простой килт",
        id: 10047,
        spell_id: 12046,
        required_skill: 50,
        orange_end: 75,
        yellow_end: 92,
        green_end: 110,
        gray_at: 110,
        materials: {
            "2996": 4, // 4 × Рулон льняной ткани / Bolt of Linen Cloth
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Стальгорн", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 542; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Woolen Bag",
        name_ru: "Шерстяная сумка",
        id: 4240,
        spell_id: 3757,
        required_skill: 50,
        orange_end: 75,
        yellow_end: 92,
        green_end: 110,
        gray_at: 110,
        materials: {
            "2997": 3, // 3 × Рулон шерсти / Bolt of Woolen Cloth
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle", "Ironforge"],
        source_location_alliance_ru: ["Остров Зефрис", "Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "Zephras Isle"],
        source_location_horde_ru: ["Оргриммар", "Остров Зефрис"],
    },
    // Строка Excel 543; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Soft-soled Linen Boots",
        name_ru: "Льняные сапоги с мягкой подошвой",
        id: 4312,
        spell_id: 3845,
        required_skill: 55,
        orange_end: 80,
        yellow_end: 97,
        green_end: 115,
        gray_at: 115,
        materials: {
            "2996": 5, // 5 × Рулон льняной ткани / Bolt of Linen Cloth
            "2318": 2, // 2 × Тонкая кожа / Light Leather
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Степи"],
    },
    // Строка Excel 544; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Bolt of Woolen Cloth",
        name_ru: "Рулон шерсти",
        id: 2997,
        spell_id: 2964,
        required_skill: 55,
        orange_end: 70,
        yellow_end: 77,
        green_end: 85,
        gray_at: 85,
        materials: {
            "2592": 3, // 3 × Шерсть / Wool Cloth
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Стальгорн", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 545; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Woolen Cape",
        name_ru: "Шерстяная накидка",
        id: 2584,
        spell_id: 2402,
        required_skill: 55,
        orange_end: 80,
        yellow_end: 97,
        green_end: 115,
        gray_at: 115,
        materials: {
            "2997": 1, // 1 × Рулон шерсти / Bolt of Woolen Cloth
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge", "Stormwind", "Elwynn Forest"],
        source_location_alliance_ru: ["Стальгорн", "Штормград", "Элвиннский лес"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 546; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Green Woolen Vest",
        name_ru: "Зеленый шерстяной жилет",
        id: 2582,
        spell_id: 2399,
        required_skill: 60,
        orange_end: 85,
        yellow_end: 102,
        green_end: 120,
        gray_at: 120,
        materials: {
            "2997": 2, // 2 × Рулон шерсти / Bolt of Woolen Cloth
            "2321": 2, // 2 × Тонкая нить / Fine Thread
            "2605": 1, // 1 × Зеленая краска / Green Dye
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Степи"],
    },
    // Строка Excel 547; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Heavy Woolen Gloves",
        name_ru: "Тяжелые шерстяные перчатки",
        id: 4310,
        spell_id: 3843,
        required_skill: 60,
        orange_end: 85,
        yellow_end: 102,
        green_end: 120,
        gray_at: 120,
        materials: {
            "2997": 3, // 3 × Рулон шерсти / Bolt of Woolen Cloth
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Степи"],
    },
    // Строка Excel 548; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Pearl-clasped Cloak",
        name_ru: "Плащ с перламутровыми застежками",
        id: 5542,
        spell_id: 6521,
        required_skill: 70,
        orange_end: 95,
        yellow_end: 112,
        green_end: 130,
        gray_at: 130,
        materials: {
            "2997": 3, // 3 × Рулон шерсти / Bolt of Woolen Cloth
            "2321": 2, // 2 × Тонкая нить / Fine Thread
            "5498": 1, // 1 × Маленькая блестящая жемчужина / Small Lustrous Pearl
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Степи"],
    },
    // Строка Excel 549; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "tailoring",
        name_eng: "Woolen Reagent Bag",
        name_ru: "Шерстяная сумка с реагентами",
        id: 253667,
        spell_id: 1257017,
        required_skill: 70,
        orange_end: 75,
        yellow_end: 92,
        green_end: 110,
        gray_at: 110,
        materials: {
            "2997": 3, // 3 × Рулон шерсти / Bolt of Woolen Cloth
            "2321": 1, // 1 × Тонкая нить / Fine Thread
            "249409": 1, // 1 × Небесно-голубая краска / Cerulean Dye
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Alterac Mountains", "Wetlands", "Darnassus", "Dun Morogh", "Redridge Mountains", "Riverglades", "Loch Modan", "Moonglade", "Zephras Isle", "Ironforge", "Duskwood", "Tanaris", "Stranglethorn Vale", "Darkshore", "Feralas", "Stormwind"],
        source_location_alliance_ru: ["Альтеракские горы", "Болотина", "Дарнасс", "Дун Морог", "Красногорье", "Лесоречье", "Лок Модан", "Лунная поляна", "Остров Зефрис", "Стальгорн", "Сумеречный лес", "Танарис", "Тернистая долина", "Тёмные берега", "Фералас", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Redridge Mountains", "Riverglades", "Moonglade", "Arathi Highlands", "Orgrimmar", "Zephras Isle", "Undercity", "Hillsbrad Foothills", "Dustwallow Marsh", "Silverpine Forest", "The Barrens", "Tanaris", "Stranglethorn Vale"],
        source_location_horde_ru: ["Громовой Утёс", "Красногорье", "Лесоречье", "Лунная поляна", "Нагорье Арати", "Оргриммар", "Остров Зефрис", "Подгород", "Предгорья Хилсбрада", "Пылевые топи", "Серебряный бор", "Степи", "Танарис", "Тернистая долина"],
    },
    // Строка Excel 550; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Woolen Boots",
        name_ru: "Шерстяные сапоги",
        id: 2583,
        spell_id: 2401,
        required_skill: 70,
        orange_end: 95,
        yellow_end: 112,
        green_end: 130,
        gray_at: 130,
        materials: {
            "2997": 4, // 4 × Рулон шерсти / Bolt of Woolen Cloth
            "2321": 2, // 2 × Тонкая нить / Fine Thread
            "2318": 2, // 2 × Тонкая кожа / Light Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Степи"],
    },
    // Строка Excel 551; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Blue Overalls",
        name_ru: "Синий комбинезон",
        id: 6263,
        spell_id: 7639,
        required_skill: 75,
        orange_end: 100,
        yellow_end: 117,
        green_end: 135,
        gray_at: 135,
        materials: {
            "2997": 4, // 4 × Рулон шерсти / Bolt of Woolen Cloth
            "2321": 2, // 2 × Тонкая нить / Fine Thread
            "6260": 2, // 2 × Синяя краска / Blue Dye
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Westfall", "Stormwind"],
        source_location_alliance_ru: ["Западный Край", "Штормград"],
        source_location_horde_eng: ["Orgrimmar", "Hillsbrad Foothills", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Предгорья Хилсбрада", "Степи"],
    },
    // Строка Excel 552; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Gray Woolen Shirt",
        name_ru: "Серая шерстяная рубашка",
        id: 2587,
        spell_id: 2406,
        required_skill: 80,
        orange_end: 90,
        yellow_end: 100,
        green_end: 110,
        gray_at: 110,
        materials: {
            "2997": 2, // 2 × Рулон шерсти / Bolt of Woolen Cloth
            "2321": 1, // 1 × Тонкая нить / Fine Thread
            "4340": 1, // 1 × Серая краска / Gray Dye
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Степи"],
    },
    // Строка Excel 553; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "White Woolen Dress",
        name_ru: "Белое шерстяное платье",
        id: 6787,
        spell_id: 8467,
        required_skill: 85,
        orange_end: 110,
        yellow_end: 127,
        green_end: 145,
        gray_at: 145,
        materials: {
            "2997": 3, // 3 × Рулон шерсти / Bolt of Woolen Cloth
            "2324": 4, // 4 × Отбеливатель / Bleach
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Степи"],
    },
    // Строка Excel 554; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Double-stitched Woolen Shoulders",
        name_ru: "Дважды прошитые шерстяные наплечники",
        id: 4314,
        spell_id: 3848,
        required_skill: 85,
        orange_end: 110,
        yellow_end: 127,
        green_end: 145,
        gray_at: 145,
        materials: {
            "2997": 3, // 3 × Рулон шерсти / Bolt of Woolen Cloth
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle", "Ironforge"],
        source_location_alliance_ru: ["Остров Зефрис", "Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "Zephras Isle"],
        source_location_horde_ru: ["Оргриммар", "Остров Зефрис"],
    },
    // Строка Excel 555; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Stylish Red Shirt",
        name_ru: "Стильная красная рубашка",
        id: 4330,
        spell_id: 3866,
        required_skill: 85,
        orange_end: 110,
        yellow_end: 127,
        green_end: 145,
        gray_at: 145,
        materials: {
            "2997": 3, // 3 × Рулон шерсти / Bolt of Woolen Cloth
            "2604": 2, // 2 × Красная краска / Red Dye
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Степи"],
    },
    // Строка Excel 556; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Heavy Woolen Pants",
        name_ru: "Тяжелые шерстяные штаны",
        id: 4316,
        spell_id: 3850,
        required_skill: 85,
        orange_end: 110,
        yellow_end: 127,
        green_end: 145,
        gray_at: 145,
        materials: {
            "2997": 5, // 5 × Рулон шерсти / Bolt of Woolen Cloth
            "2321": 4, // 4 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Степи"],
    },
    // Строка Excel 557; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "tailoring",
        name_eng: "Greater Adept's Robe",
        name_ru: "Большее одеяние Адепта",
        id: 6264,
        spell_id: 7643,
        required_skill: 90,
        orange_end: 115,
        yellow_end: 132,
        green_end: 150,
        gray_at: 150,
        materials: {
            "2997": 5, // 5 × Рулон шерсти / Bolt of Woolen Cloth
            "2321": 3, // 3 × Тонкая нить / Fine Thread
            "2604": 3, // 3 × Красная краска / Red Dye
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Wetlands", "Darnassus", "Loch Modan", "The Barrens", "Duskwood"],
        source_location_alliance_ru: ["Болотина", "Дарнасс", "Лок Модан", "Степи", "Сумеречный лес"],
        source_location_horde_eng: ["Undercity", "The Barrens"],
        source_location_horde_ru: ["Подгород", "Степи"],
    },
    // Строка Excel 558; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Red Woolen Bag",
        name_ru: "Красная шерстяная сумка",
        id: 5763,
        spell_id: 6688,
        required_skill: 90,
        orange_end: 115,
        yellow_end: 132,
        green_end: 150,
        gray_at: 150,
        materials: {
            "2997": 4, // 4 × Рулон шерсти / Bolt of Woolen Cloth
            "2604": 1, // 1 × Красная краска / Red Dye
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Wetlands", "Redridge Mountains", "Loch Modan", "Hillsbrad Foothills", "The Barrens", "Darkshore"],
        source_location_alliance_ru: ["Болотина", "Красногорье", "Лок Модан", "Предгорья Хилсбрада", "Степи", "Тёмные берега"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Undercity", "Hillsbrad Foothills", "The Barrens"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Подгород", "Предгорья Хилсбрада", "Степи"],
    },
    // Строка Excel 559; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Bolt of Silk Cloth",
        name_ru: "Рулон шелка",
        id: 4305,
        spell_id: 3839,
        required_skill: 100,
        orange_end: 110,
        yellow_end: 115,
        green_end: 120,
        gray_at: 120,
        materials: {
            "4306": 4, // 4 × Шелковый материал / Silk Cloth
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Степи"],
    },
    // Строка Excel 560; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Spidersilk Boots",
        name_ru: "Сапоги из паучьего шелка",
        id: 4320,
        spell_id: 3855,
        required_skill: 100,
        orange_end: 125,
        yellow_end: 142,
        green_end: 160,
        gray_at: 160,
        materials: {
            "4305": 2, // 2 × Рулон шелка / Bolt of Silk Cloth
            "2319": 4, // 4 × Жесткая кожа / Medium Leather
            "3182": 4, // 4 × Паутина / Spider's Silk
            "5500": 1, // 1 × Радужная жемчужина / Iridescent Pearl
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Степи"],
    },
    // Строка Excel 561; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Gloves of Meditation",
        name_ru: "Перчатки Медитации",
        id: 4318,
        spell_id: 3852,
        required_skill: 105,
        orange_end: 125,
        yellow_end: 140,
        green_end: 155,
        gray_at: 155,
        materials: {
            "2997": 4, // 4 × Рулон шерсти / Bolt of Woolen Cloth
            "2321": 3, // 3 × Тонкая нить / Fine Thread
            "3383": 1, // 1 × Эликсир мудрости / Elixir of Wisdom
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Степи"],
    },
    // Строка Excel 562; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Lesser Wizard's Robe",
        name_ru: "Простое одеяние волшебника",
        id: 5766,
        spell_id: 6690,
        required_skill: 110,
        orange_end: 130,
        yellow_end: 145,
        green_end: 160,
        gray_at: 160,
        materials: {
            "4305": 2, // 2 × Рулон шелка / Bolt of Silk Cloth
            "2321": 2, // 2 × Тонкая нить / Fine Thread
            "3182": 2, // 2 × Паутина / Spider's Silk
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Степи"],
    },
    // Строка Excel 563; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "tailoring",
        name_eng: "Bright Yellow Shirt",
        name_ru: "Ярко-желтая рубашка",
        id: 4332,
        spell_id: 3869,
        required_skill: 110,
        orange_end: 120,
        yellow_end: 125,
        green_end: 130,
        gray_at: 130,
        materials: {
            "4305": 1, // 1 × Рулон шелка / Bolt of Silk Cloth
            "4341": 1, // 1 × Желтая краска / Yellow Dye
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Duskwood"],
        source_location_alliance_ru: ["Сумеречный лес"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 564; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Azure Silk Pants",
        name_ru: "Лазурные шелковые штаны",
        id: 7046,
        spell_id: 8758,
        required_skill: 115,
        orange_end: 135,
        yellow_end: 150,
        green_end: 165,
        gray_at: 165,
        materials: {
            "4305": 4, // 4 × Рулон шелка / Bolt of Silk Cloth
            "6260": 2, // 2 × Синяя краска / Blue Dye
            "2321": 3, // 3 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Степи"],
    },
    // Строка Excel 565; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "tailoring",
        name_eng: "Azure Silk Gloves",
        name_ru: "Лазурные шелковые перчатки",
        id: 4319,
        spell_id: 3854,
        required_skill: 120,
        orange_end: 140,
        yellow_end: 155,
        green_end: 170,
        gray_at: 170,
        materials: {
            "4305": 3, // 3 × Рулон шелка / Bolt of Silk Cloth
            "4234": 2, // 2 × Толстая кожа / Heavy Leather
            "6260": 2, // 2 × Синяя краска / Blue Dye
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Wetlands"],
        source_location_alliance_ru: ["Болотина"],
        source_location_horde_eng: ["Desolace"],
        source_location_horde_ru: ["Пустоши"],
    },
    // Строка Excel 566; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Azure Silk Hood",
        name_ru: "Лазурный шелковый капюшон",
        id: 7048,
        spell_id: 8760,
        required_skill: 120,
        orange_end: 130,
        yellow_end: 135,
        green_end: 140,
        gray_at: 140,
        materials: {
            "4305": 2, // 2 × Рулон шелка / Bolt of Silk Cloth
            "6260": 2, // 2 × Синяя краска / Blue Dye
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Степи"],
    },
    // Строка Excel 567; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "tailoring",
        name_eng: "Dark Silk Shirt",
        name_ru: "Темная шелковая рубашка",
        id: 4333,
        spell_id: 3870,
        required_skill: 120,
        orange_end: 130,
        yellow_end: 135,
        green_end: 140,
        gray_at: 140,
        materials: {
            "4305": 2, // 2 × Рулон шелка / Bolt of Silk Cloth
            "4340": 2, // 2 × Серая краска / Gray Dye
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Desolace", "Duskwood"],
        source_location_alliance_ru: ["Пустоши", "Сумеречный лес"],
        source_location_horde_eng: ["Hillsbrad Foothills", "Desolace"],
        source_location_horde_ru: ["Предгорья Хилсбрада", "Пустоши"],
    },
    // Строка Excel 568; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "White Swashbuckler's Shirt",
        name_ru: "Белая рубашка Щитолома",
        id: 6795,
        spell_id: 8483,
        required_skill: 125,
        orange_end: 135,
        yellow_end: 140,
        green_end: 145,
        gray_at: 145,
        materials: {
            "4305": 3, // 3 × Рулон шелка / Bolt of Silk Cloth
            "2324": 2, // 2 × Отбеливатель / Bleach
            "4291": 1, // 1 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stormwind"],
        source_location_alliance_ru: ["Пылевые топи", "Штормград"],
        source_location_horde_eng: ["Undercity", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Подгород", "Предгорья Хилсбрада"],
    },
    // Строка Excel 569; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Azure Silk Vest",
        name_ru: "Лазурный шелковый жилет",
        id: 4324,
        spell_id: 3859,
        required_skill: 125,
        orange_end: 145,
        yellow_end: 160,
        green_end: 175,
        gray_at: 175,
        materials: {
            "4305": 5, // 5 × Рулон шелка / Bolt of Silk Cloth
            "6260": 4, // 4 × Синяя краска / Blue Dye
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Степи"],
    },
    // Строка Excel 570; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Small Silk Pack",
        name_ru: "Маленькая шелковая сумка",
        id: 4245,
        spell_id: 3813,
        required_skill: 125,
        orange_end: 145,
        yellow_end: 160,
        green_end: 175,
        gray_at: 175,
        materials: {
            "4305": 3, // 3 × Рулон шелка / Bolt of Silk Cloth
            "4234": 2, // 2 × Толстая кожа / Heavy Leather
            "2321": 3, // 3 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Степи"],
    },
    // Строка Excel 571; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Silk Headband",
        name_ru: "Шелковая головная повязка",
        id: 7050,
        spell_id: 8762,
        required_skill: 125,
        orange_end: 135,
        yellow_end: 140,
        green_end: 145,
        gray_at: 145,
        materials: {
            "4305": 3, // 3 × Рулон шелка / Bolt of Silk Cloth
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stormwind"],
        source_location_alliance_ru: ["Пылевые топи", "Штормград"],
        source_location_horde_eng: ["Undercity", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Подгород", "Предгорья Хилсбрада"],
    },
    // Строка Excel 572; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "tailoring",
        name_eng: "Enchanter's Cowl",
        name_ru: "Клобук волшебника",
        id: 4322,
        spell_id: 3857,
        required_skill: 130,
        orange_end: 150,
        yellow_end: 165,
        green_end: 180,
        gray_at: 180,
        materials: {
            "4305": 3, // 3 × Рулон шелка / Bolt of Silk Cloth
            "2321": 2, // 2 × Тонкая нить / Fine Thread
            "4337": 2, // 2 × Плотная паутина / Thick Spider's Silk
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Desolace", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Пустоши", "Тернистая долина"],
        source_location_horde_eng: ["Desolace", "Stranglethorn Vale"],
        source_location_horde_ru: ["Пустоши", "Тернистая долина"],
    },
    // Строка Excel 573; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Earthen Vest",
        name_ru: "Жилет Земли",
        id: 7051,
        spell_id: 8764,
        required_skill: 135,
        orange_end: 155,
        yellow_end: 170,
        green_end: 185,
        gray_at: 185,
        materials: {
            "4305": 3, // 3 × Рулон шелка / Bolt of Silk Cloth
            "7067": 1, // 1 × Первородная земля / Elemental Earth
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stormwind"],
        source_location_alliance_ru: ["Пылевые топи", "Штормград"],
        source_location_horde_eng: ["Undercity", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Подгород", "Предгорья Хилсбрада"],
    },
    // Строка Excel 574; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Formal White Shirt",
        name_ru: "Церемониальная белая рубашка",
        id: 4334,
        spell_id: 3871,
        required_skill: 135,
        orange_end: 145,
        yellow_end: 150,
        green_end: 155,
        gray_at: 155,
        materials: {
            "4305": 3, // 3 × Рулон шелка / Bolt of Silk Cloth
            "2324": 2, // 2 × Отбеливатель / Bleach
            "2321": 1, // 1 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stormwind"],
        source_location_alliance_ru: ["Пылевые топи", "Штормград"],
        source_location_horde_eng: ["Undercity", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Подгород", "Предгорья Хилсбрада"],
    },
    // Строка Excel 575; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Crimson Silk Belt",
        name_ru: "Багровый шелковый пояс",
        id: 7055,
        spell_id: 8772,
        required_skill: 140,
        orange_end: 160,
        yellow_end: 175,
        green_end: 190,
        gray_at: 190,
        materials: {
            "4305": 4, // 4 × Рулон шелка / Bolt of Silk Cloth
            "7071": 1, // 1 × Железная скоба / Iron Buckle
            "2604": 2, // 2 × Красная краска / Red Dye
            "4291": 1, // 1 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stormwind"],
        source_location_alliance_ru: ["Пылевые топи", "Штормград"],
        source_location_horde_eng: ["Undercity", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Подгород", "Предгорья Хилсбрада"],
    },
    // Строка Excel 576; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "White Wedding Dress",
        name_ru: "Белое свадебное платье",
        id: 10040,
        spell_id: 12091,
        required_skill: 140,
        orange_end: 145,
        yellow_end: 150,
        green_end: 155,
        gray_at: 155,
        materials: {
            "4339": 5, // 5 × Рулон магической ткани / Bolt of Mageweave
            "8343": 3, // 3 × Толстая шелковая нить / Heavy Silken Thread
            "2324": 1, // 1 × Отбеливатель / Bleach
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stormwind"],
        source_location_alliance_ru: ["Штормград"],
        source_location_horde_eng: ["Thunder Bluff"],
        source_location_horde_ru: ["Громовой Утёс"],
    },
    // Строка Excel 577; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "tailoring",
        name_eng: "Tuxedo Pants",
        name_ru: "Брюки под смокинг",
        id: 10035,
        spell_id: 12089,
        required_skill: 140,
        orange_end: 205,
        yellow_end: 210,
        green_end: 215,
        gray_at: 215,
        materials: {
            "4339": 4, // 4 × Рулон магической ткани / Bolt of Mageweave
            "8343": 3, // 3 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Dun Morogh", "Ironforge"],
        source_location_alliance_ru: ["Дун Морог", "Стальгорн"],
        source_location_horde_eng: ["Undercity"],
        source_location_horde_ru: ["Подгород"],
    },
    // Строка Excel 578; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Golden Slippers",
        name_ru: "Золотые туфли",
        id: 254009,
        spell_id: 1257430,
        required_skill: 140,
        orange_end: 145,
        yellow_end: 145,
        green_end: 145,
        gray_at: 145,
        materials: {
            "4339": 8, // 8 × Рулон магической ткани / Bolt of Mageweave
            "8343": 4, // 4 × Толстая шелковая нить / Heavy Silken Thread
            "249430": 2, // 2 × Малиновая краска / Magenta Dye
            "249409": 2, // 2 × Небесно-голубая краска / Cerulean Dye
            "13926": 2, // 2 × Золотая жемчужина / Golden Pearl
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Степи"],
    },
    // Строка Excel 579; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Gilded Slippers",
        name_ru: "Золоченые туфли",
        id: 254001,
        spell_id: 1257426,
        required_skill: 140,
        orange_end: 145,
        yellow_end: 145,
        green_end: 145,
        gray_at: 145,
        materials: {
            "4339": 8, // 8 × Рулон магической ткани / Bolt of Mageweave
            "8343": 4, // 4 × Толстая шелковая нить / Heavy Silken Thread
            "249430": 2, // 2 × Малиновая краска / Magenta Dye
            "249409": 2, // 2 × Небесно-голубая краска / Cerulean Dye
            "3577": 2, // 2 × Золотой слиток / Gold Bar
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Степи"],
    },
    // Строка Excel 580; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Red Swashbuckler's Shirt",
        name_ru: "Красная рубашка Щитолома",
        id: 6796,
        spell_id: 8489,
        required_skill: 140,
        orange_end: 150,
        yellow_end: 155,
        green_end: 160,
        gray_at: 160,
        materials: {
            "4305": 3, // 3 × Рулон шелка / Bolt of Silk Cloth
            "2604": 2, // 2 × Красная краска / Red Dye
            "4291": 1, // 1 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stormwind"],
        source_location_alliance_ru: ["Пылевые топи", "Штормград"],
        source_location_horde_eng: ["Undercity", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Подгород", "Предгорья Хилсбрада"],
    },
    // Строка Excel 581; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "tailoring",
        name_eng: "Tuxedo Jacket",
        name_ru: "Куртка-смокинг",
        id: 10036,
        spell_id: 12093,
        required_skill: 140,
        orange_end: 155,
        yellow_end: 170,
        green_end: 185,
        gray_at: 185,
        materials: {
            "4339": 5, // 5 × Рулон магической ткани / Bolt of Mageweave
            "8343": 3, // 3 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Dun Morogh", "Ironforge"],
        source_location_alliance_ru: ["Дун Морог", "Стальгорн"],
        source_location_horde_eng: ["Undercity"],
        source_location_horde_ru: ["Подгород"],
    },
    // Строка Excel 582; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "tailoring",
        name_eng: "Azure Silk Cloak",
        name_ru: "Лазурный шелковый плащ",
        id: 7053,
        spell_id: 8786,
        required_skill: 140,
        orange_end: 160,
        yellow_end: 175,
        green_end: 190,
        gray_at: 190,
        materials: {
            "4305": 3, // 3 × Рулон шелка / Bolt of Silk Cloth
            "6260": 2, // 2 × Синяя краска / Blue Dye
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Alterac Mountains", "Feralas"],
        source_location_alliance_ru: ["Альтеракские горы", "Фералас"],
        source_location_horde_eng: ["Alterac Mountains", "Arathi Highlands"],
        source_location_horde_ru: ["Альтеракские горы", "Нагорье Арати"],
    },
    // Строка Excel 583; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Azure Silk Belt",
        name_ru: "Лазурный шелковый пояс",
        id: 7052,
        spell_id: 8766,
        required_skill: 140,
        orange_end: 160,
        yellow_end: 175,
        green_end: 190,
        gray_at: 190,
        materials: {
            "4305": 4, // 4 × Рулон шелка / Bolt of Silk Cloth
            "7070": 1, // 1 × Первородная вода / Elemental Water
            "6260": 2, // 2 × Синяя краска / Blue Dye
            "2321": 2, // 2 × Тонкая нить / Fine Thread
            "7071": 1, // 1 × Железная скоба / Iron Buckle
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stormwind"],
        source_location_alliance_ru: ["Пылевые топи", "Штормград"],
        source_location_horde_eng: ["Undercity", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Подгород", "Предгорья Хилсбрада"],
    },
    // Строка Excel 584; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Fiery Slippers",
        name_ru: "Огненные туфли",
        id: 254005,
        spell_id: 1257428,
        required_skill: 140,
        orange_end: 145,
        yellow_end: 145,
        green_end: 145,
        gray_at: 145,
        materials: {
            "4339": 8, // 8 × Рулон магической ткани / Bolt of Mageweave
            "8343": 4, // 4 × Толстая шелковая нить / Heavy Silken Thread
            "249430": 2, // 2 × Малиновая краска / Magenta Dye
            "249409": 2, // 2 × Небесно-голубая краска / Cerulean Dye
            "7077": 2, // 2 × Сердце огня / Heart of Fire
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Степи"],
    },
    // Строка Excel 585; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Frothing Slippers",
        name_ru: "Пенящиеся туфли",
        id: 254003,
        spell_id: 1257427,
        required_skill: 140,
        orange_end: 145,
        yellow_end: 145,
        green_end: 145,
        gray_at: 145,
        materials: {
            "4339": 8, // 8 × Рулон магической ткани / Bolt of Mageweave
            "8343": 4, // 4 × Толстая шелковая нить / Heavy Silken Thread
            "249430": 2, // 2 × Малиновая краска / Magenta Dye
            "249409": 2, // 2 × Небесно-голубая краска / Cerulean Dye
            "7079": 2, // 2 × Магическая сфера воды / Globe of Water
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Степи"],
    },
    // Строка Excel 586; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Bolt of Mageweave",
        name_ru: "Рулон магической ткани",
        id: 4339,
        spell_id: 3865,
        required_skill: 140,
        orange_end: 145,
        yellow_end: 147,
        green_end: 150,
        gray_at: 150,
        materials: {
            "4338": 5, // 5 × Магическая ткань / Mageweave Cloth
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stormwind"],
        source_location_alliance_ru: ["Пылевые топи", "Штормград"],
        source_location_horde_eng: ["Undercity", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Подгород", "Предгорья Хилсбрада"],
    },
    // Строка Excel 587; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Radiant Slippers",
        name_ru: "Светозарные туфли",
        id: 254011,
        spell_id: 1257431,
        required_skill: 140,
        orange_end: 145,
        yellow_end: 145,
        green_end: 145,
        gray_at: 145,
        materials: {
            "4339": 8, // 8 × Рулон магической ткани / Bolt of Mageweave
            "8343": 4, // 4 × Толстая шелковая нить / Heavy Silken Thread
            "249430": 2, // 2 × Малиновая краска / Magenta Dye
            "249409": 2, // 2 × Небесно-голубая краска / Cerulean Dye
            "11178": 2, // 2 × Большой светозарный осколок / Large Radiant Shard
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Степи"],
    },
    // Строка Excel 588; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Black Slippers",
        name_ru: "Черные туфли",
        id: 254007,
        spell_id: 1257429,
        required_skill: 140,
        orange_end: 145,
        yellow_end: 145,
        green_end: 145,
        gray_at: 145,
        materials: {
            "4339": 8, // 8 × Рулон магической ткани / Bolt of Mageweave
            "8343": 4, // 4 × Толстая шелковая нить / Heavy Silken Thread
            "249430": 2, // 2 × Малиновая краска / Magenta Dye
            "249409": 2, // 2 × Небесно-голубая краска / Cerulean Dye
            "7971": 2, // 2 × Черная жемчужина / Black Pearl
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Ironforge"],
        source_location_alliance_ru: ["Стальгорн"],
        source_location_horde_eng: ["Orgrimmar", "The Barrens"],
        source_location_horde_ru: ["Оргриммар", "Степи"],
    },
    // Строка Excel 589; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "tailoring",
        name_eng: "Crimson Silk Cloak",
        name_ru: "Багровый шелковый плащ",
        id: 7056,
        spell_id: 8789,
        required_skill: 145,
        orange_end: 165,
        yellow_end: 180,
        green_end: 195,
        gray_at: 195,
        materials: {
            "4305": 5, // 5 × Рулон шелка / Bolt of Silk Cloth
            "2604": 2, // 2 × Красная краска / Red Dye
            "6371": 2, // 2 × Зажигательное масло / Fire Oil
            "4291": 1, // 1 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Alterac Mountains", "Desolace", "Stranglethorn Vale"],
        source_location_alliance_ru: ["Альтеракские горы", "Пустоши", "Тернистая долина"],
        source_location_horde_eng: ["Alterac Mountains", "Desolace", "Stranglethorn Vale"],
        source_location_horde_ru: ["Альтеракские горы", "Пустоши", "Тернистая долина"],
    },
    // Строка Excel 590; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Green Silken Shoulders",
        name_ru: "Зеленые шелковые наплечники",
        id: 7057,
        spell_id: 8774,
        required_skill: 145,
        orange_end: 165,
        yellow_end: 180,
        green_end: 195,
        gray_at: 195,
        materials: {
            "4305": 5, // 5 × Рулон шелка / Bolt of Silk Cloth
            "4291": 2, // 2 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stormwind"],
        source_location_alliance_ru: ["Пылевые топи", "Штормград"],
        source_location_horde_eng: ["Undercity", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Подгород", "Предгорья Хилсбрада"],
    },
    // Строка Excel 591; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Crimson Silk Vest",
        name_ru: "Багровый шелковый жилет",
        id: 7058,
        spell_id: 8791,
        required_skill: 150,
        orange_end: 170,
        yellow_end: 180,
        green_end: 190,
        gray_at: 190,
        materials: {
            "4305": 4, // 4 × Рулон шелка / Bolt of Silk Cloth
            "2604": 2, // 2 × Красная краска / Red Dye
            "2321": 2, // 2 × Тонкая нить / Fine Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stormwind"],
        source_location_alliance_ru: ["Пылевые топи", "Штормград"],
        source_location_horde_eng: ["Undercity", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Подгород", "Предгорья Хилсбрада"],
    },
    // Строка Excel 592; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Long Silken Cloak",
        name_ru: "Длинный шелковый плащ",
        id: 4326,
        spell_id: 3861,
        required_skill: 150,
        orange_end: 170,
        yellow_end: 185,
        green_end: 200,
        gray_at: 200,
        materials: {
            "4305": 4, // 4 × Рулон шелка / Bolt of Silk Cloth
            "3827": 1, // 1 × Зелье маны / Mana Potion
            "4291": 1, // 1 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stormwind"],
        source_location_alliance_ru: ["Пылевые топи", "Штормград"],
        source_location_horde_eng: ["Undercity", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Подгород", "Предгорья Хилсбрада"],
    },
    // Строка Excel 593; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Robe of Power",
        name_ru: "Одеяние Могущества",
        id: 7054,
        spell_id: 8770,
        required_skill: 155,
        orange_end: 175,
        yellow_end: 190,
        green_end: 205,
        gray_at: 205,
        materials: {
            "4339": 2, // 2 × Рулон магической ткани / Bolt of Mageweave
            "7067": 2, // 2 × Первородная земля / Elemental Earth
            "7070": 2, // 2 × Первородная вода / Elemental Water
            "7068": 2, // 2 × Первородный огонь / Elemental Fire
            "7069": 2, // 2 × Первородный воздух / Elemental Air
            "4291": 2, // 2 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stormwind"],
        source_location_alliance_ru: ["Пылевые топи", "Штормград"],
        source_location_horde_eng: ["Undercity", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Подгород", "Предгорья Хилсбрада"],
    },
    // Строка Excel 594; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Crimson Silk Pantaloons",
        name_ru: "Багровые шелковые кюлоты",
        id: 7062,
        spell_id: 8799,
        required_skill: 160,
        orange_end: 180,
        yellow_end: 190,
        green_end: 200,
        gray_at: 200,
        materials: {
            "4305": 4, // 4 × Рулон шелка / Bolt of Silk Cloth
            "2604": 2, // 2 × Красная краска / Red Dye
            "4291": 2, // 2 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stormwind"],
        source_location_alliance_ru: ["Пылевые топи", "Штормград"],
        source_location_horde_eng: ["Undercity", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Подгород", "Предгорья Хилсбрада"],
    },
    // Строка Excel 595; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "tailoring",
        name_eng: "Icy Cloak",
        name_ru: "Ледяной плащ",
        id: 4327,
        spell_id: 3862,
        required_skill: 165,
        orange_end: 185,
        yellow_end: 200,
        green_end: 215,
        gray_at: 215,
        materials: {
            "4339": 3, // 3 × Рулон магической ткани / Bolt of Mageweave
            "4291": 2, // 2 × Шелковая нить / Silken Thread
            "3829": 1, // 1 × Масло льда / Frost Oil
            "4337": 2, // 2 × Плотная паутина / Thick Spider's Silk
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Hillsbrad Foothills"],
        source_location_alliance_ru: ["Предгорья Хилсбрада"],
        source_location_horde_eng: ["Dustwallow Marsh"],
        source_location_horde_ru: ["Пылевые топи"],
    },
    // Строка Excel 596; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Black Swashbuckler's Shirt",
        name_ru: "Черная рубашка Щитолома",
        id: 4336,
        spell_id: 3873,
        required_skill: 165,
        orange_end: 175,
        yellow_end: 180,
        green_end: 185,
        gray_at: 185,
        materials: {
            "4305": 5, // 5 × Рулон шелка / Bolt of Silk Cloth
            "2325": 1, // 1 × Черная краска / Black Dye
            "4291": 1, // 1 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stranglethorn Vale"],
        source_location_alliance_ru: ["Тернистая долина"],
        source_location_horde_eng: ["Stranglethorn Vale"],
        source_location_horde_ru: ["Тернистая долина"],
    },
    // Строка Excel 597; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "tailoring",
        name_eng: "Crimson Silk Robe",
        name_ru: "Багровое шелковое одеяние",
        id: 7063,
        spell_id: 8802,
        required_skill: 170,
        orange_end: 185,
        yellow_end: 200,
        green_end: 215,
        gray_at: 215,
        materials: {
            "4305": 8, // 8 × Рулон шелка / Bolt of Silk Cloth
            "7068": 4, // 4 × Первородный огонь / Elemental Fire
            "3827": 2, // 2 × Зелье маны / Mana Potion
            "2604": 4, // 4 × Красная краска / Red Dye
            "4291": 1, // 1 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Riverglades", "Tanaris"],
        source_location_alliance_ru: ["Лесоречье", "Танарис"],
        source_location_horde_eng: ["Riverglades", "Tanaris"],
        source_location_horde_ru: ["Лесоречье", "Танарис"],
    },
    // Строка Excel 598; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Black Mageweave Leggings",
        name_ru: "Черные поножи из магической ткани",
        id: 9999,
        spell_id: 12049,
        required_skill: 170,
        orange_end: 185,
        yellow_end: 200,
        green_end: 215,
        gray_at: 215,
        materials: {
            "4339": 2, // 2 × Рулон магической ткани / Bolt of Mageweave
            "4291": 3, // 3 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stormwind"],
        source_location_alliance_ru: ["Пылевые топи", "Штормград"],
        source_location_horde_eng: ["Undercity", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Подгород", "Предгорья Хилсбрада"],
    },
    // Строка Excel 599; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Black Mageweave Vest",
        name_ru: "Черный жилет из магической ткани",
        id: 9998,
        spell_id: 12048,
        required_skill: 170,
        orange_end: 185,
        yellow_end: 200,
        green_end: 215,
        gray_at: 215,
        materials: {
            "4339": 2, // 2 × Рулон магической ткани / Bolt of Mageweave
            "4291": 3, // 3 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stormwind"],
        source_location_alliance_ru: ["Пылевые топи", "Штормград"],
        source_location_horde_eng: ["Undercity", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Подгород", "Предгорья Хилсбрада"],
    },
    // Строка Excel 600; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Crimson Silk Gloves",
        name_ru: "Багровые шелковые перчатки",
        id: 7064,
        spell_id: 8804,
        required_skill: 175,
        orange_end: 190,
        yellow_end: 205,
        green_end: 220,
        gray_at: 220,
        materials: {
            "4305": 6, // 6 × Рулон шелка / Bolt of Silk Cloth
            "7068": 2, // 2 × Первородный огонь / Elemental Fire
            "6371": 2, // 2 × Зажигательное масло / Fire Oil
            "4304": 2, // 2 × Плотная кожа / Thick Leather
            "2604": 4, // 4 × Красная краска / Red Dye
            "4291": 2, // 2 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stormwind"],
        source_location_alliance_ru: ["Пылевые топи", "Штормград"],
        source_location_horde_eng: ["Undercity", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Подгород", "Предгорья Хилсбрада"],
    },
    // Строка Excel 601; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Black Mageweave Robe",
        name_ru: "Черное одеяние из магической ткани",
        id: 10001,
        spell_id: 12050,
        required_skill: 175,
        orange_end: 190,
        yellow_end: 205,
        green_end: 220,
        gray_at: 220,
        materials: {
            "4339": 3, // 3 × Рулон магической ткани / Bolt of Mageweave
            "8343": 1, // 1 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stormwind"],
        source_location_alliance_ru: ["Пылевые топи", "Штормград"],
        source_location_horde_eng: ["Undercity", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Подгород", "Предгорья Хилсбрада"],
    },
    // Строка Excel 602; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Orange Mageweave Shirt",
        name_ru: "Оранжевая рубашка из магической ткани",
        id: 10056,
        spell_id: 12061,
        required_skill: 180,
        orange_end: 185,
        yellow_end: 190,
        green_end: 195,
        gray_at: 195,
        materials: {
            "4339": 1, // 1 × Рулон магической ткани / Bolt of Mageweave
            "6261": 1, // 1 × Оранжевая краска / Orange Dye
            "8343": 1, // 1 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stormwind"],
        source_location_alliance_ru: ["Пылевые топи", "Штормград"],
        source_location_horde_eng: ["Undercity", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Подгород", "Предгорья Хилсбрада"],
    },
    // Строка Excel 603; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Black Mageweave Gloves",
        name_ru: "Черные перчатки из магической ткани",
        id: 10003,
        spell_id: 12053,
        required_skill: 180,
        orange_end: 195,
        yellow_end: 210,
        green_end: 225,
        gray_at: 225,
        materials: {
            "4339": 2, // 2 × Рулон магической ткани / Bolt of Mageweave
            "8343": 2, // 2 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stormwind"],
        source_location_alliance_ru: ["Пылевые топи", "Штормград"],
        source_location_horde_eng: ["Undercity", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Подгород", "Предгорья Хилсбрада"],
    },
    // Строка Excel 604; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Orange Martial Shirt",
        name_ru: "Оранжевая воинская рубашка",
        id: 10052,
        spell_id: 12064,
        required_skill: 185,
        orange_end: 190,
        yellow_end: 195,
        green_end: 200,
        gray_at: 200,
        materials: {
            "4339": 2, // 2 × Рулон магической ткани / Bolt of Mageweave
            "6261": 2, // 2 × Оранжевая краска / Orange Dye
            "8343": 1, // 1 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Darnassus"],
        source_location_alliance_ru: ["Дарнасс"],
        source_location_horde_eng: ["Thunder Bluff"],
        source_location_horde_ru: ["Громовой Утёс"],
    },
    // Строка Excel 605; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Dreamweave Vest",
        name_ru: "Жилет из ткани Грез",
        id: 10021,
        spell_id: 12070,
        required_skill: 190,
        orange_end: 205,
        yellow_end: 220,
        green_end: 235,
        gray_at: 235,
        materials: {
            "4339": 6, // 6 × Рулон магической ткани / Bolt of Mageweave
            "8153": 6, // 6 × Дикая лоза / Wildvine
            "10286": 2, // 2 × Сердце дикой природы / Heart of the Wild
            "8343": 2, // 2 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stormwind"],
        source_location_alliance_ru: ["Пылевые топи", "Штормград"],
        source_location_horde_eng: ["Undercity", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Подгород", "Предгорья Хилсбрада"],
    },
    // Строка Excel 606; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "tailoring",
        name_eng: "Enchanted Mageweave Pouch",
        name_ru: "Зачарованный мешочек из магической ткани",
        id: 22246,
        spell_id: 27658,
        required_skill: 190,
        orange_end: 205,
        yellow_end: 220,
        green_end: 235,
        gray_at: 235,
        materials: {
            "4339": 4, // 4 × Рулон магической ткани / Bolt of Mageweave
            "11137": 4, // 4 × Пыль провидения / Vision Dust
            "8343": 2, // 2 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Darnassus", "Zephras Isle", "Silithus", "Ironforge", "Stormwind"],
        source_location_alliance_ru: ["Дарнасс", "Остров Зефрис", "Силитус", "Стальгорн", "Штормград"],
        source_location_horde_eng: ["Thunder Bluff", "Orgrimmar", "Zephras Isle", "Undercity", "Silverpine Forest", "Silithus"],
        source_location_horde_ru: ["Громовой Утёс", "Оргриммар", "Остров Зефрис", "Подгород", "Серебряный бор", "Силитус"],
    },
    // Строка Excel 607; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "tailoring",
        name_eng: "Lavender Mageweave Shirt",
        name_ru: "Лиловая рубашка из магической ткани",
        id: 10054,
        spell_id: 12075,
        required_skill: 190,
        orange_end: 195,
        yellow_end: 200,
        green_end: 205,
        gray_at: 205,
        materials: {
            "4339": 2, // 2 × Рулон магической ткани / Bolt of Mageweave
            "4342": 2, // 2 × Лиловая краска / Purple Dye
            "8343": 2, // 2 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Dun Morogh", "Ironforge"],
        source_location_alliance_ru: ["Дун Морог", "Стальгорн"],
        source_location_horde_eng: ["Orgrimmar"],
        source_location_horde_ru: ["Оргриммар"],
    },
    // Строка Excel 608; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Cindercloth Robe",
        name_ru: "Одеяние из пепельной ткани",
        id: 10042,
        spell_id: 12069,
        required_skill: 190,
        orange_end: 205,
        yellow_end: 220,
        green_end: 235,
        gray_at: 235,
        materials: {
            "4339": 5, // 5 × Рулон магической ткани / Bolt of Mageweave
            "7077": 2, // 2 × Сердце огня / Heart of Fire
            "8343": 2, // 2 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stormwind"],
        source_location_alliance_ru: ["Пылевые топи", "Штормград"],
        source_location_horde_eng: ["Undercity", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Подгород", "Предгорья Хилсбрада"],
    },
    // Строка Excel 609; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Dreamweave Gloves",
        name_ru: "Перчатки из ткани Грез",
        id: 10019,
        spell_id: 12067,
        required_skill: 190,
        orange_end: 205,
        yellow_end: 220,
        green_end: 235,
        gray_at: 235,
        materials: {
            "4339": 4, // 4 × Рулон магической ткани / Bolt of Mageweave
            "8153": 4, // 4 × Дикая лоза / Wildvine
            "10286": 2, // 2 × Сердце дикой природы / Heart of the Wild
            "8343": 2, // 2 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stormwind"],
        source_location_alliance_ru: ["Пылевые топи", "Штормград"],
        source_location_horde_eng: ["Undercity", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Подгород", "Предгорья Хилсбрада"],
    },
    // Строка Excel 610; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Mageweave Bag",
        name_ru: "Сумка из магической ткани",
        id: 10050,
        spell_id: 12065,
        required_skill: 190,
        orange_end: 205,
        yellow_end: 220,
        green_end: 235,
        gray_at: 235,
        materials: {
            "4339": 4, // 4 × Рулон магической ткани / Bolt of Mageweave
            "4291": 2, // 2 × Шелковая нить / Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh", "Stormwind"],
        source_location_alliance_ru: ["Пылевые топи", "Штормград"],
        source_location_horde_eng: ["Undercity", "Hillsbrad Foothills"],
        source_location_horde_ru: ["Подгород", "Предгорья Хилсбрада"],
    },
    // Строка Excel 611; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Shadoweave Pants",
        name_ru: "Тенетканые штаны",
        id: 10002,
        spell_id: 12052,
        required_skill: 190,
        orange_end: 190,
        yellow_end: 205,
        green_end: 220,
        gray_at: 220,
        materials: {
            "4339": 3, // 3 × Рулон магической ткани / Bolt of Mageweave
            "10285": 2, // 2 × Тенешелк / Shadow Silk
            "8343": 1, // 1 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Stormwind"],
        source_location_alliance_ru: ["Штормград"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 612; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "tailoring",
        name_eng: "Pink Mageweave Shirt",
        name_ru: "Розовая рубашка из магической ткани",
        id: 10055,
        spell_id: 12080,
        required_skill: 195,
        orange_end: 200,
        yellow_end: 205,
        green_end: 210,
        gray_at: 210,
        materials: {
            "4339": 3, // 3 × Рулон магической ткани / Bolt of Mageweave
            "10290": 1, // 1 × Розовая краска / Pink Dye
            "8343": 1, // 1 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Dun Morogh", "Ironforge"],
        source_location_alliance_ru: ["Дун Морог", "Стальгорн"],
        source_location_horde_eng: ["Orgrimmar"],
        source_location_horde_ru: ["Оргриммар"],
    },
    // Строка Excel 613; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Shadoweave Robe",
        name_ru: "Тенетканое одеяние",
        id: 10004,
        spell_id: 12055,
        required_skill: 195,
        orange_end: 195,
        yellow_end: 210,
        green_end: 225,
        gray_at: 225,
        materials: {
            "4339": 3, // 3 × Рулон магической ткани / Bolt of Mageweave
            "10285": 2, // 2 × Тенешелк / Shadow Silk
            "8343": 1, // 1 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Stormwind"],
        source_location_alliance_ru: ["Штормград"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 614; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "tailoring",
        name_eng: "Admiral's Hat",
        name_ru: "Адмиральская шляпа",
        id: 10030,
        spell_id: 12081,
        required_skill: 200,
        orange_end: 215,
        yellow_end: 230,
        green_end: 245,
        gray_at: 245,
        materials: {
            "4339": 3, // 3 × Рулон магической ткани / Bolt of Mageweave
            "4589": 6, // 6 × Длинное элегантное перо / Long Elegant Feather
            "8343": 2, // 2 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Stranglethorn Vale"],
        source_location_alliance_ru: ["Тернистая долина"],
        source_location_horde_eng: ["Stranglethorn Vale"],
        source_location_horde_ru: ["Тернистая долина"],
    },
    // Строка Excel 615; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Simple Black Dress",
        name_ru: "Простое черное платье",
        id: 10053,
        spell_id: 12077,
        required_skill: 200,
        orange_end: 200,
        yellow_end: 205,
        green_end: 210,
        gray_at: 210,
        materials: {
            "4339": 3, // 3 × Рулон магической ткани / Bolt of Mageweave
            "2325": 1, // 1 × Черная краска / Black Dye
            "8343": 1, // 1 × Толстая шелковая нить / Heavy Silken Thread
            "2324": 1, // 1 × Отбеливатель / Bleach
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh"],
        source_location_alliance_ru: ["Пылевые топи"],
        source_location_horde_eng: ["Hillsbrad Foothills"],
        source_location_horde_ru: ["Предгорья Хилсбрада"],
    },
    // Строка Excel 616; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "tailoring",
        name_eng: "Tuxedo Shirt",
        name_ru: "Рубашка под смокинг",
        id: 10034,
        spell_id: 12085,
        required_skill: 200,
        orange_end: 205,
        yellow_end: 210,
        green_end: 215,
        gray_at: 215,
        materials: {
            "4339": 4, // 4 × Рулон магической ткани / Bolt of Mageweave
            "8343": 2, // 2 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Dun Morogh", "Ironforge"],
        source_location_alliance_ru: ["Дун Морог", "Стальгорн"],
        source_location_horde_eng: ["Undercity"],
        source_location_horde_ru: ["Подгород"],
    },
    // Строка Excel 617; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Shadoweave Gloves",
        name_ru: "Тенетканые перчатки",
        id: 10023,
        spell_id: 12071,
        required_skill: 205,
        orange_end: 205,
        yellow_end: 220,
        green_end: 235,
        gray_at: 235,
        materials: {
            "4339": 5, // 5 × Рулон магической ткани / Bolt of Mageweave
            "10285": 5, // 5 × Тенешелк / Shadow Silk
            "8343": 2, // 2 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Stormwind"],
        source_location_alliance_ru: ["Штормград"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 618; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Black Mageweave Headband",
        name_ru: "Черная головная повязка из магической ткани",
        id: 10024,
        spell_id: 12072,
        required_skill: 205,
        orange_end: 205,
        yellow_end: 220,
        green_end: 235,
        gray_at: 235,
        materials: {
            "4339": 3, // 3 × Рулон магической ткани / Bolt of Mageweave
            "8343": 2, // 2 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh"],
        source_location_alliance_ru: ["Пылевые топи"],
        source_location_horde_eng: ["Hillsbrad Foothills"],
        source_location_horde_ru: ["Предгорья Хилсбрада"],
    },
    // Строка Excel 619; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Black Mageweave Shoulders",
        name_ru: "Черные наплечники из магической ткани",
        id: 10027,
        spell_id: 12074,
        required_skill: 205,
        orange_end: 205,
        yellow_end: 220,
        green_end: 235,
        gray_at: 235,
        materials: {
            "4339": 3, // 3 × Рулон магической ткани / Bolt of Mageweave
            "8343": 2, // 2 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh"],
        source_location_alliance_ru: ["Пылевые топи"],
        source_location_horde_eng: ["Hillsbrad Foothills"],
        source_location_horde_ru: ["Предгорья Хилсбрада"],
    },
    // Строка Excel 620; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Black Mageweave Boots",
        name_ru: "Черные сапоги из магической ткани",
        id: 10026,
        spell_id: 12073,
        required_skill: 205,
        orange_end: 205,
        yellow_end: 220,
        green_end: 235,
        gray_at: 235,
        materials: {
            "4339": 3, // 3 × Рулон магической ткани / Bolt of Mageweave
            "8343": 2, // 2 × Толстая шелковая нить / Heavy Silken Thread
            "4304": 2, // 2 × Плотная кожа / Thick Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh"],
        source_location_alliance_ru: ["Пылевые топи"],
        source_location_horde_eng: ["Hillsbrad Foothills"],
        source_location_horde_ru: ["Предгорья Хилсбрада"],
    },
    // Строка Excel 621; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Red Mageweave Bag",
        name_ru: "Красная сумка из магической ткани",
        id: 10051,
        spell_id: 12079,
        required_skill: 210,
        orange_end: 210,
        yellow_end: 225,
        green_end: 240,
        gray_at: 240,
        materials: {
            "4339": 4, // 4 × Рулон магической ткани / Bolt of Mageweave
            "2604": 2, // 2 × Красная краска / Red Dye
            "8343": 2, // 2 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh"],
        source_location_alliance_ru: ["Пылевые топи"],
        source_location_horde_eng: ["Hillsbrad Foothills"],
        source_location_horde_ru: ["Предгорья Хилсбрада"],
    },
    // Строка Excel 622; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Bolt of Runecloth",
        name_ru: "Рулон рунной ткани",
        id: 14048,
        spell_id: 18401,
        required_skill: 210,
        orange_end: 210,
        yellow_end: 212,
        green_end: 215,
        gray_at: 215,
        materials: {
            "14047": 5, // 5 × Рунная ткань / Runecloth
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh"],
        source_location_alliance_ru: ["Пылевые топи"],
        source_location_horde_eng: ["Hillsbrad Foothills"],
        source_location_horde_ru: ["Предгорья Хилсбрада"],
    },
    // Строка Excel 623; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Shadoweave Shoulders",
        name_ru: "Тенетканые наплечники",
        id: 10028,
        spell_id: 12076,
        required_skill: 210,
        orange_end: 210,
        yellow_end: 225,
        green_end: 240,
        gray_at: 240,
        materials: {
            "4339": 5, // 5 × Рулон магической ткани / Bolt of Mageweave
            "10285": 4, // 4 × Тенешелк / Shadow Silk
            "8343": 2, // 2 × Толстая шелковая нить / Heavy Silken Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Stormwind"],
        source_location_alliance_ru: ["Штормград"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 624; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Runecloth Robe",
        name_ru: "Одеяние из рунной ткани",
        id: 13858,
        spell_id: 18406,
        required_skill: 215,
        orange_end: 230,
        yellow_end: 245,
        green_end: 260,
        gray_at: 260,
        materials: {
            "14048": 5, // 5 × Рулон рунной ткани / Bolt of Runecloth
            "14227": 1, // 1 × Железношелковая паутина / Ironweb Spider Silk
            "14341": 1, // 1 × Руническая нить / Rune Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Moonglade"],
        source_location_alliance_ru: ["Лунная поляна"],
        source_location_horde_eng: ["Moonglade"],
        source_location_horde_ru: ["Лунная поляна"],
    },
    // Строка Excel 625; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Cindercloth Boots",
        name_ru: "Сапоги из пепельной ткани",
        id: 10044,
        spell_id: 12088,
        required_skill: 215,
        orange_end: 215,
        yellow_end: 230,
        green_end: 245,
        gray_at: 245,
        materials: {
            "4339": 5, // 5 × Рулон магической ткани / Bolt of Mageweave
            "7077": 1, // 1 × Сердце огня / Heart of Fire
            "8343": 3, // 3 × Толстая шелковая нить / Heavy Silken Thread
            "4304": 2, // 2 × Плотная кожа / Thick Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh"],
        source_location_alliance_ru: ["Пылевые топи"],
        source_location_horde_eng: ["Hillsbrad Foothills"],
        source_location_horde_ru: ["Предгорья Хилсбрада"],
    },
    // Строка Excel 626; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "tailoring",
        name_eng: "Soul Pouch",
        name_ru: "Сума душ",
        id: 21340,
        spell_id: 26085,
        required_skill: 215,
        orange_end: 230,
        yellow_end: 245,
        green_end: 260,
        gray_at: 260,
        materials: {
            "14048": 6, // 6 × Рулон рунной ткани / Bolt of Runecloth
            "8170": 4, // 4 × Грубая кожа / Rugged Leather
            "7972": 2, // 2 × Лимфа нежити / Ichor of Undeath
            "14341": 1, // 1 × Руническая нить / Rune Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Riverglades", "Tanaris"],
        source_location_alliance_ru: ["Лесоречье", "Танарис"],
        source_location_horde_eng: ["Riverglades", "Tanaris"],
        source_location_horde_ru: ["Лесоречье", "Танарис"],
    },
    // Строка Excel 627; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Shadoweave Boots",
        name_ru: "Тенетканые сапоги",
        id: 10031,
        spell_id: 12082,
        required_skill: 215,
        orange_end: 215,
        yellow_end: 230,
        green_end: 245,
        gray_at: 245,
        materials: {
            "4339": 6, // 6 × Рулон магической ткани / Bolt of Mageweave
            "10285": 6, // 6 × Тенешелк / Shadow Silk
            "8343": 3, // 3 × Толстая шелковая нить / Heavy Silken Thread
            "4304": 2, // 2 × Плотная кожа / Thick Leather
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Stormwind"],
        source_location_alliance_ru: ["Штормград"],
        source_location_horde_eng: [],
        source_location_horde_ru: [],
    },
    // Строка Excel 628; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Dreamweave Circlet",
        name_ru: "Венец из ткани Грез",
        id: 10041,
        spell_id: 12092,
        required_skill: 220,
        orange_end: 220,
        yellow_end: 235,
        green_end: 250,
        gray_at: 250,
        materials: {
            "4339": 8, // 8 × Рулон магической ткани / Bolt of Mageweave
            "8153": 4, // 4 × Дикая лоза / Wildvine
            "10286": 2, // 2 × Сердце дикой природы / Heart of the Wild
            "8343": 3, // 3 × Толстая шелковая нить / Heavy Silken Thread
            "6037": 1, // 1 × Слиток истинного серебра / Truesilver Bar
            "1529": 1, // 1 × Нефрит / Jade
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh"],
        source_location_alliance_ru: ["Пылевые топи"],
        source_location_horde_eng: ["Hillsbrad Foothills"],
        source_location_horde_ru: ["Предгорья Хилсбрада"],
    },
    // Строка Excel 629; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Runecloth Cloak",
        name_ru: "Плащ из рунной ткани",
        id: 13860,
        spell_id: 18409,
        required_skill: 220,
        orange_end: 240,
        yellow_end: 255,
        green_end: 270,
        gray_at: 270,
        materials: {
            "14048": 4, // 4 × Рулон рунной ткани / Bolt of Runecloth
            "14227": 1, // 1 × Железношелковая паутина / Ironweb Spider Silk
            "14341": 1, // 1 × Руническая нить / Rune Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Moonglade"],
        source_location_alliance_ru: ["Лунная поляна"],
        source_location_horde_eng: ["Moonglade"],
        source_location_horde_ru: ["Лунная поляна"],
    },
    // Строка Excel 630; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Runecloth Belt",
        name_ru: "Пояс из рунной ткани",
        id: 13856,
        spell_id: 18402,
        required_skill: 225,
        orange_end: 225,
        yellow_end: 240,
        green_end: 255,
        gray_at: 255,
        materials: {
            "14048": 3, // 3 × Рулон рунной ткани / Bolt of Runecloth
            "14341": 1, // 1 × Руническая нить / Rune Thread
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Dustwallow Marsh"],
        source_location_alliance_ru: ["Пылевые топи"],
        source_location_horde_eng: ["Hillsbrad Foothills"],
        source_location_horde_ru: ["Предгорья Хилсбрада"],
    },
    // Строка Excel 631; реагенты: RecipeData.lua.
    // † В Excel есть торговцы, продажа у которых в текущей версии отдельно не подтверждена.
    {
        profession: "tailoring",
        name_eng: "Enchanted Runecloth Bag",
        name_ru: "Зачарованная сумка из рунной ткани",
        id: 22248,
        spell_id: 27659,
        required_skill: 230,
        orange_end: 245,
        yellow_end: 260,
        green_end: 275,
        gray_at: 275,
        materials: {
            "14048": 5, // 5 × Рулон рунной ткани / Bolt of Runecloth
            "16203": 2, // 2 × Великая Вечная субстанция / Greater Eternal Essence
            "14341": 2, // 2 × Руническая нить / Rune Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Silithus"],
        source_location_alliance_ru: ["Силитус"],
        source_location_horde_eng: ["Silithus"],
        source_location_horde_ru: ["Силитус"],
    },
    // Строка Excel 632; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Mooncloth",
        name_ru: "Луноткань",
        id: 14342,
        spell_id: 18560,
        required_skill: 230,
        orange_end: 270,
        yellow_end: 285,
        green_end: 300,
        gray_at: 300,
        materials: {
            "14256": 2, // 2 × Ткань Скверны / Felcloth
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Winterspring"],
        source_location_alliance_ru: ["Зимние Ключи"],
        source_location_horde_eng: ["Winterspring"],
        source_location_horde_ru: ["Зимние Ключи"],
    },
    // Строка Excel 633; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Runecloth Gloves",
        name_ru: "Перчатки из рунной ткани",
        id: 13863,
        spell_id: 18417,
        required_skill: 230,
        orange_end: 245,
        yellow_end: 260,
        green_end: 275,
        gray_at: 275,
        materials: {
            "14048": 4, // 4 × Рулон рунной ткани / Bolt of Runecloth
            "8170": 4, // 4 × Грубая кожа / Rugged Leather
            "14341": 1, // 1 × Руническая нить / Rune Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Winterspring"],
        source_location_alliance_ru: ["Зимние Ключи"],
        source_location_horde_eng: ["Winterspring"],
        source_location_horde_ru: ["Зимние Ключи"],
    },
    // Строка Excel 634; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Felcloth Pants",
        name_ru: "Штаны из ткани Скверны",
        id: 14107,
        spell_id: 18419,
        required_skill: 230,
        orange_end: 245,
        yellow_end: 260,
        green_end: 275,
        gray_at: 275,
        materials: {
            "14048": 5, // 5 × Рулон рунной ткани / Bolt of Runecloth
            "14256": 4, // 4 × Ткань Скверны / Felcloth
            "14341": 1, // 1 × Руническая нить / Rune Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Moonglade"],
        source_location_alliance_ru: ["Лунная поляна"],
        source_location_horde_eng: ["Moonglade"],
        source_location_horde_ru: ["Лунная поляна"],
    },
    // Строка Excel 635; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Runecloth Boots",
        name_ru: "Сапоги из рунной ткани",
        id: 13864,
        spell_id: 18423,
        required_skill: 235,
        orange_end: 250,
        yellow_end: 265,
        green_end: 280,
        gray_at: 280,
        materials: {
            "14048": 4, // 4 × Рулон рунной ткани / Bolt of Runecloth
            "14227": 2, // 2 × Железношелковая паутина / Ironweb Spider Silk
            "8170": 4, // 4 × Грубая кожа / Rugged Leather
            "14341": 1, // 1 × Руническая нить / Rune Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Moonglade"],
        source_location_alliance_ru: ["Лунная поляна"],
        source_location_horde_eng: ["Moonglade"],
        source_location_horde_ru: ["Лунная поляна"],
    },
    // Строка Excel 636; реагенты: RecipeData.lua.
    {
        profession: "tailoring",
        name_eng: "Runecloth Cuffs",
        name_ru: "Манжеты из рунной ткани",
        id: 254123,
        spell_id: 1257487,
        required_skill: 250,
        orange_end: 265,
        yellow_end: 280,
        green_end: 295,
        gray_at: 295,
        materials: {
            "14048": 5, // 5 × Рулон рунной ткани / Bolt of Runecloth
            "14227": 1, // 1 × Железношелковая паутина / Ironweb Spider Silk
            "14341": 1, // 1 × Руническая нить / Rune Thread
        },
        output_quantity: 1,
        source: "Recipe",
        source_location_alliance_eng: ["Mount Hyjal"],
        source_location_alliance_ru: ["Гора Хиджал"],
        source_location_horde_eng: ["Mount Hyjal"],
        source_location_horde_ru: ["Гора Хиджал"],
    },
    // fishing
    // Строка Excel 637; реагенты: CampData.lua.
    {
        profession: "fishing",
        name_eng: "Fish Bowl",
        name_ru: "Аквариум",
        id: 279967,
        spell_id: 1229745,
        required_skill: 20,
        orange_end: 20,
        yellow_end: 22,
        green_end: 25,
        gray_at: 25,
        materials: {
            "6291": 1, // 1 × Сырая блестящая рыбка / Raw Brilliant Smallfish
            "3371": 1, // 1 × Пустая колба / Empty Vial
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Teldrassil", "Stormwind"],
        source_location_alliance_ru: ["Тельдрассил", "Штормград"],
        source_location_horde_eng: ["Undercity"],
        source_location_horde_ru: ["Подгород"],
    },
    // skinning
    // Строка Excel 638; реагенты: CampData.lua.
    {
        profession: "skinning",
        name_eng: "Camp Chair",
        name_ru: "Лагерный стул",
        id: 279979,
        spell_id: 1229517,
        required_skill: 20,
        orange_end: 20,
        yellow_end: 22,
        green_end: 25,
        gray_at: 25,
        materials: {
            "2318": 3, // 3 × Тонкая кожа / Light Leather
            "4470": 2, // 2 × Простая древесина / Simple Wood
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Zephras Isle", "Elwynn Forest"],
        source_location_alliance_ru: ["Остров Зефрис", "Элвиннский лес"],
        source_location_horde_eng: ["Zephras Isle", "The Barrens"],
        source_location_horde_ru: ["Остров Зефрис", "Степи"],
    },
    // herbalism
    // Строка Excel 639; реагенты: CampData.lua.
    {
        profession: "herbalism",
        name_eng: "Incense Candle",
        name_ru: "Ароматная свеча",
        id: 279962,
        spell_id: 1229705,
        required_skill: 20,
        orange_end: 20,
        yellow_end: 22,
        green_end: 25,
        gray_at: 25,
        materials: {
            "2447": 1, // 1 × Мироцвет / Peacebloom
            "765": 1, // 1 × Сребролист / Silverleaf
        },
        output_quantity: 1,
        source: "Teacher",
        source_location_alliance_eng: ["Darnassus", "Zephras Isle"],
        source_location_alliance_ru: ["Дарнасс", "Остров Зефрис"],
        source_location_horde_eng: ["Zephras Isle", "Tirisfal Glades"],
        source_location_horde_ru: ["Остров Зефрис", "Тирисфальские леса"],
    },
    // https://everfor.gg/items/13867/
    {
        "profession": "tailoring",
        "name_eng": "Runecloth Shoulders",
        "name_ru": "Рунические тканевые наплечники",
        "id": 13867,
        "spell_id": 18449,
        "required_skill": 260,
        "orange_end": 275,
        "yellow_end": 290,
        "green_end": 305,
        "gray_at": 305,
        "materials": {
            "14048": 7,
            "14227": 2,
            "8170": 4,
            "14341": 1
        },
        "source": "Recipe",
        "output_quantity": 1
    },
    // https://everfor.gg/items/12425/
    {
        "profession": "blacksmithing",
        "name_eng": "Imperial Plate Bracers",
        "name_ru": "Императорские латные наручи",
        "id": 12425,
        "spell_id": 16649,
        "required_skill": 245,
        "orange_end": 265,
        "yellow_end": 275,
        "green_end": 285,
        "gray_at": 285,
        "materials": {
            "12359": 20,
            "7910": 1
        },
        "source": "Recipe",
        "output_quantity": 1
    },
    // https://everfor.gg/items/12426/
    {
        "profession": "blacksmithing",
        "name_eng": "Imperial Plate Boots",
        "name_ru": "Императорские латные сапоги",
        "id": 12426,
        "spell_id": 16657,
        "required_skill": 270,
        "orange_end": 290,
        "yellow_end": 300,
        "green_end": 310,
        "gray_at": 310,
        "materials": {
            "12359": 34,
            "7910": 1,
            "7909": 1
        },
        "source": "Recipe",
        "output_quantity": 1
    },
];

// Поддержка Node.js; при обычном <script> доступна константа allRecipes.
if (typeof module !== "undefined" && module.exports) module.exports = allRecipes;
