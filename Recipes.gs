// ---------- Recipes: saved family recipes ----------
var RECIPE_HEADERS = ['Id', 'Name', 'Category', 'Serves', 'Time', 'Ingredients', 'Steps', 'AddedBy', 'Updated'];

function recipesSheet_() {
  const sh = ss_().getSheetByName('Recipes');
  return sh || ensureSheet_('Recipes', RECIPE_HEADERS);
}

function cleanRecipe_(f) {
  const name = String(f.name || '').trim().slice(0, 100);
  if (!name) throw new Error('Please enter the recipe name');
  const ingredients = (Array.isArray(f.ingredients) ? f.ingredients : [])
    .map(x => ({ item: String(x.item || '').trim().slice(0, 60), qty: String(x.qty || '').trim().slice(0, 10), unit: String(x.unit || '').trim().slice(0, 20) }))
    .filter(x => x.item).slice(0, 40);
  if (!ingredients.length) throw new Error('Please add at least one ingredient');
  const steps = (Array.isArray(f.steps) ? f.steps : []).map(s => String(s || '').trim().slice(0, 400)).filter(Boolean).slice(0, 30);
  return {
    name: name,
    category: String(f.category || 'Dinner').slice(0, 30),
    serves: Math.max(1, Math.min(20, parseInt(f.serves, 10) || 4)),
    time: String(f.time || '').slice(0, 20),
    ingredients: ingredients,
    steps: steps
  };
}

function getRecipesData() {
  const sh = recipesSheet_();
  const out = { items: [] };
  const n = sh.getLastRow();
  if (n >= 2) {
    sh.getRange(2, 1, n - 1, RECIPE_HEADERS.length).getValues().forEach((v, i) => {
      if (!v[0] || !v[1]) return;
      let ing = [], steps = [];
      try { ing = JSON.parse(v[5] || '[]'); } catch (e) {}
      try { steps = JSON.parse(v[6] || '[]'); } catch (e) {}
      out.items.push({ row: i + 2, id: String(v[0]), name: String(v[1]), category: String(v[2] || ''),
        serves: Number(v[3]) || 0, time: String(v[4] || ''), ingredients: ing, steps: steps, by: String(v[7] || '') });
    });
    out.items.sort((a, b) => a.name.localeCompare(b.name));
  }
  return out;
}

function addRecipe(f) {
  const r = cleanRecipe_(f);
  const sh = recipesSheet_();
  return withLock_(() => {
    sh.appendRow([Utilities.getUuid(), r.name, r.category, r.serves, r.time,
      JSON.stringify(r.ingredients), JSON.stringify(r.steps), who_(), new Date()]);
    logActivity_('saved the recipe ' + r.name);
    return true;
  });
}

function findRecipeRow_(sh, row, id) {
  if (row >= 2 && row <= sh.getLastRow() && String(sh.getRange(row, 1).getValue()) === id) return row;
  const last = sh.getLastRow();
  const ids = last >= 2 ? sh.getRange(2, 1, last - 1, 1).getValues() : [];
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return i + 2;
  throw new Error('That recipe has changed. Please refresh.');
}

function updateRecipe(row, id, f) {
  const r = cleanRecipe_(f);
  const sh = recipesSheet_();
  return withLock_(() => {
    const at = findRecipeRow_(sh, row, String(id));
    sh.getRange(at, 2, 1, 8).setValues([[r.name, r.category, r.serves, r.time,
      JSON.stringify(r.ingredients), JSON.stringify(r.steps), who_(), new Date()]]);
    return true;
  });
}

function deleteRecipe(row, id) {
  const sh = recipesSheet_();
  return withLock_(() => {
    sh.deleteRow(findRecipeRow_(sh, row, String(id)));
    return true;
  });
}

// ---------- Starter recipe pack ----------
function starterRecipes_() {
  const H = '½', Q = '¼', H1 = '1½';
  const i = (item, qty, unit) => ({ item: item, qty: qty, unit: unit });
  return [
    { name: 'Spaghetti bolognese', category: 'Dinner', serves: 4, time: '45 min',
      ingredients: [i('Beef mince', '500', 'g'), i('Spaghetti', '500', 'g'), i('Onion', '1', 'pcs'), i('Garlic', '2', 'pcs'), i('Chopped tomatoes', '1', 'can'), i('Tomato paste', '2', 'tbsp'), i('Grated cheese', '100', 'g')],
      steps: ['Fry the onion and garlic in a little oil until soft.', 'Add the mince and brown it, breaking it up as it cooks.', 'Stir in the tomatoes and tomato paste, season, and simmer for 20 minutes.', 'Cook the spaghetti, drain, and serve with the sauce and cheese.'] },
    { name: 'Chicken curry', category: 'Dinner', serves: 4, time: '1 h',
      ingredients: [i('Chicken thighs', '1', 'kg'), i('Onion', '1', 'pcs'), i('Garlic', '2', 'pcs'), i('Curry powder', '2', 'tbsp'), i('Chopped tomatoes', '1', 'can'), i('Potatoes', '4', 'pcs'), i('Rice', '2', 'cup')],
      steps: ['Fry the onion and garlic until soft, then stir in the curry powder for a minute.', 'Add the chicken and brown it on all sides.', 'Add the tomatoes, cubed potatoes and a cup of water. Simmer for 40 minutes.', 'Cook the rice and serve with the curry.'] },
    { name: 'Cottage pie', category: 'Dinner', serves: 4, time: '1 h',
      ingredients: [i('Beef mince', '500', 'g'), i('Onion', '1', 'pcs'), i('Carrots', '2', 'pcs'), i('Frozen peas', '1', 'cup'), i('Potatoes', '6', 'pcs'), i('Butter', '2', 'tbsp'), i('Milk', H, 'cup'), i('Grated cheese', '100', 'g')],
      steps: ['Boil the potatoes, then mash with the butter and milk.', 'Fry the onion and grated carrot, add the mince and brown it.', 'Stir in the peas, season, and spoon into an oven dish.', 'Top with the mash and cheese. Bake at 180 °C for 25 minutes.'] },
    { name: 'Bobotie', category: 'Dinner', serves: 6, time: '1 h',
      ingredients: [i('Beef mince', '1', 'kg'), i('Onion', '1', 'pcs'), i('Bread', '2', 'pcs'), i('Milk', '1', 'cup'), i('Eggs', '2', 'pcs'), i('Curry powder', '1', 'tbsp'), i('Turmeric', '1', 'tsp'), i('Chutney', '3', 'tbsp'), i('Raisins', Q, 'cup'), i('Rice', '2', 'cup')],
      steps: ['Soak the bread in half the milk.', 'Fry the onion, add the curry powder and turmeric, then the mince. Brown it.', 'Mix in the squeezed bread, chutney and raisins. Spread in an oven dish.', 'Beat the eggs with the rest of the milk, pour over, and bake at 180 °C for 30 minutes. Serve with rice.'] },
    { name: 'Mince and macaroni', category: 'Dinner', serves: 4, time: '45 min',
      ingredients: [i('Beef mince', '500', 'g'), i('Macaroni', '500', 'g'), i('Onion', '1', 'pcs'), i('Chopped tomatoes', '1', 'can'), i('Grated cheese', '100', 'g')],
      steps: ['Cook the macaroni and drain.', 'Fry the onion, add the mince and brown it.', 'Add the tomatoes, season, and simmer for 15 minutes.', 'Mix with the macaroni, top with cheese and grill until golden.'] },
    { name: 'Chicken stir-fry', category: 'Dinner', serves: 4, time: '30 min',
      ingredients: [i('Chicken breasts', '500', 'g'), i('Stir-fry vegetables', '500', 'g'), i('Garlic', '2', 'pcs'), i('Soy sauce', '3', 'tbsp'), i('Egg noodles', '1', 'packet')],
      steps: ['Cook the noodles and drain.', 'Fry the sliced chicken in a hot pan until cooked through.', 'Add the garlic and vegetables and stir-fry for 4 minutes.', 'Add the noodles and soy sauce, toss together and serve.'] },
    { name: 'Beef stew', category: 'Dinner', serves: 6, time: '2 h+',
      ingredients: [i('Stew vleis', '1', 'kg'), i('Onion', '1', 'pcs'), i('Carrots', '3', 'pcs'), i('Potatoes', '4', 'pcs'), i('Beef stock cube', '2', 'pcs'), i('Flour', '2', 'tbsp'), i('Tomato paste', '2', 'tbsp')],
      steps: ['Toss the meat in the flour and brown it in batches.', 'Add the onion and fry until soft.', 'Add the stock cubes dissolved in 3 cups of water and the tomato paste. Simmer covered for 1 hour.', 'Add the carrots and potatoes and cook for another 40 minutes.'] },
    { name: 'Chicken à la king', category: 'Dinner', serves: 4, time: '30 min',
      ingredients: [i('Chicken breasts', '500', 'g'), i('Mushrooms', '250', 'g'), i('Green pepper', '1', 'pcs'), i('Cream', '250', 'ml'), i('Rice', '2', 'cup')],
      steps: ['Cook the rice.', 'Fry the cubed chicken until cooked through.', 'Add the mushrooms and pepper and cook for 5 minutes.', 'Stir in the cream, simmer until thick, season and serve on the rice.'] },
    { name: 'Boerewors, pap and tomato relish', category: 'Dinner', serves: 4, time: '45 min',
      ingredients: [i('Boerewors', '1', 'kg'), i('Maize meal', '2', 'cup'), i('Onion', '1', 'pcs'), i('Chopped tomatoes', '1', 'can'), i('Sugar', '1', 'tsp')],
      steps: ['Bring 4 cups of salted water to the boil, stir in the maize meal, cover and cook on low for 25 minutes, stirring now and then.', 'Fry the onion, add the tomatoes and sugar, and simmer for 10 minutes.', 'Cook the boerewors in a pan or on the braai until done.', 'Serve the wors and pap with the relish.'] },
    { name: 'Oats porridge', category: 'Breakfast', serves: 2, time: '15 min',
      ingredients: [i('Oats', '1', 'cup'), i('Milk', '2', 'cup'), i('Honey', '2', 'tbsp'), i('Banana', '1', 'pcs')],
      steps: ['Heat the oats and milk, stirring, until thick (about 5 minutes).', 'Serve topped with sliced banana and honey.'] },
    { name: 'French toast', category: 'Breakfast', serves: 2, time: '15 min',
      ingredients: [i('Bread', '4', 'pcs'), i('Eggs', '2', 'pcs'), i('Milk', H, 'cup'), i('Butter', '1', 'tbsp'), i('Cinnamon', '1', 'pinch')],
      steps: ['Whisk the eggs, milk and cinnamon.', 'Dip each slice of bread in the mixture.', 'Fry in butter until golden on both sides.'] },
    { name: 'Toasted cheese and tomato', category: 'Lunch', serves: 2, time: '15 min',
      ingredients: [i('Bread', '4', 'pcs'), i('Cheese', '100', 'g'), i('Tomato', '1', 'pcs'), i('Butter', '2', 'tbsp')],
      steps: ['Butter the outside of the bread.', 'Fill with sliced cheese and tomato.', 'Toast in a pan or sandwich maker until golden and melted.'] },
    { name: 'Chicken mayo wraps', category: 'Lunch', serves: 4, time: '15 min',
      ingredients: [i('Wraps', '1', 'packet'), i('Chicken breasts', '250', 'g'), i('Mayonnaise', '3', 'tbsp'), i('Lettuce', '1', 'pcs'), i('Tomato', '2', 'pcs')],
      steps: ['Cook and shred the chicken, then mix with the mayonnaise.', 'Fill the wraps with chicken, lettuce and sliced tomato.', 'Roll up and serve.'] },
    { name: 'Butternut and carrot puree', category: 'Baby', serves: 4, time: '30 min',
      ingredients: [i('Butternut', '1', 'pcs'), i('Carrots', '2', 'pcs')],
      steps: ['Peel and cube the butternut and carrots.', 'Steam for 15 to 20 minutes until very soft.', 'Blend until smooth, adding a little of the cooking water.', 'Cool before serving. Freeze extra portions in an ice tray.'] },
    { name: 'Malva pudding', category: 'Dessert', serves: 6, time: '1 h',
      ingredients: [i('Flour', '1', 'cup'), i('Sugar', H1, 'cup'), i('Eggs', '1', 'pcs'), i('Apricot jam', '1', 'tbsp'), i('Bicarbonate of soda', '1', 'tsp'), i('Vinegar', '1', 'tsp'), i('Milk', H, 'cup'), i('Butter', H, 'cup'), i('Cream', '250', 'ml')],
      steps: ['Beat the egg with 1 cup of sugar and the jam until pale.', 'Melt 1 tbsp of the butter with the vinegar and milk. Mix into the egg with the flour and bicarb.', 'Bake in a greased dish at 180 °C for 40 minutes.', 'Heat the cream, the rest of the butter and sugar, and half a cup of hot water. Pour over the hot pudding.'] }
  ];
}

function addStarterRecipes() {
  const sh = recipesSheet_();
  return withLock_(() => {
    const last = sh.getLastRow(), have = {};
    if (last >= 2) sh.getRange(2, 2, last - 1, 1).getValues().forEach(v => { have[String(v[0]).trim().toLowerCase()] = true; });
    const rows = [];
    starterRecipes_().forEach(r => {
      if (have[r.name.toLowerCase()]) return;
      rows.push([Utilities.getUuid(), r.name, r.category, r.serves, r.time,
        JSON.stringify(r.ingredients), JSON.stringify(r.steps), 'PorterPilot', new Date()]);
    });
    if (rows.length) {
      sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
      logActivity_('added ' + rows.length + ' starter recipes');
    }
    return rows.length;
  });
}
