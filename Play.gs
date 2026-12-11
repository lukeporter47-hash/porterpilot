// ---------- Play: toddler activities & development planner ----------
var PLAY_HEADERS = ['Id', 'Name', 'Area', 'AgeFrom', 'AgeTo', 'Time', 'Needs', 'Steps', 'AddedBy'];
var PLAYLOG_HEADERS = ['Id', 'Date', 'ActivityId', 'Name', 'Area', 'Status', 'DoneBy', 'DoneAt', 'Note', 'PlannedBy'];
var PLAY_AREAS = ['Language', 'Cognitive', 'Fine motor', 'Gross motor', 'Sensory', 'Practical life', 'Pretend play'];

function playSheet_() { return ss_().getSheetByName('PlayActivities') || ensureSheet_('PlayActivities', PLAY_HEADERS); }
function playLogSheet_() { return ss_().getSheetByName('PlayLog') || ensureSheet_('PlayLog', PLAYLOG_HEADERS); }

function playRow_(sh, id) {
  const last = sh.getLastRow();
  if (last >= 2) {
    const ids = sh.getRange(2, 1, last - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  }
  throw new Error('That item has changed. Please refresh.');
}

function cleanPlay_(f) {
  const name = String(f.name || '').trim().slice(0, 80);
  if (!name) throw new Error('Please enter the activity name');
  const steps = (Array.isArray(f.steps) ? f.steps : []).map(s => String(s || '').trim().slice(0, 300)).filter(Boolean).slice(0, 15);
  return {
    name: name,
    area: PLAY_AREAS.indexOf(f.area) >= 0 ? f.area : 'Language',
    ageFrom: Math.max(0, Math.min(72, parseInt(f.ageFrom, 10) || 12)),
    ageTo: Math.max(0, Math.min(72, parseInt(f.ageTo, 10) || 18)),
    time: String(f.time || '10 min').slice(0, 20),
    needs: String(f.needs || '').trim().slice(0, 200),
    steps: steps
  };
}

function getPlayData() {
  const out = { library: [], plan: [] };
  const a = playSheet_(), an = a.getLastRow();
  if (an >= 2) a.getRange(2, 1, an - 1, PLAY_HEADERS.length).getValues().forEach((v, i) => {
    if (!v[0] || !v[1]) return;
    let steps = []; try { steps = JSON.parse(v[7] || '[]'); } catch (e) {}
    out.library.push({ row: i + 2, id: String(v[0]), name: String(v[1]), area: String(v[2] || ''),
      ageFrom: Number(v[3]) || 0, ageTo: Number(v[4]) || 0, time: String(v[5] || ''), needs: String(v[6] || ''),
      steps: steps, by: String(v[8] || '') });
  });
  out.library.sort((x, y) => x.area.localeCompare(y.area) || x.name.localeCompare(y.name));
  const l = playLogSheet_(), ln = l.getLastRow();
  const from = dayStr_(new Date(Date.now() - 7 * 86400000));
  if (ln >= 2) l.getRange(2, 1, ln - 1, PLAYLOG_HEADERS.length).getValues().forEach(v => {
    if (!v[0]) return;
    const ds = dateCell_(v[1]);
    if (!ds || ds < from) return;
    out.plan.push({ id: String(v[0]), date: ds, activityId: String(v[2] || ''), name: String(v[3] || ''),
      area: String(v[4] || ''), done: String(v[5]) === 'Done', by: String(v[6] || ''), note: String(v[8] || '') });
  });
  out.plan.sort((x, y) => x.date < y.date ? 1 : x.date > y.date ? -1 : 0);
  return out;
}

function addPlayActivity(f) {
  const r = cleanPlay_(f), sh = playSheet_();
  return withLock_(() => {
    sh.appendRow([Utilities.getUuid(), r.name, r.area, r.ageFrom, r.ageTo, r.time, r.needs, JSON.stringify(r.steps), who_()]);
    return true;
  });
}

function updatePlayActivity(id, f) {
  const r = cleanPlay_(f), sh = playSheet_();
  return withLock_(() => {
    sh.getRange(playRow_(sh, id), 2, 1, 7).setValues([[r.name, r.area, r.ageFrom, r.ageTo, r.time, r.needs, JSON.stringify(r.steps)]]);
    return true;
  });
}

function deletePlayActivity(id) {
  const sh = playSheet_();
  return withLock_(() => { sh.deleteRow(playRow_(sh, id)); return true; });
}

function planPlayActivity(id, ds) {
  ds = String(ds || dayStr_(new Date()));
  if (!/^\d{4}-\d{2}-\d{2}$/.test(ds)) throw new Error('Please pick a date');
  const a = playSheet_(), l = playLogSheet_();
  return withLock_(() => {
    const v = a.getRange(playRow_(a, id), 1, 1, 3).getValues()[0];
    l.appendRow([Utilities.getUuid(), Utilities.parseDate(ds, tz_(), 'yyyy-MM-dd'), String(v[0]), String(v[1]), String(v[2]), 'Planned', '', '', '', who_()]);
    logActivity_('planned the play activity ' + v[1]);
    return true;
  });
}

function completePlayActivity(logId, note) {
  const l = playLogSheet_();
  return withLock_(() => {
    const at = playRow_(l, logId);
    l.getRange(at, 6, 1, 4).setValues([['Done', who_(), new Date(), String(note || '').trim().slice(0, 300)]]);
    logActivity_('did the play activity ' + l.getRange(at, 4).getValue());
    return true;
  });
}

function undoPlayActivity(logId) {
  const l = playLogSheet_();
  return withLock_(() => { l.getRange(playRow_(l, logId), 6, 1, 4).setValues([['Planned', '', '', '']]); return true; });
}

function removePlannedPlay(logId) {
  const l = playLogSheet_();
  return withLock_(() => { l.deleteRow(playRow_(l, logId)); return true; });
}

// ---------- Starter pack: 12 to 18 months (version 2) ----------
// The activities themselves are in starterPlayA_() and starterPlayB_() below.
function playItem_(name, area, time, needs, steps, from, to) {
  return { name: name, area: area, time: time, needs: needs, steps: steps, ageFrom: from || 12, ageTo: to || 18 };
}

function starterPlay_() { return starterPlayA_().concat(starterPlayB_()); }

function addStarterPlay() {
  const sh = playSheet_();
  return withLock_(() => {
    // Remove the old starter pack (version 1) so it is replaced, keeping anything you added yourself
    const lastAll = sh.getLastRow();
    if (lastAll >= 2) {
      const by = sh.getRange(2, 9, lastAll - 1, 1).getValues();
      for (let i = by.length - 1; i >= 0; i--) if (String(by[i][0]) === 'PorterPilot') sh.deleteRow(i + 2);
    }
    const last = sh.getLastRow(), have = {};
    if (last >= 2) sh.getRange(2, 2, last - 1, 1).getValues().forEach(v => { have[String(v[0]).trim().toLowerCase()] = true; });
    const rows = [];
    starterPlay_().forEach(r => {
      if (have[r.name.toLowerCase()]) return;
      rows.push([Utilities.getUuid(), r.name, r.area, r.ageFrom, r.ageTo, r.time, r.needs, JSON.stringify(r.steps), 'PorterPilot v2']);
    });
    if (rows.length) {
      sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
      logActivity_('added ' + rows.length + ' starter play activities');
    }
    return rows.length;
  });
}

// ---------- Activities part 1: Language, Cognitive, Fine motor ----------
function starterPlayA_() {
  const P = playItem_;
  return [
    // ===== LANGUAGE =====
    P('Animal sounds', 'Language', '10 min', 'Toy animals or an animal picture book',
      ['Hold up one animal at a time and make its sound.', 'Ask "What does the cow say?" and wait a few seconds.', 'Cheer any sound they try, even if it is not perfect.']),
    P('Body-part naming', 'Language', '5 min', 'Nothing',
      ['Touch your nose and say "nose", then gently touch theirs.', 'Do the same with eyes, ears, mouth, tummy and toes.', 'Ask "Where is your nose?" and let them point.']),
    P('Family photo naming', 'Language', '10 min', 'Printed family photos, or photos on a phone',
      ['Show one photo at a time and say who it is: "That is Granny!"', 'Ask "Where is Daddy?" and let them point.', 'Talk about what the person is doing in the photo.']),
    P('Picture-book reading', 'Language', '10 min', 'Sturdy board books with clear pictures',
      ['Sit close together and let them help turn the pages.', 'Point to the pictures and name them slowly.', 'Read the same favourite books often. Repetition builds words.'], 12, 24),
    P('Simple one-step instructions', 'Language', '5 min', 'A few familiar toys',
      ['Give one clear instruction, such as "Give me the ball."', 'Help by pointing or showing them if needed.', 'Say thank you and clap when they do it.']),
    P('Sound imitation', 'Language', '5 min', 'Nothing',
      ['Make simple sounds: "ba-ba", "ma-ma", a kiss, a cough.', 'Wait for them to copy you.', 'Copy their sounds back too, like a little conversation.']),
    P('Naming household objects', 'Language', '10 min', 'Everyday items around the house',
      ['Walk around together and touch safe objects: door, chair, cup, light.', 'Say each name clearly two or three times.', 'Later, ask "Where is the chair?" and let them show you.']),
    P('Singing action songs', 'Language', '10 min', 'Nothing, or music',
      ['Sing songs with actions, like "Wheels on the Bus" or "If You are Happy and You Know It".', 'Do the actions slowly so they can copy.', 'Pause before an action so they can join in.'], 12, 24),
    P('Point-and-name game', 'Language', '5 min', 'A picture book or pictures on the wall',
      ['Point to something and name it.', 'Then say "Show me the dog" and let them point.', 'Swap roles: when they point, you say the name.']),
    P('"Where is it?" game', 'Language', '5 min', '3 or 4 favourite toys, all in view',
      ['Put a few toys in front of them where they can see them all.', 'Ask "Where is the ball?" and wait for them to look or point.', 'Celebrate, then ask about another toy.']),
    P('Phone chat: hello and bye-bye', 'Language', '5 min', 'A toy phone',
      ['Hold the phone to your ear and say "Hello!", then "Bye-bye!" with a wave.', 'Hand them the phone and encourage them to copy.', 'Have a short pretend chat, pausing for their turn.']),
    P('Repeating familiar words', 'Language', '5 min', 'Nothing',
      ['Pick words they hear every day: milk, more, ball, up, bye.', 'Say the word clearly while showing the thing or doing the action.', 'Repeat it often through the day and praise every attempt.']),
    P('Naming foods at mealtimes', 'Language', '10 min', 'Their meal',
      ['Name each food as you put it on the plate.', 'Talk about colours and tastes: "Yellow banana. Yum!"', 'Ask "More?" and wait for a sound or a sign.']),
    P('Describing everyday activities', 'Language', '10 min', 'Nothing',
      ['Talk through what you are doing: "Now we put on your socks."', 'Use short, simple sentences.', 'Do this during nappy changes, dressing and bath time.'], 12, 24),
    P('Nursery rhyme actions', 'Language', '10 min', 'Nothing',
      ['Say rhymes like "Twinkle, Twinkle" or "Pat-a-cake" with hand actions.', 'Gently hold their hands to help with the actions at first.', 'Repeat the same rhymes so they learn what comes next.']),

    // ===== COGNITIVE =====
    P('Posting game', 'Cognitive', '10 min', 'A container with a slot in the lid, and large plastic lids or blocks',
      ['Show them how to push one piece through the slot.', 'Let them work out how to post the rest.', 'Open it, tip it out and start again. Only use pieces too big to swallow.']),
    P('Shape sorter', 'Cognitive', '10 min', 'A chunky shape sorter toy',
      ['Start with just one shape, usually the circle.', 'Show them how it fits, then let them try.', 'Add more shapes as they get the idea.'], 15, 24),
    P('Simple puzzles', 'Cognitive', '10 min', 'A chunky puzzle with 2 to 4 pieces',
      ['Take out one piece and help them put it back.', 'Name the picture on each piece.', 'Let them try on their own, helping only when needed.'], 15, 24),
    P('Hide-and-find', 'Cognitive', '5 min', 'A favourite toy (too big to swallow) and a cup or cloth',
      ['Let them watch you hide the toy under the cup or cloth.', 'Ask "Where did it go?"', 'Celebrate when they find it, then hide it in a new spot.']),
    P('Matching pictures', 'Cognitive', '10 min', 'Pairs of simple matching picture cards',
      ['Start with just two pairs.', 'Show one card and help them find the one that looks the same.', 'Say "Same!" every time they make a match.'], 18, 30),
    P('Object matching', 'Cognitive', '10 min', 'Pairs of everyday items, like 2 spoons, 2 socks and 2 cups',
      ['Put one of each pair in front of them.', 'Hand them the other item and ask "Where is the same one?"', 'Help them put the pairs together.'], 15, 24),
    P('Sorting by colour', 'Cognitive', '10 min', 'Large blocks or balls in 2 colours, and 2 bowls',
      ['Start with just two colours.', 'Put one red item in one bowl and one blue item in the other.', 'Hand them the rest and help them sort.'], 18, 30),
    P('Sorting by type', 'Cognitive', '10 min', 'A mix of large blocks and soft toys, and 2 baskets',
      ['Show them: "Blocks go here, teddies go there."', 'Hand them one item at a time.', 'Praise them when they choose the right basket.'], 18, 30),
    P('Big and small', 'Cognitive', '10 min', 'A big and a small version of the same thing, like two balls',
      ['Hold up both and say "big" and "small" with matching voices.', 'Ask them to give you the big one.', 'Try it with other pairs: cups, spoons, teddies.'], 15, 24),
    P('Stacking cups', 'Cognitive', '10 min', 'Stacking cups or plastic containers',
      ['Build a small tower of 2 or 3 cups.', 'Let them knock it down and laugh together.', 'Help them build it again, one cup at a time.'], 12, 24),
    P('Nesting bowls', 'Cognitive', '10 min', '3 or 4 plastic bowls of different sizes',
      ['Show how the small bowl fits inside the big one.', 'Let them try to fit them together.', 'If one does not fit, help them try a different bowl.']),
    P('Container exploration', 'Cognitive', '10 min', 'A few safe containers with lids, and toys to put inside',
      ['Put a toy inside a container and close the lid.', 'Let them work out how to open it and find the toy.', 'Use different containers: boxes, tubs, bags.']),
    P('Cause-and-effect toys', 'Cognitive', '10 min', 'Pop-up toys, toys with sound buttons, or a drum',
      ['Show them how pressing or hitting makes something happen.', 'Let them try, and react with excitement.', 'Say what happened: "You pushed it and it popped up!"']),
    P('Toy treasure hunt', 'Cognitive', '10 min', '3 or 4 favourite toys',
      ['Let them watch you hide the toys in easy places nearby.', 'Ask "Where is teddy?" and help them search.', 'Make the hiding spots a little harder as they get better.']),
    P('Simple memory games', 'Cognitive', '5 min', '2 cups and a toy (too big to swallow)',
      ['Hide the toy under one of the two cups while they watch.', 'Wait a few seconds, then ask them to find it.', 'Slowly make the wait a little longer.'], 15, 24),

    // ===== FINE MOTOR =====
    P('Chunky crayons', 'Fine motor', '10 min', 'Chunky crayons and a large sheet of paper taped to the table',
      ['Show them how to hold a crayon and make marks.', 'Let them scribble freely. Every mark counts.', 'Stay close, as crayons may go in the mouth.']),
    P('Stacking blocks', 'Fine motor', '10 min', 'Large soft or wooden blocks',
      ['Stack two blocks and let them add a third.', 'Let them knock the tower down.', 'Count the blocks out loud as you stack.'], 12, 24),
    P('Nesting cups', 'Fine motor', '10 min', 'A set of nesting cups',
      ['Hand them one cup at a time to fit inside the next.', 'Focus on picking up and letting go gently.', 'Then take them apart one by one.']),
    P('Posting objects', 'Fine motor', '10 min', 'A tub with a large hole in the lid, and large pom-poms or blocks',
      ['Show them how to pinch an object and push it through the hole.', 'Let them post as many as they like.', 'Only use objects too big to swallow, and count them before and after.']),
    P('Turning book pages', 'Fine motor', '5 min', 'Board books with thick pages',
      ['Let them hold the book on their lap.', 'Lift a page slightly to help them get a grip.', 'Let them turn the pages, even if they skip some.']),
    P('Large knob puzzles', 'Fine motor', '10 min', 'A wooden puzzle with large knobs',
      ['Show them how to hold the knob and lift the piece out.', 'Help them line it up to put it back.', 'Name each picture as they work.'], 15, 24),
    P('Opening and closing containers', 'Fine motor', '10 min', 'Plastic tubs with easy lids, and a toy to hide',
      ['Put a toy inside and close the lid loosely.', 'Let them pull the lid off to find it.', 'Show them how to put the lid back on.']),
    P('Scooping and transferring', 'Fine motor', '10 min', 'Two bowls, a large spoon, and dry pasta or cereal',
      ['Show them how to scoop from one bowl into the other.', 'Let them try. Spills are part of learning.', 'Stay close, and pack away any small pieces afterwards.'], 15, 24),
    P('Sponge squeezing', 'Fine motor', '10 min', 'A sponge and two shallow bowls, one with a little water',
      ['Show them how to dip the sponge and squeeze it into the empty bowl.', 'Let them squeeze with both hands.', 'Never leave them alone with water.']),
    P('Tape peeling', 'Fine motor', '10 min', 'Masking tape stuck loosely on a table or tray',
      ['Stick a few short strips down with one end folded up.', 'Show them how to pinch the end and peel.', 'Stay with them the whole time and throw used tape away straight away.'], 15, 24),
    P('Large stickers', 'Fine motor', '10 min', 'Large stickers and paper',
      ['Lift the edge of each sticker to make it easier.', 'Let them peel it off and stick it on the paper.', 'Stay with them the whole time, as stickers can be a choking hazard.'], 15, 24),
    P('Placing objects in baskets', 'Fine motor', '10 min', 'A basket and some large toys',
      ['Show them how to pick up a toy and drop it in.', 'Cheer each one: "In it goes!"', 'Tip it out and play again.']),
    P('Toy feeding with a spoon', 'Fine motor', '10 min', 'A teddy, a bowl and a large spoon',
      ['Show them how to scoop from the bowl and bring the spoon to teddy.', 'Let them practise the scooping action.', 'Talk about it: "Teddy is hungry!"']),
    P('Large stacking rings', 'Fine motor', '10 min', 'A stacking ring toy with large rings',
      ['Show them how to put a ring over the pole.', 'Let them take the rings off and put them back on.', 'Do not worry about the order yet.'])
  ];
}

// ---------- Activities part 2: Gross motor, Sensory, Practical life, Pretend play ----------
function starterPlayB_() {
  const P = playItem_;
  return [
    // ===== GROSS MOTOR =====
    P('Ball rolling', 'Gross motor', '10 min', 'A soft ball',
      ['Sit facing each other with legs apart.', 'Roll the ball to them and say "Your turn!"', 'Cheer each time they push it back.']),
    P('Ball kicking', 'Gross motor', '10 min', 'A large soft ball, and a clear space',
      ['Hold their hands so they can balance.', 'Put the ball by their foot and show them a gentle kick.', 'Chase it together and try again.'], 15, 24),
    P('Dancing', 'Gross motor', '10 min', 'Music',
      ['Play cheerful music and dance together.', 'Bounce, sway, clap and stomp. They will copy you.', 'Stop the music now and then and freeze for fun.'], 12, 24),
    P('Indoor obstacle course', 'Gross motor', '15 min', 'Cushions, pillows, a low box and a blanket',
      ['Set up a short route on a soft floor, away from sharp furniture edges.', 'Help them crawl over cushions, under the blanket and round the box.', 'Stay within reach the whole time.'], 12, 24),
    P('Walking treasure hunt', 'Gross motor', '15 min', 'A few favourite toys placed around a room',
      ['Place toys around the room at their height.', 'Hold their hand and walk together to find each one.', 'As their walking gets steadier, let them lead.']),
    P('Crawling through tunnels', 'Gross motor', '10 min', 'A play tunnel, or a large open box',
      ['Sit at the other end and call their name.', 'Roll a ball through to tempt them in.', 'Cheer when they come out the other side.']),
    P('Cushion stepping', 'Gross motor', '10 min', 'Firm cushions on a soft carpet',
      ['Lay cushions in a row on carpet, never on a hard floor.', 'Hold both their hands and help them step from one to the next.', 'Go slowly. This builds balance.'], 15, 24),
    P('Follow-the-leader', 'Gross motor', '10 min', 'Nothing',
      ['Do simple moves: walk, clap, crouch, wave.', 'Say each move out loud as you do it.', 'Then let them lead, and copy them.'], 15, 24),
    P('Stomp-and-clap', 'Gross motor', '5 min', 'Music or a drum',
      ['Stomp your feet and clap to a beat.', 'Hold their hands and stomp together.', 'Go fast, then slow, and watch them copy.'], 15, 24),
    P('Garden exploration', 'Gross motor', '20 min', 'A safe garden area',
      ['Check the area first for sharp objects, animal mess and unsafe plants.', 'Walk together and let them touch grass, leaves and bark.', 'Name what they find, and wash hands afterwards.'], 12, 24),
    P('Push toys', 'Gross motor', '15 min', 'A sturdy push walker or a large empty box',
      ['Show them how to push the toy across the floor.', 'Clear a path with no steps or sliding rugs.', 'Walk beside them and cheer them on.']),
    P('Pull toys', 'Gross motor', '10 min', 'A pull-along toy with a short string',
      ['Show them how to pull the toy while walking.', 'Keep the string short, and put the toy away after play.', 'Walk together and talk about where the toy is going.'], 15, 24),
    P('Safe climbing practice', 'Gross motor', '10 min', 'A low, sturdy step or soft play block, on a soft floor',
      ['Let them climb up and down the low step.', 'Show them how to come down backwards, feet first.', 'Stay right next to them the whole time.'], 12, 24),
    P('Bubble chasing', 'Gross motor', '10 min', 'A bottle of bubbles',
      ['An adult blows the bubbles and keeps the bottle out of reach.', 'Encourage them to chase, pop and clap the bubbles.', 'Play outside or on a non-slip floor.']),
    P('Outdoor free play', 'Gross motor', '30 min', 'A safe, fenced outdoor area, a hat and sunscreen',
      ['Check the area for hazards first, including any pool or water.', 'Let them explore freely with you close by.', 'Use a hat and shade, and offer water often.'], 12, 24),

    // ===== SENSORY =====
    P('Water and cups', 'Sensory', '15 min', 'A shallow tub with a little water, and some cups',
      ['Sit together outside or on a towel.', 'Show them how to fill and pour.', 'Never leave them alone near water, even for a moment.'], 12, 24),
    P('Sponge water play', 'Sensory', '15 min', 'Sponges and a shallow tub with a little water',
      ['Let them dip the sponges and feel them get heavy.', 'Squeeze water over their hands and talk about it: "Wet! Cold!"', 'Stay with them the whole time.']),
    P('Texture basket', 'Sensory', '10 min', 'A basket of safe items: a soft cloth, a wooden spoon, a sponge, a soft brush',
      ['Let them take the items out one by one.', 'Name each texture: soft, hard, rough, smooth.', 'Check that nothing is small enough to swallow.']),
    P('Cooked pasta exploration', 'Sensory', '15 min', 'Soft cooked pasta, cooled, on a tray',
      ['Cook the pasta until soft, cool it, and toss it in a little oil.', 'Let them squish, pick up and drop it.', 'It is safe if a bit gets eaten. Stay close.']),
    P('Yoghurt painting', 'Sensory', '15 min', 'Plain yoghurt, a few drops of food colouring, and a tray',
      ['Mix the colours in small bowls.', 'Let them paint with their fingers on the tray.', 'It is safe if it goes in their mouth.']),
    P('Taste-safe finger painting', 'Sensory', '15 min', 'Paint made from flour, water and food colouring, and paper',
      ['Mix flour and water into a thick paste and add colour.', 'Tape the paper to the table, or use a tray.', 'Let them spread it with their hands, then wash up together.']),
    P('Ice exploration', 'Sensory', '10 min', 'A large block of ice frozen in a tub, with big toys frozen inside',
      ['Use one big block of ice only, never small cubes or chips.', 'Let them touch it, slide it and watch it melt.', 'Stay right next to them the whole time.'], 15, 24),
    P('Sand exploration', 'Sensory', '15 min', 'Clean play sand in a tub, with cups and spoons',
      ['Let them dig, pour and scoop.', 'Gently stop them putting sand in their mouth.', 'Wash hands and brush off the sand afterwards.'], 15, 24),
    P('Mud kitchen', 'Sensory', '20 min', 'Old pots, spoons, soil and water, outside',
      ['Mix soil and water into mud in a pot.', 'Let them stir, scoop and "cook".', 'Watch for mud going in the mouth, and wash hands well afterwards.'], 15, 24),
    P('Leaf exploration', 'Sensory', '10 min', 'A few large leaves from plants you know are safe',
      ['Collect a few big leaves together.', 'Let them crunch, wave and feel them.', 'Keep leaves out of their mouth, and wash hands afterwards.']),
    P('Nature basket', 'Sensory', '10 min', 'A basket of large natural items: pine cones, big shells, smooth stones too big to swallow',
      ['Check that every item is clean and too big to swallow.', 'Let them take things out and feel them.', 'Name each one together.']),
    P('Sound basket', 'Sensory', '10 min', 'Things that make noise: a shaker, a rattle, crinkly paper, a pot and wooden spoon',
      ['Make a sound with one item, then let them try.', 'Talk about the sounds: loud, soft, jingly.', 'Check that everything is safe to go in the mouth.']),
    P('Sealed sensory bags', 'Sensory', '10 min', 'A zip bag with hair gel and a few large items, sealed with strong tape',
      ['Fill a zip bag with gel and a few large items, then tape it shut on all sides.', 'Tape it to the table or floor and let them press and squish.', 'Check the seal for leaks before every use, and stay close.']),
    P('Texture matching', 'Sensory', '10 min', 'Pairs of fabric squares, such as two soft and two rough',
      ['Let them feel one square at a time.', 'Help them find the one that feels the same.', 'Say the texture word each time.'], 18, 30),

    // ===== PRACTICAL LIFE =====
    P('Feed Teddy', 'Practical life', '10 min', 'A teddy, a plastic cup and a spoon',
      ['Show them how to "feed" teddy and give it a drink.', 'Let them copy you.', 'Talk about it: "Teddy is eating. Yum!"']),
    P('Toy washing', 'Practical life', '15 min', 'Plastic toys, a tub with a little soapy water, and a cloth',
      ['Let them dip and scrub the toys.', 'Help them dry the toys with a cloth.', 'Never leave them alone with water.']),
    P('Little chef helper', 'Practical life', '15 min', 'A bowl, a spoon, and safe ingredients to stir',
      ['Seat them safely, well away from the stove, hot food and knives.', 'Let them stir, pour and tip in ingredients you have measured out.', 'Name each ingredient as it goes in.'], 15, 24),
    P('Put toys away', 'Practical life', '5 min', 'A toy basket',
      ['Make tidying a game: "Ball goes in the basket!"', 'Hand them toys one at a time to put away.', 'Sing a tidy-up song while you work.']),
    P('Carry laundry', 'Practical life', '5 min', 'A few light, soft items of clothing',
      ['Give them one or two light items to carry.', 'Walk together to the laundry basket.', 'Thank them for helping.']),
    P('Wipe table', 'Practical life', '5 min', 'A small damp cloth',
      ['Give them the cloth after a meal.', 'Show them how to wipe in circles.', 'Praise the effort, not the result.']),
    P('Put clothes in basket', 'Practical life', '5 min', 'A laundry basket',
      ['After undressing, hand them their clothes.', 'Let them drop each item in the basket.', 'Name each item: "Socks in!"']),
    P('Help put shoes away', 'Practical life', '5 min', 'Their shoes and a low shelf or box',
      ['Show them where the shoes live.', 'Let them carry their shoes there.', 'Make it part of the routine every time you come home.']),
    P('Help unpack safe groceries', 'Practical life', '10 min', 'Light, unbreakable groceries, like packets and fruit',
      ['Hand them safe items only: no glass, cans or cleaning products.', 'Let them carry items to the cupboard.', 'Name each item as they carry it.'], 15, 24),
    P('Wash hands', 'Practical life', '5 min', 'A sturdy step, soap and a towel',
      ['Help them stand safely at the sink.', 'Wet, soap, rub and rinse together while singing a short song.', 'Check the water is warm, not hot.']),
    P('Practise using a spoon', 'Practical life', '15 min', 'A small spoon and a bowl of thick, easy food like yoghurt',
      ['Load the spoon and let them bring it to their mouth.', 'Let them try scooping on their own too.', 'Expect mess. It is how they learn.']),
    P('Practise drinking from a cup', 'Practical life', '10 min', 'A small open cup or free-flow cup, with a little water',
      ['Put just a little water in the cup.', 'Help them hold it with both hands and tip it slowly.', 'Do this sitting down, and expect spills.']),
    P('Help prepare snacks', 'Practical life', '10 min', 'Soft fruit or bread, and a bowl',
      ['Let them wash fruit, tear soft bread, or put pieces in a bowl.', 'Keep knives and anything hot well away from them.', 'Cut food into safe sizes for their age before eating together.'], 15, 24),
    P('Water plants', 'Practical life', '10 min', 'A small watering can with a little water',
      ['Show them how to tip the can over the plant.', 'Let them water a few pots or a garden patch.', 'Stay with them near water, and away from any pool.'], 15, 24),
    P('Put books on shelf', 'Practical life', '5 min', 'Board books and a low shelf',
      ['Hand them books one at a time after reading.', 'Show them where the books go.', 'Praise them for tidying up.']),

    // ===== PRETEND PLAY =====
    P('Tea party', 'Pretend play', '15 min', 'Plastic cups, plates and teddies',
      ['Set out cups and plates for the teddies.', 'Pretend to pour and sip: "Mmm, tea!"', 'Let them serve the teddies, and you.'], 15, 24),
    P('Feed baby doll', 'Pretend play', '10 min', 'A baby doll, a spoon and a toy bottle',
      ['Show them how to feed and burp the doll.', 'Let them copy you.', 'Talk about caring: "Baby is hungry."'], 15, 24),
    P('Toy animal farm', 'Pretend play', '15 min', 'Toy farm animals and a box as a barn',
      ['Make animal sounds as you move the animals around.', 'Put the animals "to bed" in the barn.', 'Let them lead the play.'], 15, 24),
    P('Toy doctor', 'Pretend play', '10 min', 'A toy doctor kit and a teddy',
      ['Pretend teddy is sick and needs a check-up.', 'Listen to teddy with the toy stethoscope.', 'Let them take a turn being the doctor.'], 18, 30),
    P('Toy kitchen', 'Pretend play', '15 min', 'Toy pots, pans and play food',
      ['Pretend to cook and stir.', 'Offer them a taste: "Is it hot? Blow!"', 'Let them cook for you.'], 15, 24),
    P('Pretend shopping', 'Pretend play', '15 min', 'A basket and a few safe groceries or toy food',
      ['Lay items on the floor like a shop.', 'Take turns putting things in the basket.', 'Pretend to pay, and say thank you.'], 18, 30),
    P('Toy telephone', 'Pretend play', '5 min', 'A toy phone',
      ['Pretend to call someone they know: "Hello Granny!"', 'Hand them the phone and wait for them to "talk".', 'Say bye-bye and wave together.'], 12, 24),
    P('Teddy bedtime', 'Pretend play', '10 min', 'A teddy, a small blanket and a book',
      ['Say "It is bedtime for teddy."', 'Tuck teddy in and "read" a short story.', 'Whisper "Goodnight, teddy."'], 15, 24),
    P('Toy car wash', 'Pretend play', '15 min', 'Plastic toy cars, a tub with a little soapy water, and a sponge',
      ['Scrub the cars with the sponge.', 'Rinse and dry them with a cloth.', 'Never leave them alone with water.'], 15, 24),
    P('Pretend picnic', 'Pretend play', '15 min', 'A blanket, plastic plates, and toy or real snacks',
      ['Lay out the blanket inside or outside.', 'Set places for the teddies and family.', 'Share pretend or real snacks together.'], 15, 24)
  ];
}
