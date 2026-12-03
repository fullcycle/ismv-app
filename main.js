
(function(){
  var reduceMotion = window.matchMedia('(prefers-reduced-motion: reduce)').matches;

  /* ---------- Date, heure et salutation ---------- */
  var whenEl = document.getElementById('when');
  var helloEl = document.getElementById('hello-word');
  var dayFmt = new Intl.DateTimeFormat('fr-BE', {weekday:'long', day:'numeric', month:'long'});
  function renderWhen(){
    var d = new Date();
    var day = dayFmt.format(d);
    whenEl.textContent = day.charAt(0).toUpperCase() + day.slice(1) + ', ' + d.getHours() + ' h ' + String(d.getMinutes()).padStart(2, '0');
    helloEl.textContent = (d.getHours() >= 18 || d.getHours() < 5) ? 'Bonsoir' : 'Bonjour';
  }
  renderWhen();
  setInterval(renderWhen, 20000);

  /* ---------- Barre « Je veux… » ---------- */
  // Mots qui orientent vers chaque outil (sans accents). Poids 2 = mot fort, 1 = indice.
  var intents = {
    presence: {strong:['presence','presences','present','presents','absent','absents','absence','absences','appel','retard','retards','cabanga','prise de presence'], weak:['eleve','eleves','liste','cocher','classe']},
    bulletins: {strong:['bulletin','bulletins','note','notes','cote','cotes','points','resultat','resultats','evaluation','evaluations','moyenne','moyennes','bulrezo','deliberation','conseil de classe'], weak:['encoder','encodage','examen','examens']},
    documents: {strong:['document','documents','roi','reglement','frais','rembourse','remboursement','defraiement','formulaire','formulaires','pdf','note de frais','deplacement'], weak:['telecharger','papier','papiers']},
    mail: {strong:['mail','mails','email','emails','courriel','courriels','messagerie','outlook','boite mail'], weak:['message','messages','ecrire']},
    teams: {strong:['teams','microsoft teams','canaux'], weak:['equipes','collegues']},
    agenda: {strong:['horaire','horaires','emploi du temps','planning','agenda'], weak:['cours','heure','heures','semaine','journee']},
    repairs: {strong:['reparation','reparations','reparer','casse','cassee','store','stores','volet','porte','fenetre','vitre','chauffage','radiateur','lumiere','lampe','neon','ampoule','robinet','fuite','serrure','travaux','ouvrier','ouvriers','equipe technique','prise electrique','toilette','toilettes','wc','chaise','table','armoire','plafond'], weak:['froid','chaud','eau','cle','meuble','banc','tableau','entretien','technique','prise','abime','abimee']},
    it: {strong:['maintenance','maintenance informatique','informatique','ordinateur','ordinateurs','ordi','pc','portable','projecteur','beamer','ecran','imprimante','imprim','wifi','wi fi','internet','reseau','connexion','mot de passe','mots de passe','password','identifiant','souris','clavier','tbi','tableau interactif','logiciel','bug','virus','tablette','cle usb','camera','micro','haut parleur','scanner'], weak:['compte','son','video','panne','bloque','marche pas']}
  };
  var extraKeywords = {
    presence:['étudiant','étudiants','élève','élèves','effectif','appel de classe','liste de mes élèves','liste des élèves','ma classe','mes classes','qui est absent','qui est présent','encoder les absences','prendre les présences','faire l’appel','justifier une absence'],
    bulletins:['mes notes','mes points','mes cotes','cotation','coter','évaluer','évaluations','résultats des élèves','bulletin scolaire','bulrézo','bullréseau'],
    documents:['mes documents','mes fichiers','formulaires administratifs','règlement intérieur','règlement d’ordre intérieur','note de frais','notes de frais','indemnité','indemnités','kilométrique','kilométriques','rembourser','remboursements','défraiements','document pdf','téléchargement','attestation','attestations'],
    mail:['e mail','e mails','courrier','courriers','boîte de réception','boîte mail','envoyer un message','lire mes messages'],
    teams:['ouvrir teams','mes equipes','ouvrir microsoft teams'],
    agenda:['mon emploi du temps','mon planning','mes horaires','mon horaire','calendrier','calendriers','prochain cours','horaire des cours'],
    repairs:['réparation','réparations','réparer','cassé','cassés','cassée','cassées','abîmé','abîmés','ouvrier','ouvrière','ouvrières','éclairage','électricité','sanitaire','sanitaires','équipe technique','maintenance','porte bloquée'],
    it:['aide informatique','service informatique','assistance','assistance informatique','support informatique','dépannage','dépanner','ticket','tickets','sharepoint','liste des demandes','problème informatique','ordinateur en panne','imprimante en panne','réinitialiser','connexion wifi','wi-fi','accès compte','vidéoprojecteur','vidéoprojecteurs','beamer','mot de passe oublié','écran noir']
  };
  Object.keys(extraKeywords).forEach(function(id){intents[id].strong=intents[id].strong.concat(extraKeywords[id].map(norm));});
  var stop = ['je','veux','voudrais','dois','le','la','les','un','une','des','de','du','d','l','j','mon','ma','mes','a','au','aux','et','en','pour','qui','que','est','ne','pas','plus','faire','voir','ouvrir','il','elle','on','y','ce','cet','cette','dans','sur','avec','me','m','se','s','c','ca','mais','ou','par','tout','tous'];
  function norm(s){
    return s.toLowerCase().replace(/œ/g,'oe').replace(/æ/g,'ae').normalize('NFD').replace(/[̀-ͯ]/g, '')
      .replace(/[^a-z0-9]+/g, ' ').replace(/\s+/g, ' ').trim();
  }
  function near(a,b){
    if(a.length < 5 || Math.abs(a.length-b.length)>1)return false;
    if(a.length===b.length){var positions=[];for(var n=0;n<a.length;n++)if(a[n]!==b[n])positions.push(n);return positions.length===1||(positions.length===2&&positions[1]===positions[0]+1&&a[positions[0]]===b[positions[1]]&&a[positions[1]]===b[positions[0]]);}
    var short=a.length<b.length?a:b,long=a.length<b.length?b:a,i=0,j=0,errors=0;
    while(i<short.length&&j<long.length){if(short[i]===long[j]){i++;j++;}else{errors++;j++;if(errors>1)return false;}}return true;
  }
  function scoreOf(intent, query, tokens){
    var s = 0, padded = ' ' + query + ' ';
    [['strong', 2], ['weak', 1]].forEach(function(pair){
      intent[pair[0]].forEach(function(kw){
        var w = pair[1];
        if (kw.indexOf(' ') > -1) { if (padded.indexOf(' ' + kw + ' ') > -1) s += w + 2; return; }
        for (var i = 0; i < tokens.length; i++) {
          var t = tokens[i];
          if (t === kw) { s += w; return; }
          if (t.length >= 2 && kw.indexOf(t) === 0) { s += w * 0.6; return; }
          if (kw.length >= 4 && t.indexOf(kw) === 0) { s += w * 0.9; return; }
          if (near(t,kw)) {s += w * 0.35;return;}
        }
      });
    });
    return s;
  }

  var board = document.getElementById('board');
  var tiles = Array.prototype.slice.call(board.querySelectorAll('[data-intent]'));
  var boardLayout = Array.prototype.slice.call(board.children);
  var q = document.getElementById('q');
  var go = document.getElementById('intent-go');
  var hint = document.getElementById('intent-hint');
  var defaultHint = hint.textContent;
  var best = null;
  var suggestions = document.getElementById('intent-suggestions');
  var destination = document.createElement('p');destination.className='search-destination';destination.hidden=true;destination.setAttribute('aria-live','polite');board.before(destination);
  tiles.forEach(function(tile){var marker=document.createElement('span');marker.className='search-marker';marker.textContent='C’est ici';marker.setAttribute('aria-hidden','true');tile.append(marker);});
  var ranked = [], active = 0;
  var primaryTile = null;
  function showPrimary(tile){
    var chosen=tile||tiles[0];
    if(primaryTile===chosen)return;
    primaryTile=chosen;
    var order=tiles.slice();
    var index=tile?tiles.indexOf(tile):0;
    if(index<0)index=0;
    if(index>0){order[0]=tile;order[index]=tiles[0];}
    order.forEach(function(item,position){
      var originalWide=['repairs','it'].indexOf(item.dataset.intent)!==-1;
      var wide=position>0&&(item===tiles[0]?['repairs','it'].indexOf(tile.dataset.intent)!==-1:originalWide);
      item.classList.toggle('t-hero',position===0);
      item.classList.toggle('t-wide',wide);
      item.classList.toggle('t-small',position>0&&!wide);
    });
    // Déplacer les éléments réels garde le même ordre à l’écran et au clavier.
    var slot=0;
    var layout=boardLayout.length?boardLayout.map(function(item){return item.dataset&&item.dataset.intent?order[slot++]:item;}):order;
    board.append.apply(board,layout);
  }
  function hideSuggestions(){ suggestions.hidden = true; q.setAttribute('aria-expanded', 'false'); q.removeAttribute('aria-activedescendant'); }
  function selectSuggestion(index){
    active = index; best = ranked[index] ? ranked[index].tile : null;
    tiles.forEach(function(t){ t.classList.toggle('is-best', t === best); });
    Array.from(suggestions.children).forEach(function(option,i){ option.setAttribute('aria-selected', String(i === active)); });
    if (best) { q.setAttribute('aria-activedescendant', 'suggestion-' + best.dataset.intent); hint.textContent = 'Entrée pour ouvrir « ' + best.querySelector('.tile__name').textContent + ' ». Flèches pour choisir.'; }
    go.disabled = !best;
    showPrimary(best);
    destination.hidden=!best;
    destination.textContent=best?'Votre accès : '+best.querySelector('.tile__name').textContent:'';
  }

  function update(){
    var query = norm(q.value);
    var tokens = query.split(' ').filter(function(t){ return t && stop.indexOf(t) === -1; });
    best = null;
    tiles.forEach(function(t){ t.classList.remove('is-match', 'is-best'); });
    if (!query) { board.classList.remove('is-filtering'); go.disabled = true; hint.textContent = defaultHint; destination.hidden=true; showPrimary(null); hideSuggestions(); return; }
    var top = 0;
    ranked = [];
    tiles.forEach(function(t){
      var s = tokens.length ? scoreOf(intents[t.dataset.intent], query, tokens) : 0;
      if (s > 0) ranked.push({tile:t, score:s});
      if (s > 0) t.classList.add('is-match');
      if (s > top) { top = s; best = t; }
    });
    ranked.sort(function(a,b){return b.score-a.score;});
    suggestions.replaceChildren();
    ranked.forEach(function(result,index){
      var option = document.createElement('div');
      option.id = 'suggestion-' + result.tile.dataset.intent;
      option.setAttribute('role','option');
      var title = document.createElement('strong'); title.textContent = result.tile.querySelector('.tile__name').textContent;
      var description = document.createElement('span'); description.textContent = result.tile.querySelector('.tile__desc').textContent;
      option.append(title,description);
      option.addEventListener('pointerdown',function(e){e.preventDefault();});
      option.addEventListener('click',function(){selectSuggestion(index);q.value=title.textContent;hideSuggestions();best.click();});
      suggestions.append(option);
    });
    suggestions.hidden = !ranked.length;
    q.setAttribute('aria-expanded', String(!!ranked.length));
    board.classList.toggle('is-filtering', !!ranked.length);
    if (best) {
      best.classList.add('is-best');
      go.disabled = false;
      hint.textContent = 'Appuyez sur Entrée pour ouvrir « ' + best.querySelector('.tile__name').textContent + ' ».';
      selectSuggestion(0);
    } else {
      showPrimary(null);
      destination.hidden=true;
      go.disabled = true;
      q.removeAttribute('aria-activedescendant');
      hint.textContent = 'Aucun outil ne correspond. Essayez « absences », « bulletin » ou « projecteur ».';
    }
  }
  var inlineStart = null;
  var completing = false;
  var completions = {
    presence: ['présences','prise de présence','prendre les présences','absences','faire l’appel','la liste de mes élèves','liste de mes élèves','liste des élèves','mes élèves','mes classes'],
    bulletins: ['bulletins','encoder les notes','encoder les bulletins','résultats'],
    documents: ['documents','mes documents','note de frais','télécharger le ROI','règlement','défraiement'],
    mail: ['messagerie','lire mes e-mails','e-mails'],
    teams: ['teams','microsoft teams','ouvrir teams'],
    agenda: ['agenda','mon agenda','planning','planning du jour','événements','mon horaire','emploi du temps'],
    repairs: ['réparations','travaux et réparations','faire réparer un store'],
    it: ['informatique','aide informatique','projecteur','mot de passe','signaler un souci informatique']
  };
  function completeInline(e){
    inlineStart = null;
    if (completing || (e && (e.isComposing || !/^insert(?:Text|CompositionText)$/.test(e.inputType || '')))) return;
    var typed = q.value;
    if (!typed.trim() || q.selectionStart !== typed.length || q.selectionEnd !== typed.length) return;
    var prefix = norm(typed);
    if(prefix.length < 2) return;
    var candidate = null;
    ranked.some(function(result){
      var id = result.tile.dataset.intent;
      var words = completions[id].concat(extraKeywords[id],intents[id].strong);
      candidate = words.find(function(word){return norm(word).startsWith(prefix) && norm(word) !== prefix;});
      return !!candidate;
    });
    if (!candidate) return;
    // Garder exactement ce qui a été tapé ; seule la fin proposée est sélectionnée.
    var end = 0;
    while(end < candidate.length && norm(candidate.slice(0,end)).length < prefix.length) end++;
    q.value = typed + candidate.slice(end);
    inlineStart = typed.length;
    q.setSelectionRange(inlineStart,q.value.length);
  }
  q.addEventListener('input', function(e){ update(); completeInline(e); });
  q.addEventListener('compositionstart',function(){completing=true;inlineStart=null;});
  q.addEventListener('compositionend',function(){completing=false;update();});
  q.addEventListener('focus',function(){if(q.value)update();});
  q.addEventListener('blur',hideSuggestions);
  q.addEventListener('keydown', function(e){
    if(e.isComposing)return;
    if ((e.key === 'ArrowRight' || e.key === 'End' || e.key === 'Tab') && inlineStart !== null && q.selectionStart === inlineStart && q.selectionEnd === q.value.length) {
      q.setSelectionRange(q.value.length,q.value.length); inlineStart=null; update();
    }
    if(e.key === 'Escape' && inlineStart !== null && q.selectionStart === inlineStart && q.selectionEnd === q.value.length){
      e.preventDefault();q.value=q.value.slice(0,inlineStart);inlineStart=null;update();hideSuggestions();return;
    }
    if ((e.key === 'ArrowDown' || e.key === 'ArrowUp') && ranked.length && q.value) { e.preventDefault(); if(suggestions.hidden){update(); if(e.key==='ArrowUp')selectSuggestion(ranked.length-1);}else selectSuggestion((active+(e.key==='ArrowDown'?1:-1)+ranked.length)%ranked.length); }
    if(e.key==='Tab')hideSuggestions();
    if (e.key === 'Escape') { e.preventDefault(); if(!suggestions.hidden)hideSuggestions();else{q.value='';update();} }
  });
  document.getElementById('intent').addEventListener('submit', function(e){
    e.preventDefault();
    if (best) { hideSuggestions(); best.click(); } else q.focus();
  });

  // Exemples qui s'écrivent tout seuls dans la barre, tant qu'on n'y touche pas
  var phrases = ['prendre les présences', 'encoder les bulletins', 'faire réparer un store', 'signaler un souci de projecteur', 'télécharger le ROI', 'consulter l’agenda', 'lire mes e-mails'];
  var pi = 0, ci = phrases[0].length, deleting = true;
  function typeTick(){
    if (document.activeElement === q || q.value) { q.placeholder = phrases[pi]; ci = phrases[pi].length; deleting = true; setTimeout(typeTick, 900); return; }
    var p = phrases[pi];
    if (deleting) {
      ci--;
      if (ci <= 0) { ci = 0; deleting = false; pi = (pi + 1) % phrases.length; q.placeholder = ''; setTimeout(typeTick, 280); return; }
      q.placeholder = p.slice(0, ci); setTimeout(typeTick, 26);
    } else {
      ci++;
      q.placeholder = phrases[pi].slice(0, ci);
      if (ci >= phrases[pi].length) { deleting = true; setTimeout(typeTick, 1900); return; }
      setTimeout(typeTick, 55 + Math.random() * 40);
    }
  }
  // Un exemple stable laisse clairement distinguer la saisie des suggestions.

  /* ---------- Volet latéral ---------- */
  var drawer = document.getElementById('drawer');
  var body = document.getElementById('drawer-body');
  var lastTrigger = null;

  function openPanel(id, trigger){
    if (window.schoolApp && window.schoolApp.openService(id)) return;
    if (window.schoolNavigation) {
      if (trigger) lastTrigger = trigger;
      window.schoolNavigation.open('drawer', {id:id});
      return;
    }
    renderPanel(id, trigger);
  }

  function renderPanel(id, trigger){
    var tpl = document.getElementById('tpl-' + id);
    if (!tpl) return;
    drawer.className = 'drawer c-' + tpl.dataset.color + (id==='agenda'?' drawer--agenda':'');
    document.getElementById('drawer-title').textContent = tpl.dataset.title;
    document.getElementById('drawer-icon').setAttribute('href', '#' + tpl.dataset.icon);
    body.replaceChildren(tpl.content.cloneNode(true));
    wireForms(body);
    if (window.schoolApp) window.schoolApp.decorate(id, body);
    if(id==='guide'&&window.schoolGuides)window.schoolGuides.mount(body);
    lastTrigger = trigger || document.querySelector('[data-open="' + id + '"]') || lastTrigger;
    if (!drawer.open) drawer.showModal();
    var first = body.querySelector('input, textarea');
    if (first && window.matchMedia('(min-width: 641px)').matches) first.focus();
  }

  if (window.schoolNavigation) window.schoolNavigation.register('drawer', {
    valid: function(data){return data && typeof data.id === 'string' && !!document.getElementById('tpl-' + data.id);},
    show: function(data){renderPanel(data.id);},
    hide: function(){if(drawer.open)drawer.close();},
    isOpen: function(){return drawer.open;}
  });

  document.addEventListener('click', function(e){
    var opener = e.target.closest('[data-open]');
    if (opener) { openPanel(opener.dataset.open, opener); return; }
    if (e.target.closest('[data-close]')) drawer.close();
  });
  drawer.addEventListener('click', function(e){ if (e.target === drawer) drawer.close(); });
  drawer.addEventListener('close', function(){
    if (window.schoolNavigation) window.schoolNavigation.closed('drawer');
    if (lastTrigger && !drawer.open) lastTrigger.focus();
  });

  /* ---------- Formulaires de demande (aperçu : rien n'est envoyé) ---------- */
  function wireForms(root){
    root.querySelectorAll('form.req').forEach(function(form){
      form.addEventListener('submit', function(e){
        e.preventDefault();
        var firstBad = null;
        form.querySelectorAll('[required]').forEach(function(f){
          var bad = !f.value.trim();
          f.closest('.field').classList.toggle('is-bad', bad);
          if (bad) f.setAttribute('aria-invalid', 'true'); else f.removeAttribute('aria-invalid');
          if (bad && !firstBad) firstBad = f;
        });
        if (firstBad) { firstBad.focus(); return; }
        window.schoolApp.prepareRequest(form, root); 
      });
      form.addEventListener('input', function(e){
        var field = e.target.closest('.field');
        if (field && e.target.value && e.target.value.trim()) {
          field.classList.remove('is-bad');
          e.target.removeAttribute('aria-invalid');
        }
      });
    });
  }

})();
