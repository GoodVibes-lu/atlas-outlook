/**
 * sous.ts · Les écrans qui prennent la place du mail (« ‹ Ce mail » ramène) : la réponse, le projet, le
 * dossier et tout ce que propose « Plus ». Les panneaux métier existants sont réutilisés tels quels.
 */
import type { MailOuvert } from './mail';
import type { InboxMessageState } from '../api/inbox-agent.types';
import type { ActionProposee } from '../api/inbox-actions.types';
import type { ReponsePrete, VueMail } from '../api/vue-mail';
import { statutDuProjet } from '../api/vue-mail';
import { ciblePreference, definirPreferenceTri } from '../api/agent';
import { redigerArgo } from '../api/tableau';
import { humanError } from '../api/net';
import { registreDuTexte } from '../utils/send-check';
import { lienEcranAtlas } from '../api/worker';
import { openExternal } from '../api/platform';
import { infoVolet, showToast } from '../taskpane';
import { attenteHtml, enTexte, erreurHtml, h, ligneHtml } from './dom';
import { jour } from './modele-mail';

export interface CtxSous {
  item: MailOuvert;
  boite: string;
  partagee: boolean;
  envoye: boolean;
  mobile: boolean;
  userName: string;
  etat: InboxMessageState | null;
  vue: VueMail | null;
  actions: ActionProposee[];
  pieces: Array<{ id?: string; nom: string; octets: number; isInline?: boolean }>;
  restId: string;
  reponse: string;
  /** Demandé par la personne : ARGO rédige tout de suite. */
  preparer: boolean;
  langueReponse: string;
  autres: number;
  registre: string;
  retour: () => void;
  ouvrir: (cle: string) => void;
  repondre: (texte: string, tous?: boolean) => void;
  repondreHtml: (html: string) => void;
  garderReponse: (texte: string) => void;
  lier: (projetId: string) => Promise<void>;
  delier: () => Promise<void>;
  fini: (texte: string, annuler?: () => Promise<void>) => void;
}

type Sous = { destroy?: () => void; rafraichir?: () => void | Promise<void> } | null;

const LANGUES: Record<string, string> = { FR: 'Français', EN: 'Anglais', DE: 'Allemand', LU: 'Luxembourgeois', LB: 'Luxembourgeois' };

export function libelleRedaction(langue: string, registre: string): string {
  const r = /^tu/i.test(registre) ? 'tu' : /^vou/i.test(registre) ? 'vous' : '';
  return [LANGUES[String(langue || '').toUpperCase()] || '', r].filter(Boolean).join(' · ');
}

/** Place un titre et rend la zone sous lui. */
function page(host: HTMLElement, titre: string, dit = ''): HTMLElement {
  host.innerHTML = `<h2 class="q">${h(titre)}</h2>${dit ? `<p class="dit">${h(dit)}</p>` : ''}<div data-zone-sous></div>`;
  return host.querySelector<HTMLElement>('[data-zone-sous]')!;
}

/** Un bloc rangé derrière son titre. */
function bloc(zone: HTMLElement): HTMLElement { const d = document.createElement('div'); d.className = 'bloc'; zone.appendChild(d); return d; }

export async function monterSous(cle: string, host: HTMLElement, ctx: CtxSous): Promise<Sous> {
  const boite = { messageId: ctx.item.messageId, mailbox: ctx.boite, onInfo: infoVolet };
  const repondre = ctx.mobile ? {} : { repondre: ctx.repondreHtml };
  switch (cle) {
    case 'reponse': return reponse(host, ctx);
    case 'modele': return new (await import('../components/compose-panel')).ComposePanel(host, ctx.userName, { isReply: true });
    case 'projet': return projet(host, ctx);
    case 'fiche-projet': return new (await import('../components/project-info')).ProjectInfoPanel(host);
    case 'prive': return new (await import('../components/link-panel')).LinkPanel(host, ctx.userName);
    case 'creer': return new (await import('../components/create-project')).CreateProjectPanel(host, ctx.userName);
    case 'dossier': {
      const { renderClasserOutlook } = await import('../components/agent-dossiers');
      const z = page(host, 'Ranger ce mail');
      const p = ctx.vue?.projet;
      renderClasserOutlook(z, {
        ...boite, conversationId: ctx.item.conversationId, sansLiensProjet: true,
        ...(p ? { projetId: p.id, projetLibelle: p.libelle, projetPropose: statutDuProjet(p) === 'propose', projetStatut: statutDuProjet(p) } : ctx.vue ? { sansProjet: true } : {}),
        ...(ctx.vue?.dossier && p ? { dossier: ctx.vue.dossier } : {}),
      });
      return null;
    }
    case 'actions': {
      const { renderActionsMetier } = await import('../components/agent-outils');
      const z = page(host, 'À choisir');
      const p = ctx.vue?.pret?.parcours;
      const enPlus = p && !p.fait && p.action ? ctx.actions.find(a => a.type === p.action!.type) || null : null;
      await renderActionsMetier(z, { ...boite, ...repondre, enPlus, principale: () => ctx.actions.map(a => String(a.type)) });
      return null;
    }
    case 'rdv': { const { renderRdv } = await import('../components/agent-parite'); renderRdv(page(host, 'Proposer un rendez-vous'), { ...boite, ...repondre }); return null; }
    case 'pieces': { const { renderPiecesProjet } = await import('../components/agent-parite'); await renderPiecesProjet(page(host, 'Pièces jointes au projet'), boite); return null; }
    case 'prospection': { const { renderProspection } = await import('../components/agent-parite'); renderProspection(page(host, 'Vers Prospection'), boite); return null; }
    case 'tiers': {
      const { renderCreerTiers } = await import('../components/agent-parite');
      const { renderFicheContact } = await import('../components/agent-outils');
      const z = page(host, 'Client ou contact');
      correspondant(bloc(z), ctx);
      const memoire = bloc(z);
      if (ctx.item.fromEmail && !ctx.vue?.correspondant?.interne) void renderFicheContact(memoire, { email: ctx.item.fromEmail.toLowerCase() });
      const f = ctx.vue?.correspondant;
      if (!f?.connu && !f?.interne) {
        const mots = (f?.nom || ctx.item.fromName || '').trim().split(/\s+/);
        renderCreerTiers(bloc(z), { ...boite, prefill: { ...(f?.societe ? { nom: f.societe } : {}), contactPrenom: mots[0] || '', contactNom: mots.slice(1).join(' '), contactEmail: ctx.item.fromEmail } });
      }
      return null;
    }
    case 'offre': { const { renderOffreRecue } = await import('../components/agent-dossiers'); const z = page(host, 'Offre fournisseur'); renderOffreRecue(z, { ...boite, ...repondre }); z.querySelector<HTMLButtonElement>('[data-ouvrir]')?.click(); return null; }
    case 'traduire': {
      const { renderTraduction } = await import('../components/agent-outils');
      renderTraduction(page(host, 'Traduire'), { messageId: ctx.item.messageId, ...(ctx.partagee ? { mailbox: ctx.boite } : {}), onInfo: infoVolet });
      return null;
    }
    case 'resume': {
      const { renderResumeFil } = await import('../components/agent-outils');
      renderResumeFil(page(host, 'Le fil en bref'), { conversationId: ctx.item.conversationId, mailbox: ctx.boite, deja: ctx.vue?.resumeFil || null });
      // « Résumer le fil » a déjà été demandé d'un clic : pas de second bouton.
      if (!ctx.vue?.resumeFil?.lignes.length) host.querySelector<HTMLButtonElement>('#agent-resume-fil-btn')?.click();
      return null;
    }
    case 'relance': {
      const { renderRappels } = await import('../components/agent-outils');
      renderRappels(page(host, ctx.envoye ? 'Demander une relance' : 'Revenir plus tard'), { messageId: ctx.item.messageId, envoye: ctx.envoye, onInfo: infoVolet });
      return null;
    }
    case 'lourds': {
      const { renderPiecesLourdes } = await import('../components/agent-outils');
      const z = page(host, 'Fichiers lourds');
      await renderPiecesLourdes(z, { pieces: ctx.pieces, onInfo: infoVolet, depot: { source: async () => ({ messageId: ctx.restId, ...(ctx.boite ? { mailbox: ctx.boite } : {}) }), idRest: enRest } });
      if (z.hidden || !z.textContent?.trim()) { z.hidden = false; z.innerHTML = '<p class="dit">Aucune pièce jointe trop lourde ici.</p>'; }
      return null;
    }
    case 'tri': return tri(host, ctx);
    case 'confier': return confier(host, ctx);
    case 'question': return question(host, ctx.boite);
    case 'journal': return journal(host);
  }
  host.innerHTML = erreurHtml('Écran introuvable.');
  return null;
}

/** Écrans d'ATLAS qui ne dépendent pas d'un mail : les mêmes depuis « Ma journée ». */
export async function question(host: HTMLElement, mailbox: string): Promise<Sous> {
  const { renderQuestion, renderRattrapage } = await import('../components/agent-outils');
  const z = page(host, 'Questionner ma boîte');
  renderQuestion(bloc(z), { mailbox, onInfo: infoVolet });
  renderRattrapage(bloc(z), { mailbox, onInfo: infoVolet });
  return null;
}

export async function journal(host: HTMLElement): Promise<Sous> {
  const { renderJournal } = await import('../components/agent-lists');
  await renderJournal(page(host, 'Ce qu\'ATLAS a fait'), { limite: 30, onInfo: infoVolet });
  return null;
}

function enRest(id: string): string {
  try { return Office.context.mailbox.convertToRestId(id, Office.MailboxEnums.RestVersion.v2_0); } catch { return id; }
}

// ── La réponse ──

async function reponse(host: HTMLElement, ctx: CtxSous): Promise<Sous> {
  const { renderReponsePrete } = await import('../components/reponse-prete');
  const { rangerDansDossierDuProjet } = await import('../components/agent-dossiers');
  const courtes = ctx.vue?.reponsesCourtes || [];
  const projetLie = ctx.vue?.projet && statutDuProjet(ctx.vue.projet) !== 'propose' ? ctx.vue.projet : null;
  let envoyee = false;
  const dessiner = (texte: string) => {
    const prete = ctx.vue?.reponse;
    const r: ReponsePrete | null = texte ? { texte, resumeIntention: '', depose: false, ...(prete?.texte === texte && prete.alertes ? { alertes: prete.alertes } : {}) } : null;
    if (!r && !courtes.length) { vide(); return; }
    renderReponsePrete(host, r, courtes, {
      messageId: ctx.item.messageId, mailbox: ctx.boite, mobile: ctx.mobile, onInfo: infoVolet, contactEmail: ctx.item.fromEmail, autres: ctx.autres,
      langue: libelleRedaction(ctx.langueReponse, registreDuTexte(texte) || ctx.registre),
      raccourcir: (t) => raccourcir(t, ctx),
      ...(projetLie && !ctx.mobile ? { classerApresEnvoi: (z: HTMLElement) => void rangerDansDossierDuProjet(z, { messageId: ctx.item.messageId, mailbox: ctx.boite, onInfo: infoVolet }, projetLie.id, 'Réponse envoyée, mais mail non classé') } : {}),
      ...(ctx.mobile ? {} : { ouvrirDansOutlook: ctx.repondre }),
      apresEnvoi: () => { envoyee = true; },
    });
    const bas = document.createElement('div');
    bas.innerHTML = `${r ? '' : '<button type="button" class="b j" data-preparer>Préparer avec ARGO</button>'}<button type="button" class="lien centre" data-modele>Avec un modèle</button>`;
    host.appendChild(bas);
    brancher();
    // Texte retouché : gardé si la personne revient au mail.
    host.querySelector<HTMLTextAreaElement>('[data-texte]')?.addEventListener('input', ev => ctx.garderReponse((ev.target as HTMLTextAreaElement).value));
  };
  const vide = (erreur = '') => {
    host.innerHTML = `<h2 class="q">Répondre</h2>${erreur ? erreurHtml(erreur) : ''}
      <button type="button" class="b j" data-preparer>Préparer avec ARGO</button><p class="note">ARGO écrit, tu relis.</p>
      ${ctx.mobile ? '' : '<button type="button" class="b" data-vierge>Réponse vide</button>'}
      <button type="button" class="lien centre" data-modele>Avec un modèle</button>`;
    brancher();
  };
  const brancher = () => {
    host.querySelector('[data-modele]')?.addEventListener('click', () => ctx.ouvrir('modele'));
    host.querySelector('[data-vierge]')?.addEventListener('click', () => ctx.repondre(''));
    host.querySelector('[data-preparer]')?.addEventListener('click', () => void preparer());
  };
  const preparer = async () => {
    host.innerHTML = `<h2 class="q">ARGO écrit</h2><p class="dit">Quelques secondes.</p>${attenteHtml('Rédaction', 4)}`;
    try {
      const r = await redigerArgo(ctx.item.messageId, ctx.boite);
      const texte = String(r?.texte || '').trim();
      if (!texte) throw new Error('Réponse vide : réessaie, ou pars d\'un modèle.');
      ctx.garderReponse(texte);
      if (host.isConnected) dessiner(texte);
    } catch (e) { if (host.isConnected) vide(humanError(e)); }
  };
  if (ctx.preparer && !ctx.reponse) await preparer(); else dessiner(ctx.reponse);
  return { destroy: () => { if (envoyee) ctx.garderReponse(''); } };
}

async function raccourcir(texte: string, ctx: CtxSous): Promise<string> {
  if (texte.length > 1700) throw new Error('Texte trop long pour être raccourci ici.');
  const { generateFreeReply } = await import('../api/argo');
  const registre = registreDuTexte(texte);
  return enTexte(await generateFreeReply(
    ctx.item.subject, ctx.etat?.resume || '', ctx.item.fromName,
    `Raccourcis cette réponse de moitié. Même langue, même registre, mêmes faits, dates et montants, rien d'ajouté :\n${texte}`,
    null, ctx.userName, { contactEmail: ctx.item.fromEmail, contactNom: ctx.item.fromName, nbAutres: ctx.autres, ...(registre ? { registreChoisi: registre } : {}) },
  ));
}

// ── Projet du mail ──

async function projet(host: HTMLElement, ctx: CtxSous): Promise<Sous> {
  const { monterChoixProjet } = await import('../components/carte-pret');
  const p = ctx.vue?.projet;
  const lie = p && statutDuProjet(p) !== 'propose';
  const z = page(host, 'Quel projet ?', p ? p.libelle : '');
  const erreur = bloc(z);
  if (p && !lie) {
    const b = document.createElement('button');
    b.type = 'button'; b.className = 'b j'; b.textContent = 'C\'est ce projet';
    b.addEventListener('click', () => void faire(() => ctx.lier(p.id)));
    z.appendChild(b);
  }
  const faire = async (f: () => Promise<void>) => {
    erreur.innerHTML = '';
    z.querySelectorAll<HTMLButtonElement>('button').forEach(b => { b.disabled = true; });
    try { await f(); }
    catch (e) { erreur.innerHTML = erreurHtml(humanError(e)); z.querySelectorAll<HTMLButtonElement>('button').forEach(b => { b.disabled = false; }); }
  };
  monterChoixProjet(bloc(z), (x) => faire(() => ctx.lier(x.id)));
  const bas = bloc(z);
  bas.innerHTML = `${lie ? '<button type="button" class="b" data-delier>Délier ce projet</button>' : ''}${ctx.mobile ? '' : '<button type="button" class="b" data-creer>Créer un projet</button>'}`;
  bas.querySelector('[data-delier]')?.addEventListener('click', () => void faire(ctx.delier));
  bas.querySelector('[data-creer]')?.addEventListener('click', () => ctx.ouvrir('creer'));
  return null;
}

// ── Correspondant ──

function correspondant(z: HTMLElement, ctx: CtxSous): void {
  const f = ctx.vue?.correspondant;
  if (!f) { z.innerHTML = `<p class="dit">${h(ctx.item.fromName || ctx.item.fromEmail || 'Expéditeur inconnu')}</p>`; return; }
  const n = f.projetsEnCours.length;
  const detail = f.interne ? 'Collègue GOOD VIBES' : [f.societe, f.fonction, f.connu ? '' : 'Pas encore dans ATLAS'].filter(Boolean).join(' · ');
  z.innerHTML = `<div class="carte">${ligneHtml({ ton: f.interne || f.connu ? 'ok' : 'alerte', titre: f.nom || ctx.item.fromName || f.email, detail })}
    ${f.projetsEnCours.slice(0, 4).map((p, i) => ligneHtml({ ton: 'neutre', titre: p.libelle, detail: 'En cours' }, `data-p="${i}"`)).join('')}</div>
    ${n > 4 ? `<p class="note">${n} projets en cours.</p>` : ''}`;
  z.querySelectorAll<HTMLButtonElement>('[data-p]').forEach(b => b.addEventListener('click', () => openExternal(lienEcranAtlas('projets', { id: f.projetsEnCours[Number(b.dataset.p)].id }))));
  const reunions = (ctx.etat?.reunionsLiees || []).filter(r => r?.id).slice(0, 5);
  if (!reunions.length) return;
  const r = document.createElement('div');
  r.className = 'carte';
  r.innerHTML = reunions.map((x, i) => ligneHtml({ ton: 'neutre', titre: x.titre || 'Compte rendu', detail: x.date ? `Réunion du ${jour(x.date)}` : 'Réunion' }, `data-r="${i}"`)).join('');
  r.querySelectorAll<HTMLButtonElement>('[data-r]').forEach(b => b.addEventListener('click', () => void import('../components/agent-outils').then(m => openExternal(m.lienReunion(reunions[Number(b.dataset.r)].id)))));
  z.appendChild(r);
}

// ── Corriger le tri ──

async function tri(host: HTMLElement, ctx: CtxSous): Promise<Sous> {
  const { IAPanel } = await import('../components/ia-panel');
  const { renderReclasser } = await import('../components/agent-parite');
  const s = ctx.etat;
  const z = page(host, 'Corriger le tri', s ? (s.source === 'regles' ? 'Lu par ATLAS, sans ARGO.' : 'Lu par ARGO, une seule fois.') : '');
  const email = s?.from?.email || ctx.item.fromEmail;
  if (email && !ctx.envoye) {
    const p = bloc(z);
    p.innerHTML = `<div class="seg"><button type="button" class="b" data-pref="montrer">Toujours montrer</button><button type="button" class="b" data-pref="bruit">C'est du bruit</button></div><div data-res role="status"></div>`;
    const res = p.querySelector<HTMLElement>('[data-res]')!;
    p.querySelectorAll<HTMLButtonElement>('[data-pref]').forEach(b => b.addEventListener('click', async () => {
      const effet = b.dataset.pref as 'montrer' | 'bruit';
      b.disabled = true;
      try {
        const r = await definirPreferenceTri(email, effet);
        res.innerHTML = `<div class="fait"><b>✓ ${h(effet === 'bruit' ? 'Bruit désormais' : 'Toujours montré')} : ${h(ciblePreference(r))}</b><button type="button" class="lien" data-oublier>Annuler</button></div>`;
        res.querySelector('[data-oublier]')!.addEventListener('click', async () => {
          try { await definirPreferenceTri(email, 'oublier'); res.innerHTML = ''; } catch (e) { showToast(humanError(e), 'error'); }
        });
      } catch (e) { res.innerHTML = erreurHtml(humanError(e)); }
      finally { b.disabled = false; }
    }));
  }
  if (s) void renderReclasser(bloc(z), { messageId: ctx.item.messageId, mailbox: ctx.boite, onInfo: infoVolet });
  return new IAPanel(bloc(z));
}

// ── Confier à un collègue ──

async function confier(host: HTMLElement, ctx: CtxSous): Promise<Sous> {
  const z = page(host, 'Confier à un collègue', 'Prévenu dans ATLAS. Le mail revient demain si rien ne bouge.');
  z.innerHTML = attenteHtml('Collègues');
  const { fetchReglagesAssistant, confierMail, annulerConfier } = await import('../api/seance');
  let emails: string[];
  try { emails = (await fetchReglagesAssistant()).collegues || []; }
  catch (e) { z.innerHTML = erreurHtml(humanError(e)); return null; }
  const moi = ctx.item.mailbox.toLowerCase();
  emails = emails.filter(x => x.toLowerCase() !== moi);
  if (!emails.length) { z.innerHTML = '<p class="dit">Aucun collègue à proposer.</p>'; return null; }
  const prenom = (e: string) => { const p = e.split('@')[0].split('.')[0]; return p.charAt(0).toUpperCase() + p.slice(1); };
  z.innerHTML = `<div data-err></div><div class="carte">${emails.map((e, i) => `<button type="button" class="l" data-i="${i}"><div><b>${h(prenom(e))}</b><small>${h(e)}</small></div></button>`).join('')}</div>`;
  z.querySelectorAll<HTMLButtonElement>('[data-i]').forEach(b => b.addEventListener('click', async () => {
    const a = emails[Number(b.dataset.i)];
    z.querySelectorAll<HTMLButtonElement>('button').forEach(x => { x.disabled = true; });
    try {
      const r = await confierMail({ messageId: ctx.item.messageId, mailbox: ctx.boite, a, quand: 'demain' });
      ctx.fini(`Confié à ${r.nom || prenom(a)}`, async () => { await annulerConfier(ctx.item.messageId, ctx.boite); });
    } catch (e) {
      z.querySelector<HTMLElement>('[data-err]')!.innerHTML = erreurHtml(humanError(e));
      z.querySelectorAll<HTMLButtonElement>('button').forEach(x => { x.disabled = false; });
    }
  }));
  return null;
}
