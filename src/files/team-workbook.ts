import { config } from '~/quadrille.config';
import {
  answerAsk,
  askForPen,
  readWorkbook,
  takePen
} from '~/server/functions';
import type { EditorSession } from '~/editor/session';
import { createAutosave, type SaveState } from '~/workbook/autosave';
import { packDoc, unpackDoc } from '~/workbook/doc';
import type { Stamp } from '~/workbook/stamps';
import { clearPending, getPending, setPending } from './local-store';
import type { OpenedWorkbook } from './opening';
import { memberUrl, readContents, sendSave } from './remote';
import { isOffline } from './transfer';

type Info = Awaited<ReturnType<typeof readWorkbook>>;

export type TeamState = {
  info: Info;
  save: SaveState;
  /** False while somebody else has the pen, and for viewers */
  canEdit: boolean;
  offline: boolean;
};

export type TeamEvents = {
  onState: (state: TeamState) => void;
  /** Work that couldn't go into the workbook is in this copy now. */
  onCopy: (copy: { id: string; name: string }) => void;
  onNotice: (message: string) => void;
  /** Access ended while the page was open. */
  onGone: () => void;
};

/**
 * The pen belongs to 1 tab. It's put here only while the page is away, so it
 * survives a reload, and a duplicated tab doesn't get a second one.
 */
const penPlace = (id: string) => `quadrille-pen-${id}`;

function pickUpPen(id: string): string | null {
  try {
    const token = sessionStorage.getItem(penPlace(id));
    sessionStorage.removeItem(penPlace(id));
    return token;
  } catch {
    return null;
  }
}

/**
 * A workbook in a workspace. 1 person edits at a time: the first change takes
 * the pen, saving keeps it, and everybody else reads the newest save every
 * few seconds. The server decides; this only follows.
 */
export class TeamWorkbook {
  private taking: Promise<void> | null = null;
  private revision: number;
  private saveState: SaveState = 'saved';
  private offline = false;
  private timer: ReturnType<typeof setTimeout> | undefined;
  private stopped = false;
  private knownStamps: Set<string>;
  private wantsPen = false;
  private refreshing = false;
  session: EditorSession | null = null;

  readonly autosave = createAutosave({
    idle: config.saving.idleSeconds * 1000,
    atMost: config.saving.atMostEverySeconds * 1000,
    onState: (state) => {
      this.saveState = state;
      this.publish();
    },
    save: () => this.save()
  });

  private constructor(
    readonly id: string,
    private info: Info,
    private events: TeamEvents,
    private token: string | null
  ) {
    this.revision = info.revision;
    this.knownStamps = new Set(info.stamps.map((s) => s.id));
    this.schedule();
    window.addEventListener('online', this.online);
    window.addEventListener('offline', this.lost);
    window.addEventListener('pagehide', this.putDownPen);
    window.addEventListener('pageshow', this.takeBackPen);
    document.addEventListener('visibilitychange', this.seen);
  }

  /** Reads the workbook and any changes this browser couldn't send before. */
  static async open(
    id: string,
    events: TeamEvents,
    opened?: OpenedWorkbook
  ): Promise<{ team: TeamWorkbook; workbook: OpenedWorkbook }> {
    const pending = await getPending(id).catch(() => undefined);
    const penToken = pickUpPen(id) ?? pending?.penToken ?? null;
    const info = await readWorkbook({ data: { id, penToken } });
    const team = new TeamWorkbook(
      id,
      info,
      events,
      info.pen.holder === 'me' ? penToken : null
    );
    let stored =
      opened ?? (await readContents(memberUrl(id), info.hasOriginal));
    if (pending && pending.revision === info.revision && info.role !== 'viewer') {
      // Nobody saved in between, so the work goes on where it stopped.
      stored = { ...stored, doc: await unpackDoc(pending.doc) };
      setTimeout(() => team.changed(), 1000);
    } else if (pending && info.role !== 'viewer') {
      void team.sendAsCopy(pending);
    }
    stored.doc.stamps = info.stamps;
    return {
      team,
      workbook: { name: info.name, doc: stored.doc, original: stored.original }
    };
  }

  get state(): TeamState {
    const { pen, role } = this.info;
    const mine =
      this.token !== null ||
      pen.holder === null ||
      pen.holder === 'given' ||
      pen.holder === 'me';
    return {
      info: this.info,
      save: this.saveState,
      canEdit: role !== 'viewer' && mine,
      offline: this.offline
    };
  }

  private publish(): void {
    if (!this.stopped) this.events.onState(this.state);
  }

  stop(): void {
    this.stopped = true;
    clearTimeout(this.timer);
    window.removeEventListener('online', this.online);
    window.removeEventListener('offline', this.lost);
    window.removeEventListener('pagehide', this.putDownPen);
    window.removeEventListener('pageshow', this.takeBackPen);
    document.removeEventListener('visibilitychange', this.seen);
    this.putDownPen();
    void this.autosave.flush().then(() => this.autosave.stop());
  }

  private putDownPen = () => {
    try {
      if (this.token) sessionStorage.setItem(penPlace(this.id), this.token);
    } catch {
      // Without storage, the pen is free again after a minute.
    }
  };
  private takeBackPen = (event: PageTransitionEvent) => {
    if (event.persisted) pickUpPen(this.id);
  };

  // Changing and saving -----------------------------------------------------

  /** Somebody typed. The first change asks the server for the pen. */
  changed(): void {
    this.autosave.touch();
    if (!this.token) void this.take();
  }

  private take(): Promise<void> {
    return (this.taking ??= (async () => {
      try {
        const { token } = await takePen({
          data: { id: this.id, penToken: this.token }
        });
        this.token = token;
        if (token) this.wantsPen = false;
      } catch (error) {
        // Offline work goes on; the save asks again.
        if (!isOffline(error)) throw error;
      } finally {
        this.taking = null;
      }
    })());
  }

  private async save(): Promise<'saved' | 'offline' | 'failed'> {
    const doc = this.session?.save();
    if (!doc) return 'saved';
    const edits = this.session!.edits;
    const packed = await packDoc(doc);
    // Kept in the browser first, so a closed laptop loses nothing.
    await setPending({
      workbookId: this.id,
      revision: this.revision,
      changedAt: Date.now(),
      penToken: this.token,
      doc: packed
    }).catch(() => {});
    if (!navigator.onLine) return this.wentOffline();
    try {
      if (this.taking) await this.taking;
      if (!this.token) await this.take();
      const here = new Set(doc.stamps.map((s) => s.id));
      const result = await sendSave(this.id, packed, doc.stamps, {
        penToken: this.token,
        revision: this.revision,
        removedStamps: [...this.knownStamps].filter((id) => !here.has(id))
      });
      this.offline = false;
      if (result.saved) {
        this.revision = result.revision;
        this.info = { ...this.info, revision: result.revision };
        this.knownStamps = here;
        if (this.session?.edits === edits) await clearPending(this.id);
        return 'saved';
      }
      await clearPending(this.id);
      this.token = null;
      this.events.onCopy({ id: result.copyId, name: result.copyName });
      await this.refresh(true);
      return 'saved';
    } catch (error) {
      if (isOffline(error)) return this.wentOffline();
      this.events.onNotice(
        `${error instanceof Error ? error.message : 'Saving failed.'} Your changes are kept in this browser.`
      );
      return 'failed';
    }
  }

  private wentOffline(): 'offline' {
    this.offline = true;
    return 'offline';
  }

  /** Sends work from an earlier visit; somebody saved after it was made. */
  private async sendAsCopy(
    pending: NonNullable<Awaited<ReturnType<typeof getPending>>>
  ): Promise<void> {
    try {
      const doc = await unpackDoc(pending.doc);
      const result = await sendSave(this.id, pending.doc, doc.stamps, {
        penToken: null,
        revision: pending.revision,
        removedStamps: []
      });
      await clearPending(this.id);
      if (!result.saved)
        this.events.onCopy({ id: result.copyId, name: result.copyName });
    } catch {
      // It stays in this browser for the next visit.
    }
  }

  // Watching ------------------------------------------------------------------

  private schedule(delay = config.pen.pollSeconds * 1000): void {
    clearTimeout(this.timer);
    if (!this.stopped)
      this.timer = setTimeout(() => void this.poll(), delay);
  }

  private online = () => {
    this.offline = false;
    if (this.autosave.isDirty()) void this.autosave.flush();
    this.schedule(0);
  };
  private lost = () => {
    this.offline = true;
    this.publish();
  };
  private seen = () => {
    if (document.visibilityState === 'visible') this.schedule(0);
    else if (this.autosave.isDirty()) void this.autosave.flush();
  };

  /** Looks for a newer save, the pen, stamps, and the name. */
  async poll(): Promise<void> {
    if (document.visibilityState === 'hidden' && !this.wantsPen)
      return this.schedule();
    try {
      const info = await readWorkbook({
        data: { id: this.id, penToken: this.token }
      });
      if (this.stopped) return;
      this.offline = false;
      this.info = info;
      const { pen } = info;
      if (this.token && pen.holder !== 'me' && pen.holder !== null)
        await this.losePen();
      if (pen.holder === 'given' || (this.wantsPen && pen.holder === null)) {
        await this.refresh();
        await this.take();
        if (this.token) this.events.onNotice('You have the pen.');
      }
      // The same person asked from another tab.
      if (this.token && pen.ask?.mine) await this.answer(true);
      if (info.revision > this.revision && !this.autosave.isDirty())
        await this.refresh();
      else this.mergeStamps(info.stamps);
    } catch (error) {
      if (this.stopped) return;
      if (isOffline(error)) this.offline = true;
      else return this.events.onGone();
    }
    this.publish();
    this.schedule();
  }

  private async losePen(): Promise<void> {
    // What wasn't sent yet becomes a copy.
    if (this.autosave.isDirty()) await this.autosave.flush();
    this.token = null;
  }

  /** Shows the newest save in the open sheet. */
  private async refresh(force = false): Promise<void> {
    if (this.refreshing) return;
    this.refreshing = true;
    try {
      const info = await readWorkbook({
        data: { id: this.id, penToken: this.token }
      });
      this.info = info;
      if (!force && info.revision === this.revision) return;
      const { doc } = await readContents(memberUrl(this.id), false);
      if (!force && this.autosave.isDirty()) return;
      doc.stamps = info.stamps;
      this.revision = info.revision;
      this.knownStamps = new Set(info.stamps.map((s) => s.id));
      this.session?.replace(doc);
    } finally {
      this.refreshing = false;
    }
  }

  private mergeStamps(stamps: Stamp[]): void {
    const { session } = this;
    if (!session) return;
    const here = new Map(session.stamps.map((s) => [s.id, s]));
    // While this page has unsaved row changes, it knows the places better.
    const dirty = this.autosave.isDirty();
    const next = stamps
      .filter((s) => !dirty || here.has(s.id) || !this.knownStamps.has(s.id))
      .map((s) => {
        const mine = here.get(s.id);
        return dirty && mine
          ? { ...s, sheetId: mine.sheetId, range: mine.range }
          : s;
      });
    if (!dirty) this.knownStamps = new Set(stamps.map((s) => s.id));
    if (JSON.stringify(next) !== JSON.stringify(session.stamps))
      session.editStamps(next);
  }

  // The pen ------------------------------------------------------------------

  async ask(): Promise<void> {
    this.wantsPen = true;
    await askForPen({ data: { id: this.id } });
    await this.poll();
  }

  async answer(give: boolean): Promise<void> {
    if (!this.token) return;
    if (give) await this.autosave.flush();
    const penToken = this.token;
    if (give) this.token = null;
    await answerAsk({ data: { id: this.id, penToken, give } });
    this.schedule(0);
  }

  /** Everything saved, and the revision that holds it. */
  async settled(): Promise<number> {
    await this.autosave.flush();
    if (this.autosave.isDirty())
      throw new Error('Your changes aren’t saved yet. Try again when you’re online.');
    return this.revision;
  }

  rename(name: string): void {
    this.info = { ...this.info, name };
    this.publish();
  }

  /** Reads everything again, such as after a version was restored. */
  reload = () => this.refresh(true);
}

