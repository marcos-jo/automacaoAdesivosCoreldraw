import { PDFSelecaoPaginas } from "./pdf-page-selection.js";

export class PDFDocumentSessions {
    #sessions = new Map();
    #active;
    #generation = 0;

    create(workspace) {
        const session = { id: crypto.randomUUID(), workspace, page: 1, selection: new PDFSelecaoPaginas() };
        this.#sessions.set(session.id, session);
        if (!this.#active) this.activate(session.id);
        return session;
    }

    inactive() { return [...this.#sessions.values()].filter(session => session !== this.#active); }

    get(id) { return this.#sessions.get(id); }

    activate(id) {
        const session = this.#sessions.get(id);
        if (!session) throw new Error("Sessão encerrada.");
        if (this.#active !== session) ++this.#generation;
        this.#active = session;
    }

    close(id) {
        this.#sessions.delete(id);
        if (this.#active?.id === id) {
            this.#active = null;
            ++this.#generation;
        }
    }

    pending() {
        return [...this.#sessions.values()].filter(session => session.workspace.alterado);
    }

    visualGuard() {
        const generation = this.#generation;
        return () => !!this.#active && generation === this.#generation;
    }

    async save(write, id = this.#active?.id) {
        const origin = this.#sessions.get(id);
        if (!origin) throw new Error("Nenhuma sessão ativa.");
        const workspace = origin.workspace;
        const version = workspace.capturarVersao();
        const bytes = await workspace.obterBytes();
        if (!this.#sessions.has(origin.id) || workspace.pdf !== version.pdf || workspace.revisao !== version.revisao)
            throw new Error("O documento mudou durante a exportação.");
        await write(bytes);
        if (this.#sessions.has(origin.id)) workspace.marcarExportado(version);
    }
}
