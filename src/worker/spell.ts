import nspell from "nspell";

/** Spell checking with Hunspell dictionaries (loaded on first use, inside the worker). */
export class SpellChecker {
    private checker?: ReturnType<typeof nspell>;
    private loading?: Promise<void>;
    private readonly cache = new Map<string, boolean>();

    init(affUrl: string, dicUrl: string): Promise<void> {
        if (this.checker) {
            return Promise.resolve();
        }
        this.loading ??= (async () => {
            const [aff, dic] = await Promise.all([
                fetch(affUrl).then(r => {
                    if (!r.ok) {
                        throw new Error(`Dictionary not found (${r.status})`);
                    }
                    return r.text();
                }),
                fetch(dicUrl).then(r => {
                    if (!r.ok) {
                        throw new Error(`Dictionary not found (${r.status})`);
                    }
                    return r.text();
                })
            ]);
            this.checker = nspell(aff, dic);
        })();
        this.loading.catch(() => (this.loading = undefined));
        return this.loading;
    }

    misspelled(words: string[]): string[] {
        const checker = this.checker;
        if (!checker) {
            throw new Error("The dictionary is not loaded.");
        }
        return words.filter(word => {
            let ok = this.cache.get(word);
            if (ok === undefined) {
                ok = checker.correct(word);
                this.cache.set(word, ok);
            }
            return !ok;
        });
    }

    suggest(word: string): string[] {
        return this.checker ? this.checker.suggest(word).slice(0, 8) : [];
    }
}
