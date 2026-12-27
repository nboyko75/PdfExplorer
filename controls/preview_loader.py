"""Run preview preparation without accessing windows from the worker thread."""
import threading


class PreviewLoader:
    """One running job and at most one pending job per preview pane."""

    def __init__(self, dispatch):
        self.dispatch = dispatch
        self.lock = threading.Lock()
        self.pending = None
        self.running = False
        self.generation = 0

    def cancel(self):
        with self.lock:
            self.generation += 1
            self.pending = None

    def submit(self, prepare, complete):
        with self.lock:
            self.generation += 1
            self.pending = (self.generation, prepare, complete)
            if self.running:
                return
            self.running = True
        threading.Thread(target=self._run, name="Preview loader", daemon=True).start()

    def _run(self):
        while True:
            with self.lock:
                job, self.pending = self.pending, None
                if job is None:
                    self.running = False
                    return
            generation, prepare, complete = job
            try:
                result, error = prepare(), None
            except Exception as exc:
                result, error = None, exc
            self.dispatch(self._deliver, generation, complete, result, error)

    def _deliver(self, generation, complete, result, error):
        if generation == self.generation:
            complete(result, error)
