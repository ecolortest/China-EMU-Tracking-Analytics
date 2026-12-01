
from collections import defaultdict
import emu_core_optimized as core

Store = core.Store
_old_init = Store.__init__
_old_save = Store.save
_old_delete = Store.delete


def rebuild_index(self):
    with self.lock:
        diagrams = list(self.d["diagrams"].items())
        self._fast_order = {
            did: i for i, (did, _) in enumerate(diagrams)
        }
        self._fast_trains = {}
        reverse = defaultdict(list)

        for did, diagram in diagrams:
            trains = Store._trains(diagram["legs"])
            self._fast_trains[did] = trains
            for train in trains:
                reverse[train].append(did)

        self._fast_reverse = dict(reverse)
        self._fast_cache = {}
        self._fast_dirty = False


def ensure_index(self):
    if getattr(self, "_fast_dirty", True):
        rebuild_index(self)


def fast_init(self, *args, **kwargs):
    _old_init(self, *args, **kwargs)
    self._fast_dirty = True


def fast_save(self, *args, **kwargs):
    result = _old_save(self, *args, **kwargs)
    self._fast_dirty = True
    return result


def fast_delete(self, *args, **kwargs):
    result = _old_delete(self, *args, **kwargs)
    self._fast_dirty = True
    return result


def fast_find_by_train(self, number):
    ensure_index(self)
    number = number.strip().upper()

    with self.lock:
        for did in self._fast_reverse.get(number, ()):
            diagram = self.d["diagrams"].get(did)
            if diagram is not None:
                return diagram
    return None


def fast_resolve(self, chain):
    trains = set(chain.get("trains") or [])
    if not trains:
        return "?", False

    ensure_index(self)
    key = tuple(sorted(trains))

    with self.lock:
        if key not in self._fast_cache:
            candidates = set()
            for train in trains:
                candidates.update(
                    self._fast_reverse.get(train, ())
                )

            best = None
            best_intersection = 0

            # Preserve original diagram order when scores tie.
            for did in sorted(
                candidates, key=self._fast_order.__getitem__
            ):
                intersection = len(
                    trains & self._fast_trains[did]
                )
                if intersection > best_intersection:
                    best = did
                    best_intersection = intersection

            if best and best_intersection / len(trains) >= 0.5:
                self._fast_cache[key] = (
                    best,
                    best_intersection,
                    len(self._fast_trains[best]),
                )
            else:
                self._fast_cache[key] = None

        match = self._fast_cache[key]

        if match:
            did, intersection, diagram_size = match
            partial = (
                intersection / diagram_size < 0.8
                or bool(chain.get("edge"))
                or bool(chain.get("progress"))
            )
            return did, partial

    return str(chain["trains"][0]) + "?", False


Store.__init__ = fast_init
Store.save = fast_save
Store.delete = fast_delete
Store.find_by_train = fast_find_by_train
Store.resolve = fast_resolve
