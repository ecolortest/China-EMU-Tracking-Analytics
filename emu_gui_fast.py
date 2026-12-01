
# Apply the performance patch before loading the GUI.
import emu_core_fastpatch
from emu_gui_optimized import App

if __name__ == "__main__":
    App().mainloop()
