import json, queue, sys
import sounddevice as sd
import win32com.client
from vosk import Model, KaldiRecognizer, SetLogLevel
from pymorphy3 import MorphAnalyzer
from rus2num import Rus2Num

# (команда): (символ, пробел_перед, пробел_после, заглавная_после)
COMMANDS = {
    ("запятая",): (",", False, True, False),
    ("точка",): (".", False, True, True),
    ("вопросительный", "знак"): ("?", False, True, True),
    ("восклицательный", "знак"): ("!", False, True, True),
    ("двоеточие",): (":", False, True, False),
    ("точка", "с", "запятой"): (";", False, True, False),
    ("тире",): ("—", True, True, False),
    ("новая", "строка"): ("\n", False, False, True),
    ("открыть", "скобку"): ("(", True, False, False),
    ("закрыть", "скобку"): (")", False, True, False),
}
MAX_LEN = max(map(len, COMMANDS))
USER_WORDS = {} # "иванов": "Иванов", "wi-fi": "Wi-Fi" и т.д.
PROPER = {"Name", "Surn", "Patr", "Geox", "Orgn"}

class Postprocessor:
    def __init__(self):
        self.r2n = Rus2Num()
        self.morph = MorphAnalyzer(lang="ru")
        self.cap_next = True
        self.need_space = False

    def fix_case(self, word):
        if word in USER_WORDS:
            return USER_WORDS[word]
        p = self.morph.parse(word)[0]
        if "Abbr" in p.tag:
            return word.upper()
        if p.score >= 0.6 and p.tag.grammemes & PROPER:
            return word.capitalize()
        return word

    def match(self, words, i):
        for n in range(min(MAX_LEN, len(words) - i), 0, -1):
            cmd = COMMANDS.get(tuple(w.lower() for w in words[i:i + n]))
            if cmd:
                return cmd, n
        return None, 1

    def process(self, text):
        words = self.r2n(text).split()
        out, i = [], 0
        while i < len(words):
            cmd, n = self.match(words, i)
            if cmd:
                sym, before, after, cap = cmd
                if before and self.need_space:
                    out.append(" ")
                out.append(sym)
                self.need_space = after
                self.cap_next = self.cap_next or cap
            else:
                w = self.fix_case(words[i])
                if self.cap_next:
                    w = w[:1].upper() + w[1:]
                    self.cap_next = False
                if self.need_space:
                    out.append(" ")
                out.append(w)
                self.need_space = True
            i += n
        return "".join(out)

def type_into_word(text):
    sel = win32com.client.GetActiveObject("Word.Application").Selection
    for k, part in enumerate(text.split("\n")):
        if k:
            sel.TypeParagraph()
        if part:
            sel.TypeText(part)

q = queue.Queue()

def callback(indata, frames, time, status):
    if status:
        print(status, file=sys.stderr)
    q.put(bytes(indata))

def main():
    SetLogLevel(-1)
    rate = int(sd.query_devices(kind="input")["default_samplerate"])
    model = Model(model_path="model", lang='ru')
    rec = KaldiRecognizer(model, rate)
    pp = Postprocessor()
    try:
        with sd.RawInputStream(samplerate=rate, blocksize=8000, dtype="int16", channels=1, callback=callback):
            while True:
                if rec.AcceptWaveform(q.get()):
                    text = json.loads(rec.Result())["text"]
                    if text:
                        type_into_word(pp.process(text))
    except KeyboardInterrupt:
        print("Выход из программы.")
        pass

if __name__ == "__main__":
    main()
