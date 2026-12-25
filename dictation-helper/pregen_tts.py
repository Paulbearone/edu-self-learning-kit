# -*- coding: utf-8 -*-
"""预生成听写音频：读 jobs.json，逐条用 edge-tts 合成到指定路径。
被听写台后台调用，失败静默跳过（主程序会退回系统语音）。"""
import asyncio
import json
import os
import sys

try:
    import edge_tts
except Exception:
    sys.exit(0)


async def synth_one(item):
    out = item["out"]
    tmp = "%s.%d.part" % (out, os.getpid())
    rate = item.get("rate") or "+0%"
    if not rate.endswith("%"):
        rate = rate + "%"
    if not rate.startswith(("+", "-")):
        rate = "+" + rate
    c = edge_tts.Communicate(item["text"], item["voice"], rate=rate)
    await c.save(tmp)
    os.replace(tmp, out)


def main():
    if len(sys.argv) < 2:
        return
    with open(sys.argv[1], encoding="utf-8") as f:
        data = json.load(f)
    if isinstance(data, dict):
        data = [data]
    os.makedirs(os.path.dirname(sys.argv[1]), exist_ok=True)
    for it in data:
        out = it.get("out")
        if not out:
            continue
        if os.path.exists(out) and os.path.getsize(out) > 1000:
            continue
        try:
            asyncio.run(synth_one(it))
        except Exception:
            tmp = out + ".part"
            try:
                if os.path.exists(tmp):
                    os.remove(tmp)
            except Exception:
                pass


if __name__ == "__main__":
    main()
