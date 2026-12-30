"""Junta pagina.html + cts_engine.py + ruedas + logo en un solo HTML."""
import base64, json, pathlib, sys
d = pathlib.Path(__file__).parent; ru = pathlib.Path(sys.argv[1])
b = lambda p: base64.b64encode(p.read_bytes()).decode()
emb = {"motor": b(d / "cts_engine.py"), "logo": b(d / "logo_sge.png"), "portada": b(d / "portada.jpg"), "ruedas": {p.name: b(p) for p in sorted(ru.glob("*.whl"))}}
(d / "Generador CTS.html").write_text((d / "pagina.html").read_text("utf8").replace("/*EMB*/{}", json.dumps(emb)), "utf8")
