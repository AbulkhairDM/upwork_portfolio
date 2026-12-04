# PI Web API → Excel report

```bash
pip install -r requirements.txt
python pi_demo.py --mock -o pi_report.xlsx      # simulated data, no PI server needed
```

Live mode (against your own PI Web API server):
```bash
export PI_USER=... PI_PASSWORD=...              # basic auth; use requests-kerberos for Kerberos
python pi_demo.py --url https://server/piwebapi --point "\\\\PIAF\\Tag" --start "*-7d"
```
It resolves the point path to a WebId (`GET /points?path=`), then reads `GET /streams/{WebId}/recorded`.

**Honest status:** mock mode is tested. Live mode is written from the PI Web API documentation and is untested on a real server. Test it on real PI access before claiming it as proven. Never commit credentials.
