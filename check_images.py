import urllib.request, ssl

ctx = ssl.create_default_context()
ctx.check_hostname = False
ctx.verify_mode = ssl.CERT_NONE
UA = {'User-Agent': 'AgaveMenuCheck/1.0'}


def check(url):
    try:
        req = urllib.request.Request(url, headers=UA)
        with urllib.request.urlopen(req, timeout=25, context=ctx) as r:
            d = r.read(1024)
            return f'OK  {r.status} {r.headers.get("Content-Type")} n={len(d)}'
    except Exception as e:
        return f'FAIL {e}'


paths = {
    'ChilisPresidente': 'd/d2/Chilis_Presidente_Margarita.jpg',
    'BlueCactus': '6/69/Blue_Cactus_Tacos_%26_Tequila_Bar_-_June_2022_-_Sarah_Stierch_04.jpg',
    'Lychee': '4/4c/Lychee_cocktail.jpg',
    'GinLime': '0/04/Gin_and_tonic_cocktail_with_wedge_of_lime.jpg',
    'TequilaSunrise961': '9/91/Tequila_Sunrise_%282411086102%29.jpg',
}
hosts = ['https://thumb.wikimedia.org/wikipedia/commons/thumb/',
         'https://upload.wikimedia.org/wikipedia/commons/thumb/']
widths = [960, 500]

for name, path in paths.items():
    for host in hosts:
        for w in widths:
            url = host + path + f'/{w}px-' + path.split('/')[-1]
            res = check(url)
            if res.startswith('OK'):
                print(f'{name:18} {w:>4}  {url}')
                print('        ->', res)
            else:
                pass
    print('---')
