// Kanal etiketi taşıyıcı (30 Kas 2026, Tuna: "hangi kanaldan kurulum geldiğini bilmiyoruz").
//
// Ziyaretçi siteye etiketli bir bağlantıyla gelirse (ör. appfoy.com/?utm_source=x),
// bu kaynak mağaza düğmelerine taşınır; böylece kurulum mağaza panelinde kanala göre görünür:
//   App Store  : ct=anasayfa-ust      → ct=x-anasayfa-ust            (App Analytics → Kampanyalar)
//   Google Play: utm_source=appfoy    → utm_source=x&utm_medium=appfoy (Play Console → Edinme)
// Etiketsiz ziyaretçide hiçbir bağlantı değişmez. Kaynak sekme boyunca hatırlanır
// (araç sayfalarına geçince kaybolmaz); çerez ya da kişisel veri yok.
(function () {
  var ANAHTAR = 'foy_kanal';
  function temizle(s) {
    return String(s || '').toLowerCase().replace(/[^a-z0-9-]/g, '').slice(0, 20);
  }
  var kaynak = '';
  try {
    kaynak = temizle(new URLSearchParams(location.search).get('utm_source'));
    if (kaynak && kaynak !== 'appfoy') sessionStorage.setItem(ANAHTAR, kaynak);
    else kaynak = sessionStorage.getItem(ANAHTAR) || '';
  } catch (e) { kaynak = ''; }
  kaynak = temizle(kaynak);
  if (!kaynak || kaynak === 'appfoy') return;

  function uygula() {
    var linkler = document.querySelectorAll('a[href]');
    for (var i = 0; i < linkler.length; i++) {
      var a = linkler[i];
      var u;
      try { u = new URL(a.href); } catch (e) { continue; }
      if (u.hostname === 'apps.apple.com') {
        var ct = u.searchParams.get('ct');
        if (!ct || ct.indexOf(kaynak + '-') === 0) continue;
        u.searchParams.set('ct', (kaynak + '-' + ct).slice(0, 40));
        a.href = u.toString();
      } else if (u.hostname === 'play.google.com') {
        var ref = u.searchParams.get('referrer');
        if (!ref) continue;
        var r = new URLSearchParams(ref);
        if (r.get('utm_source') !== 'appfoy') continue;
        r.set('utm_source', kaynak);
        r.set('utm_medium', 'appfoy');
        u.searchParams.set('referrer', r.toString());
        a.href = u.toString();
      }
    }
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', uygula);
  else uygula();
})();
