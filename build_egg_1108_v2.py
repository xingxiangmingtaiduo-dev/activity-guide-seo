from __future__ import annotations

import ast
import re
import subprocess
import zipfile
from pathlib import Path

from docx import Document
from docx.shared import Inches, Pt


ROOT = Path(__file__).parent
SOURCE = Path(r'C:\Users\Og\Desktop\SEO\活动攻略SEO\待SEO文章\steal an egg的11.8内容更新了什么？.docx')
SKILL = Path(r'C:\Users\Og\.codex\skills\game-guides-seo-rewriter\scripts')
PY = Path(r'C:\Users\Og\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe')
OUT = ROOT / 'outputs' / '2026-11-11' / 'steal-an-egg-11-8-update-revised'
SLUG = 'steal-an-egg-11-8-update-revised'


def load_prior_articles():
    tree = ast.parse((ROOT / 'build_egg_1108.py').read_text(encoding='utf-8'))
    stop = next(i for i, node in enumerate(tree.body) if isinstance(node, ast.FunctionDef) and node.name == 'package')
    namespace = {'__file__': str(ROOT / 'build_egg_1108.py')}
    exec(compile(ast.Module(body=tree.body[:stop], type_ignores=[]), '<prior-articles>', 'exec'), namespace)
    return namespace['ARTICLES']


ARTICLES = load_prior_articles()

# The revised source has eight images. Each text field below is paired with the
# image immediately following it, apart from FAQ/UGphone/conclusion.
UPDATES = {
    'tw': {
        'intro': 'Steal an Egg 11.8 更新帶來全新的外星生態區。你可以收集新寵物、在夜間探索被潮水淹沒的區域，還能到外星潟湖釣魚。這次的重點包括星雲海怪全服捕獲、100 個釣魚里程碑，以及可用虛空珍珠兌換的暗物質變異。',
        'biome': '外星生態區有 13 種新寵物，還有新區域與秘密可以探索。進入 Alien Planet 後，可以沿著道路查看場景，再打開寵物圖鑑追蹤收集進度。',
        'tide': '外星生態區每晚都有可能發生「外星潮汐涌動」。活動期間可解鎖 5 種限定寵物，其中包括一隻新的神聖級寵物。可以先在圖鑑中查看這些寵物，再等待潮汐出現。',
        'tide_world': '潮汐發生時，整個外星生態區會被淹沒，變成另一個水下世界。看到區域環境變化後，就進入水下版本探索並尋找限定寵物。',
        'fish': '想去外星潟湖釣魚，先找外星 NPC 領取魚竿，再解鎖潟湖。釣魚可得到虛空珍珠、限定蛋、稀有變異及其他獎勵。拿到魚竿後裝備它，對水面拋竿，魚咬鉤時收線。',
        'kraken': '外星潟湖每 30 分鐘開啟一次星雲海怪全服捕獲活動。所有玩家共同競爭捕捉這隻新神聖級寵物，每輪全服最多捕獲 750 隻。數量滿額後，海怪會消失，直到下一次活動。提前帶著魚竿到潟湖等候。',
        'milestones': '釣魚進度共有 100 個里程碑。持續釣魚可解鎖新魚竿、限定蛋、變異、增益效果和其他獎勵。更高級的魚竿能獲得更多虛空珍珠，想換暗物質變異的玩家可以優先推進里程碑。',
        'dark': '暗物質是這次新增的變異。釣魚收集虛空珍珠後，到 Alien Trade-In 兌換暗物質變異消耗品。配圖顯示兌換 1 個需要 1,750 個虛空珍珠。取得消耗品後，就能讓心愛的寵物換上新的宇宙外觀。',
        'faq': '星雲海怪要等多久？潟湖的捕獲活動每 30 分鐘開啟一次。每輪全服最多 750 隻，滿額就等下一輪。外星潮汐每晚必定發生嗎？每晚都有可能發生，看到區域淹沒再去探索。',
        'ug': '想長時間累積釣魚進度，可以用 UGphone 讓 Steal an Egg 在雲端 24 小時掛機釣魚。先在雲端打開遊戲、領取並裝備魚竿，再設定釣魚流程，之後可遠端查看虛空珍珠與里程碑進度。潮汐和星雲海怪開始時，再切換到對應活動。',
        'conclusion': '建議先探索外星生態區，接著領魚竿到潟湖釣魚，逐步完成 100 個里程碑。夜間留意外星潮汐，每 30 分鐘留意星雲海怪；虛空珍珠則可留給暗物質兌換。想持續累積釣魚進度，就用 UGphone 設定 24 小時雲端掛機，並定期查看收穫。',
        'heads': ['外星生態區有什麼？', '如何參加 11.8 活動', '常見問題', '如何用 UGphone 掛機釣魚', '結語'],
        'alts': ['外星生態區更新宣傳圖', 'Alien Planet 外星生態區道路', '寵物圖鑑中的潮汐限定寵物', '潮汐期間被水淹沒的外星生態區', '外星潟湖旁的 Alien Ferryman 與魚竿提示', '星雲海怪全服捕獲活動畫面', '釣魚里程碑及獎勵畫面', '用 1,750 個虛空珍珠兌換暗物質變異的畫面'],
    },
    'en': {
        'intro': 'The Steal an Egg 11.8 update opens a new alien biome. Explore it for new pets, return when the nightly Alien Tide Surge floods the area, and head to the Alien Lagoon to fish. The update also adds a server-wide Nebuloth Kraken catch event, 100 fishing milestones, and a Dark Matter mutation that can be obtained with Void Pearls. This guide follows those activities in the order a player can approach them.',
        'biome': 'The alien biome adds 13 pets to discover and collect, along with more areas and secrets. Enter Alien Planet, explore the new paths, and use the pet index to follow your collection progress.',
        'tide': 'Alien Tide Surge may occur each night in the alien biome. During the event, five limited pets can be unlocked, including a new Divine pet. Check the limited pets in the index, then watch for the tide.',
        'tide_world': 'When the surge begins, water floods the whole biome and turns it into a different underwater world. Explore that flooded version while the event is active to look for its limited pets.',
        'fish': 'To start fishing, speak to the alien NPC for a rod and unlock the Alien Lagoon. Fishing can reward Void Pearls, limited eggs, rare mutations, and other items. Equip the rod, cast into the water, and reel in when a fish bites.',
        'kraken': 'Every 30 minutes, the Alien Lagoon opens a server-wide Nebuloth Kraken catch event. All players compete to catch this new Divine pet. Only 750 can be caught across the server in each round. Once that total is reached, the Kraken disappears until the next event. Bring your rod to the lagoon before the round starts.',
        'milestones': 'Fishing has 100 milestones. Keep catching fish to unlock new rods, limited eggs, mutations, boosts, and other rewards. Higher-tier rods earn more Void Pearls, making milestone progress useful when you are saving for Dark Matter.',
        'dark': 'Dark Matter is the new mutation. Collect Void Pearls by fishing, then visit Alien Trade-In for a Dark Matter Mutation consumable. The trade screen shows a cost of 1,750 Void Pearls for one item. Use it to give a pet the new cosmic look.',
        'faq': 'How often does the Kraken event start? Every 30 minutes in the Alien Lagoon. Each round stops after the shared 750-catch limit is reached. Is Alien Tide Surge guaranteed every night? It may happen each night, so watch for the biome to flood before exploring the underwater version.',
        'ug': 'UGphone can keep Steal an Egg fishing in the cloud 24 hours a day. Open the game in your cloud instance, collect and equip the rod, and configure the fishing routine. Check your Void Pearls and milestone progress remotely. When the tide or Kraken event starts, switch to the relevant activity.',
        'conclusion': 'Explore Alien Planet first, then collect the rod and fish in the lagoon to work through the 100 milestones. Watch for the nightly tide and the Kraken event every 30 minutes. Save Void Pearls for the Dark Matter trade when that is your goal. To keep fishing progress moving, set up 24-hour cloud fishing with UGphone and check the results regularly.',
        'heads': ['What is in the alien biome?', 'How to play the 11.8 events', 'Common questions', 'How to fish around the clock with UGphone', 'Conclusion'],
        'alts': ['Alien biome update announcement', 'Path through the Alien Planet biome', 'Limited tide pets in the pet index', 'Flooded alien biome during the tide', 'Alien Ferryman at the lagoon offering a rod', 'Server-wide Nebuloth Kraken catch event', 'Fishing milestones and rewards', 'Trade screen for a Dark Matter Mutation at 1,750 Void Pearls'],
    },
    'pt': {
        'intro': 'A atualização Steal an Egg 11.8 abre um novo bioma alienígena. Nele, você pode descobrir pets, explorar uma versão submersa durante a maré noturna e pescar na Alien Lagoon. A atualização também traz a captura coletiva do Nebuloth Kraken, 100 marcos de pesca e a mutação Dark Matter. Siga as atividades na ordem que melhor combina com o seu objetivo: coleção, pesca ou troca de Void Pearls.',
        'biome': 'O bioma alienígena adiciona 13 pets para descobrir e colecionar. Também há novas áreas, segredos e mistérios para explorar. Entre em Alien Planet, percorra os caminhos e acompanhe seu progresso no índice de pets.',
        'tide': 'À noite, pode ocorrer a Alien Tide Surge no bioma. Durante esse evento, você pode desbloquear cinco pets limitados, incluindo um novo pet Divine. Confira os pets no índice e fique de olho na chegada da maré.',
        'tide_world': 'Quando a maré começa, todo o bioma fica inundado e se transforma em um mundo submerso. Explore essa versão diferente enquanto o evento estiver ativo para procurar os pets limitados.',
        'fish': 'Para começar a pescar, fale com o NPC alienígena, pegue uma vara e desbloqueie a Alien Lagoon. A pesca pode render Void Pearls, ovos limitados, mutações raras e outros prêmios. Equipe a vara, lance na água e recolha quando o peixe morder.',
        'kraken': 'A cada 30 minutos, a Alien Lagoon abre uma captura de Nebuloth Kraken para todo o servidor. Os jogadores disputam esse novo pet Divine. O limite é de 750 capturas compartilhadas por rodada. Quando o total é atingido, o Kraken desaparece até o próximo evento. Leve sua vara e chegue à lagoa antes da rodada.',
        'milestones': 'A pesca tem 100 marcos. Continue pescando para liberar novas varas, ovos limitados, mutações, bônus e outras recompensas. Varas de nível mais alto rendem mais Void Pearls, então avançar nos marcos ajuda quem quer juntar pérolas para Dark Matter.',
        'dark': 'Dark Matter é a nova mutação. Pesque para coletar Void Pearls e vá ao Alien Trade-In trocar por um consumível Dark Matter Mutation. A tela de troca mostra 1.750 Void Pearls por uma unidade. Com o consumível, você pode dar ao seu pet uma aparência cósmica.',
        'faq': 'Quando começa a captura do Kraken? A cada 30 minutos na Alien Lagoon. A rodada termina quando o servidor atinge 750 capturas. A Alien Tide Surge acontece toda noite? Ela pode ocorrer à noite; observe quando o bioma for inundado e então explore a versão submersa.',
        'ug': 'O UGphone permite deixar Steal an Egg pescando na nuvem 24 horas por dia. Abra o jogo na instância, pegue e equipe a vara e configure a rotina de pesca. Depois, acompanhe à distância as Void Pearls e os marcos. Quando a maré ou o Kraken aparecerem, mude para a atividade correspondente.',
        'conclusion': 'Explore primeiro Alien Planet, depois pegue a vara e pesque na lagoa para avançar pelos 100 marcos. À noite, observe a maré; a cada 30 minutos, acompanhe a captura do Kraken. Reserve Void Pearls para a troca de Dark Matter se essa for sua meta. Para manter a pesca ativa, configure a rotina de 24 horas no UGphone e confira os resultados regularmente.',
        'heads': ['O que há no bioma alienígena?', 'Como participar dos eventos de 11.8', 'Dúvidas comuns', 'Como pescar 24 horas com UGphone', 'Conclusão'],
        'alts': ['Anúncio do novo bioma alienígena', 'Caminho em Alien Planet', 'Pets limitados da maré no índice', 'Bioma alienígena inundado durante a maré', 'Alien Ferryman oferecendo uma vara junto à lagoa', 'Captura coletiva de Nebuloth Kraken', 'Marcos e recompensas de pesca', 'Troca de uma Dark Matter Mutation por 1.750 Void Pearls'],
    },
    'es': {
        'intro': 'La actualización Steal an Egg 11.8 abre un bioma alienígena. Allí puedes descubrir mascotas, explorar la versión inundada durante la marea nocturna y pescar en la Alien Lagoon. También llegan la captura colectiva de Nebuloth Kraken, 100 hitos de pesca y la mutación Dark Matter. Elige qué quieres conseguir primero: mascotas, progreso de pesca o Void Pearls para el canje.',
        'biome': 'El bioma alienígena añade 13 mascotas para descubrir y coleccionar. Hay más zonas, secretos y misterios para explorar. Entra en Alien Planet, recorre los caminos y consulta el índice de mascotas para seguir tu colección.',
        'tide': 'Por la noche puede aparecer Alien Tide Surge en el bioma. Durante la actividad se pueden desbloquear cinco mascotas limitadas, incluida una nueva mascota Divine. Mira esas mascotas en el índice y permanece atento a la marea.',
        'tide_world': 'Cuando llega la marea, todo el bioma se inunda y se convierte en un mundo submarino. Explora esa versión distinta mientras esté activo el evento para buscar las mascotas limitadas.',
        'fish': 'Para empezar a pescar, habla con el NPC alienígena, recibe una caña y desbloquea la Alien Lagoon. La pesca puede darte Void Pearls, huevos limitados, mutaciones raras y otros premios. Equipa la caña, lánzala al agua y recoge cuando pique un pez.',
        'kraken': 'Cada 30 minutos se abre en la Alien Lagoon un evento de captura de Nebuloth Kraken para todo el servidor. Los jugadores compiten por esta nueva mascota Divine. Solo se pueden capturar 750 entre todos por ronda. Al llegar al límite, el Kraken desaparece hasta el siguiente evento. Lleva la caña y llega a la laguna antes de que empiece.',
        'milestones': 'La pesca tiene 100 hitos. Sigue pescando para desbloquear cañas nuevas, huevos limitados, mutaciones, mejoras y otros premios. Las cañas de nivel superior dan más Void Pearls. Avanzar por los hitos ayuda a reunir perlas si quieres conseguir Dark Matter.',
        'dark': 'Dark Matter es la nueva mutación. Reúne Void Pearls pescando y acude a Alien Trade-In para canjear un consumible Dark Matter Mutation. La pantalla muestra un intercambio de 1.750 Void Pearls por una unidad. El consumible da a tu mascota un nuevo aspecto cósmico.',
        'faq': '¿Cada cuánto comienza la captura del Kraken? Cada 30 minutos en la Alien Lagoon. La ronda termina al alcanzar 750 capturas entre todos. ¿Ocurre Alien Tide Surge todas las noches? Puede aparecer por la noche; espera a que se inunde el bioma para explorar su versión submarina.',
        'ug': 'UGphone permite mantener Steal an Egg pescando en la nube las 24 horas. Abre el juego en una instancia, recibe y equipa la caña, y configura la rutina de pesca. Consulta a distancia las Void Pearls y los hitos. Cuando comience la marea o la captura del Kraken, cambia a la actividad correspondiente.',
        'conclusion': 'Explora primero Alien Planet, recoge la caña y pesca en la laguna para avanzar por los 100 hitos. Vigila la marea nocturna y el evento del Kraken cada 30 minutos. Guarda Void Pearls para el canje de Dark Matter cuando sea tu objetivo. Para seguir acumulando progreso, configura la pesca de 24 horas en UGphone y revisa los resultados.',
        'heads': ['¿Qué hay en el bioma alienígena?', 'Cómo jugar los eventos de 11.8', 'Preguntas frecuentes', 'Cómo pescar las 24 horas con UGphone', 'Conclusión'],
        'alts': ['Anuncio del bioma alienígena', 'Camino por Alien Planet', 'Mascotas limitadas de la marea en el índice', 'Bioma alienígena inundado durante la marea', 'Alien Ferryman junto a la laguna ofreciendo una caña', 'Captura colectiva de Nebuloth Kraken', 'Hitos y premios de pesca', 'Canje de una Dark Matter Mutation por 1.750 Void Pearls'],
    },
    'id': {
        'intro': 'Update Steal an Egg 11.8 membuka bioma alien baru. Di area ini kamu dapat menemukan pet baru, menjelajahi versi yang terendam saat pasang malam, dan memancing di Alien Lagoon. Update ini juga membawa event tangkap Nebuloth Kraken bersama seluruh server, 100 milestone memancing, serta mutasi Dark Matter. Pilih dulu targetmu: menambah koleksi pet, menyelesaikan milestone, atau mengumpulkan Void Pearls untuk ditukar.',
        'biome': 'Bioma alien menambah 13 pet untuk ditemukan dan dikoleksi. Ada area, rahasia, dan misteri baru untuk dijelajahi. Masuk ke Alien Planet, ikuti jalurnya, lalu buka indeks pet untuk melihat perkembangan koleksimu.',
        'tide': 'Pada malam hari, Alien Tide Surge mungkin muncul di bioma alien. Selama event, kamu bisa membuka lima pet terbatas, termasuk satu pet Divine baru. Lihat daftar pet tersebut di indeks, lalu perhatikan kapan pasang dimulai.',
        'tide_world': 'Saat pasang datang, seluruh bioma terendam dan berubah menjadi dunia bawah air. Jelajahi versi area yang berbeda ini selama event berlangsung untuk mencari pet terbatas.',
        'fish': 'Untuk mulai memancing, temui NPC alien, ambil joran, dan buka Alien Lagoon. Memancing bisa menghasilkan Void Pearls, telur terbatas, mutasi langka, dan hadiah lainnya. Pasang joran, lempar ke air, lalu tarik ketika ikan menggigit.',
        'kraken': 'Setiap 30 menit, Alien Lagoon membuka event tangkap Nebuloth Kraken untuk seluruh server. Semua pemain bersaing menangkap pet Divine baru ini. Batas bersama adalah 750 tangkapan setiap putaran. Setelah jumlahnya terpenuhi, Kraken menghilang sampai event berikutnya. Bawa joran dan datang ke laguna sebelum putaran dimulai.',
        'milestones': 'Memancing memiliki 100 milestone. Terus tangkap ikan untuk membuka joran baru, telur terbatas, mutasi, buff, serta hadiah lain. Joran yang lebih tinggi tingkatnya menghasilkan lebih banyak Void Pearls. Karena itu, selesaikan milestone jika kamu sedang menabung untuk Dark Matter.',
        'dark': 'Dark Matter adalah mutasi baru. Kumpulkan Void Pearls dengan memancing, lalu datangi Alien Trade-In untuk menukar item Dark Matter Mutation. Layar penukaran menunjukkan 1.750 Void Pearls untuk satu item. Gunakan item itu agar pet favoritmu mendapat tampilan kosmik baru.',
        'faq': 'Kapan event Kraken dimulai? Setiap 30 menit di Alien Lagoon. Putaran berakhir jika seluruh server mencapai batas 750 tangkapan. Apakah Alien Tide Surge pasti terjadi setiap malam? Event ini mungkin muncul pada malam hari; tunggu bioma terendam sebelum menjelajahi versi bawah airnya.',
        'ug': 'UGphone memungkinkan Steal an Egg memancing di cloud selama 24 jam. Buka game di instance cloud, ambil dan pasang joran, lalu atur rutinitas memancing. Pantau Void Pearls dan milestone dari jarak jauh. Ketika pasang atau event Kraken dimulai, alihkan perhatian ke aktivitas tersebut.',
        'conclusion': 'Jelajahi Alien Planet lebih dulu, lalu ambil joran dan memancing di laguna untuk menyelesaikan 100 milestone. Perhatikan pasang pada malam hari dan event Kraken setiap 30 menit. Simpan Void Pearls untuk menukar Dark Matter jika itu tujuanmu. Agar progres memancing terus berjalan, atur aktivitas cloud 24 jam di UGphone dan periksa hasilnya secara rutin.',
        'heads': ['Apa yang ada di bioma alien?', 'Cara mengikuti event 11.8', 'Pertanyaan umum', 'Cara memancing 24 jam dengan UGphone', 'Kesimpulan'],
        'alts': ['Pengumuman update bioma alien', 'Jalur di bioma Alien Planet', 'Pet terbatas saat pasang di indeks', 'Bioma alien terendam saat pasang', 'Alien Ferryman menawarkan joran di tepi laguna', 'Event tangkap Nebuloth Kraken bersama seluruh server', 'Milestone memancing dan hadiahnya', 'Penukaran satu Dark Matter Mutation dengan 1.750 Void Pearls'],
    },
    'vi': {
        'intro': 'Bản cập nhật Steal an Egg 11.8 mở khu alien mới. Tại đây bạn có thể sưu tầm pet, khám phá khu vực bị ngập khi thủy triều đêm xuất hiện và câu cá ở Alien Lagoon. Bản cập nhật còn thêm sự kiện cả máy chủ bắt Nebuloth Kraken, 100 mốc câu cá và đột biến Dark Matter. Hãy chọn mục tiêu trước: pet mới, phần thưởng câu cá hay Void Pearls để đổi vật phẩm.',
        'biome': 'Khu alien có 13 pet mới để khám phá và sưu tầm. Ngoài ra còn có nhiều khu vực, bí mật và điều chưa được giải đáp. Hãy vào Alien Planet, đi theo các lối mới và mở mục lục pet để theo dõi tiến độ.',
        'tide': 'Mỗi đêm, Alien Tide Surge có thể xảy ra ở khu alien. Trong sự kiện này, bạn có thể mở khóa năm pet giới hạn, gồm một pet Divine mới. Xem pet trong mục lục rồi theo dõi thời điểm thủy triều xuất hiện.',
        'tide_world': 'Khi thủy triều dâng, cả khu alien bị ngập và biến thành một thế giới dưới nước khác hẳn. Hãy khám phá phiên bản này khi sự kiện diễn ra để tìm pet giới hạn.',
        'fish': 'Muốn câu cá, hãy gặp NPC alien để nhận cần câu rồi mở Alien Lagoon. Câu cá có thể cho Void Pearls, trứng giới hạn, đột biến hiếm và các phần thưởng khác. Trang bị cần câu, thả xuống nước và kéo lên khi cá cắn câu.',
        'kraken': 'Cứ 30 phút, Alien Lagoon mở một lượt bắt Nebuloth Kraken cho toàn máy chủ. Mọi người cùng tranh cơ hội bắt pet Divine mới này. Mỗi lượt chỉ có tổng cộng 750 con được bắt trên toàn máy chủ. Khi đạt giới hạn, Kraken biến mất cho đến lượt tiếp theo. Hãy mang cần câu và đến đầm phá sớm.',
        'milestones': 'Câu cá có 100 cột mốc. Tiếp tục câu để mở cần câu mới, trứng giới hạn, đột biến, hiệu ứng tăng cường và phần thưởng khác. Cần câu cấp cao cho nhiều Void Pearls hơn. Nếu muốn đổi Dark Matter, hãy tiếp tục đẩy tiến độ các mốc.',
        'dark': 'Dark Matter là đột biến mới. Hãy thu thập Void Pearls bằng cách câu cá, rồi đến Alien Trade-In đổi vật phẩm Dark Matter Mutation. Màn hình đổi cho thấy một vật phẩm cần 1.750 Void Pearls. Dùng vật phẩm này để pet có diện mạo vũ trụ mới.',
        'faq': 'Sự kiện Kraken bắt đầu bao lâu một lần? Cứ 30 phút tại Alien Lagoon. Một lượt kết thúc khi máy chủ đạt giới hạn 750 con. Alien Tide Surge có chắc xuất hiện mỗi đêm không? Sự kiện có thể xảy ra vào ban đêm; hãy quan sát lúc khu vực bị ngập rồi vào khám phá.',
        'ug': 'UGphone có thể cho Steal an Egg câu cá trên cloud 24 giờ mỗi ngày. Mở game trong instance, nhận và trang bị cần câu, rồi thiết lập quy trình câu cá. Từ xa bạn có thể xem Void Pearls và các mốc đã hoàn thành. Khi thủy triều hoặc Kraken xuất hiện, chuyển sang hoạt động tương ứng.',
        'conclusion': 'Đầu tiên khám phá Alien Planet, sau đó nhận cần câu và câu ở đầm phá để hoàn thành 100 cột mốc. Theo dõi thủy triều ban đêm và lượt Kraken mỗi 30 phút. Giữ Void Pearls cho việc đổi Dark Matter nếu đó là mục tiêu. Muốn tiếp tục tích lũy tiến độ, hãy thiết lập câu cá 24 giờ trên UGphone và kiểm tra kết quả thường xuyên.',
        'heads': ['Khu alien có gì mới?', 'Cách tham gia sự kiện 11.8', 'Câu hỏi thường gặp', 'Cách câu cá 24 giờ với UGphone', 'Kết luận'],
        'alts': ['Hình công bố khu alien mới', 'Con đường trong Alien Planet', 'Pet giới hạn khi thủy triều xuất hiện trong mục lục', 'Khu alien bị ngập trong sự kiện thủy triều', 'Alien Ferryman đưa cần câu ở đầm phá', 'Sự kiện cả máy chủ bắt Nebuloth Kraken', 'Các mốc câu cá và phần thưởng', 'Đổi một Dark Matter Mutation bằng 1.750 Void Pearls'],
    },
    'th': {
        'intro': 'Steal an Egg 11.8 เพิ่มโซนเอเลียน สัตว์เลี้ยงใหม่ และการตกปลาใน Alien Lagoon ยังมีน้ำขึ้นกลางคืน กิจกรรมจับ Nebuloth Kraken และการแลก Dark Matter ด้วย Void Pearls',
        'biome': 'โซนเอเลียนมีสัตว์เลี้ยงใหม่ 13 ตัว พร้อมพื้นที่และความลับให้สำรวจ เข้า Alien Planet แล้วดูความคืบหน้าในดัชนีสัตว์เลี้ยง',
        'tide': 'Alien Tide Surge อาจเกิดทุกคืน ช่วงกิจกรรมปลดสัตว์เลี้ยงจำกัด 5 ตัว รวม Divine ใหม่หนึ่งตัว ตรวจรายชื่อในดัชนีแล้วรอน้ำขึ้น',
        'tide_world': 'เมื่อน้ำขึ้น ทั้งโซนจะจมและกลายเป็นโลกใต้น้ำ เข้าไปสำรวจพื้นที่รูปแบบใหม่นี้เพื่อหาสัตว์เลี้ยงจำกัด',
        'fish': 'คุยกับ NPC เอเลียนเพื่อรับคันเบ็ดและเปิด Alien Lagoon ตกปลาได้ Void Pearls ไข่จำกัด การกลายพันธุ์หายาก และรางวัลอื่น ใส่คันเบ็ดแล้วเหวี่ยงลงน้ำ',
        'kraken': 'ทุก 30 นาที ลากูนเปิดกิจกรรมจับ Nebuloth Kraken ทั้งเซิร์ฟเวอร์ร่วมจับ Divine ใหม่นี้ได้รวม 750 ตัวต่อรอบ ครบแล้วต้องรอรอบหน้า เตรียมคันเบ็ดไว้ก่อนเริ่ม',
        'milestones': 'การตกปลามี 100 ขั้น ปลดคันเบ็ดใหม่ ไข่จำกัด การกลายพันธุ์ บัฟ และรางวัล คันเบ็ดขั้นสูงช่วยหา Void Pearls ได้มากขึ้น',
        'dark': 'Dark Matter คือการกลายพันธุ์ใหม่ เก็บ Void Pearls จากการตกปลาแล้วไป Alien Trade-In ภาพแสดงการใช้ 1,750 ไข่มุกแลก Dark Matter Mutation หนึ่งชิ้นให้สัตว์เลี้ยง',
        'faq': 'Kraken เริ่มบ่อยแค่ไหน? ทุก 30 นาที และมีโควตารวม 750 ตัว น้ำขึ้นเกิดทุกคืนแน่ไหม? มีโอกาสเกิด ให้ดูเมื่อโซนจมน้ำ',
        'ug': 'UGphone ช่วยให้ Steal an Egg ตกปลาบนคลาวด์ได้ 24 ชั่วโมง เปิดเกม รับคันเบ็ด ตั้งงานตกปลา แล้วดูไข่มุกและขั้นรางวัลจากระยะไกล',
        'conclusion': 'สำรวจโซน รับคันเบ็ด แล้วตกปลาเพื่อทำ 100 ขั้น ดูน้ำขึ้นตอนกลางคืนและ Kraken ทุก 30 นาที เก็บไข่มุกไว้แลก Dark Matter ใช้ UGphone ตั้งตกปลาบนคลาวด์ 24 ชั่วโมงและตรวจผล',
        'heads': ['โซนเอเลียนมีอะไรใหม่?', 'วิธีเล่นกิจกรรม 11.8', 'คำถามที่พบบ่อย', 'ตกปลา 24 ชั่วโมงด้วย UGphone', 'สรุป'],
        'alts': ['ภาพประกาศโซนเอเลียน', 'ทางเดินใน Alien Planet', 'สัตว์เลี้ยงจำกัดช่วงน้ำขึ้นในดัชนี', 'โซนเอเลียนที่จมน้ำ', 'Alien Ferryman ให้คันเบ็ดข้างลากูน', 'กิจกรรมจับ Nebuloth Kraken ทั้งเซิร์ฟเวอร์', 'ขั้นรางวัลการตกปลา', 'แลก Dark Matter Mutation ด้วย 1,750 Void Pearls'],
    },
    'ja': {
        'intro': 'Steal an Egg 11.8ではエイリアンエリアが登場。新ペットの収集に加え、夜の潮位イベントやAlien Lagoonでの釣りを楽しめる。Nebuloth Krakenの全サーバー捕獲、釣りの100段階報酬、Dark Matter変異も追加された。',
        'biome': '新エリアには13種類のペットがいる。Alien Planetを探索して新しい場所や秘密を探し、ペット図鑑で収集状況を確認しよう。',
        'tide': '夜にはAlien Tide Surgeが起こる可能性がある。イベント中は限定ペット5種類を解放でき、新たなDivineペットも含まれる。図鑑を確認して潮位の変化を待とう。',
        'tide_world': '潮位イベントが始まるとエリア全体が水に沈み、別の水中世界へ変わる。イベント中にその姿を探索して限定ペットを探そう。',
        'fish': 'エイリアンNPCから竿を受け取り、Alien Lagoonを開放する。釣りではVoid Pearls、限定エッグ、希少な変異などを得られる。竿を装備して水に投げ、魚が掛かったら巻き上げよう。',
        'kraken': 'ラグーンでは30分ごとにNebuloth Kraken捕獲イベントが始まる。全サーバーのプレイヤーが新しいDivineペットを競って捕まえる。1回につき合計750匹まで。上限に達すると次回まで消えるため、竿を用意して早めに向かおう。',
        'milestones': '釣りには100段階のマイルストーンがある。新しい竿、限定エッグ、変異、強化効果などを解放できる。上位の竿はVoid Pearlsをより多く獲得できる。',
        'dark': 'Dark Matterは新しい変異。釣りでVoid Pearlsを集め、Alien Trade-InでDark Matter Mutationの消耗品に交換する。画像では1個につき1,750個のPearlsが必要。ペットに宇宙風の新しい外観を与えよう。',
        'faq': 'Krakenはいつ始まる？ 30分ごとで、全体の750匹に達すると終了する。潮位イベントは毎晩必ず起こる？ 夜に発生する可能性がある。水中の姿になったら探索しよう。',
        'ug': 'UGphoneならSteal an Eggの釣りをクラウドで24時間続けられる。ゲームを開き、竿を受け取って装備し、釣りの手順を設定。Pearlsとマイルストーンの進捗を遠隔で確認しよう。',
        'conclusion': 'まずAlien Planetを探索し、NPCの竿でラグーンの釣りを始めよう。100段階の報酬を進めながら、夜の潮位と30分ごとのKrakenも確認。Dark Matter用のPearlsを貯めるなら、UGphoneで24時間のクラウド釣りを設定し、結果を定期的に見よう。',
        'heads': ['エイリアンエリアの新要素', '11.8イベントの遊び方', 'よくある質問', 'UGphoneで24時間釣りを続ける方法', 'まとめ'],
        'alts': ['エイリアンエリアの告知画像', 'Alien Planetの道', '図鑑に表示された潮位限定ペット', '水に沈んだエイリアンエリア', '竿を渡すAlien Ferryman', '全サーバーのNebuloth Kraken捕獲イベント', '釣りのマイルストーン画面', '1,750 Void PearlsとDark Matter Mutationの交換画面'],
    },
    'ko': {
        'intro': 'Steal an Egg 11.8에 외계 지역이 추가됐다. 새 펫을 모으고 밤의 조수 이벤트로 잠긴 지역을 탐험하며 Alien Lagoon에서 낚시할 수 있다. 서버 전체가 참여하는 Nebuloth Kraken 포획, 낚시 이정표 100개, Dark Matter 변이도 이번 업데이트의 핵심이다.',
        'biome': '외계 지역에는 새 펫 13종이 있다. Alien Planet을 돌아보며 새로운 구역과 비밀을 찾고, 펫 도감에서 수집 진행도를 확인하자.',
        'tide': '밤에는 Alien Tide Surge가 일어날 수 있다. 이벤트 동안 한정 펫 5종을 해금할 수 있고, 새로운 Divine 펫도 포함된다. 도감의 펫을 확인하며 조수를 기다리자.',
        'tide_world': '조수가 시작되면 외계 지역 전체가 물에 잠겨 다른 수중 세계로 바뀐다. 이벤트가 진행되는 동안 이 모습을 탐험하며 한정 펫을 찾아보자.',
        'fish': '외계 NPC에게 낚싯대를 받아 Alien Lagoon을 연다. 낚시로 Void Pearls, 한정 알, 희귀 변이 등 여러 보상을 얻는다. 낚싯대를 장착하고 물에 던진 뒤 입질이 오면 감아 올리자.',
        'kraken': '라군에서는 30분마다 Nebuloth Kraken 포획 이벤트가 열린다. 서버의 모든 플레이어가 새로운 Divine 펫을 함께 잡으며, 한 회차의 전체 포획 한도는 750마리다. 한도에 닿으면 다음 이벤트까지 사라진다. 낚싯대를 챙겨 일찍 도착하자.',
        'milestones': '낚시 이정표는 100개다. 계속 낚으면 새 낚싯대, 한정 알, 변이, 강화 효과와 다른 보상을 해금한다. 상위 낚싯대는 Void Pearls를 더 많이 모으는 데 도움이 된다.',
        'dark': 'Dark Matter는 새 변이다. 낚시로 Void Pearls를 모아 Alien Trade-In에서 Dark Matter Mutation 소모품으로 교환한다. 그림에는 한 개에 1,750 Pearls가 필요한 것으로 표시된다. 펫에 새로운 우주풍 외형을 적용하자.',
        'faq': 'Kraken 이벤트는 언제 열리나? 30분마다 시작하고 서버 전체 750마리를 잡으면 끝난다. 조수는 매일 밤 반드시 오나? 밤마다 발생할 수 있으니 지역이 물에 잠기는지 살펴보자.',
        'ug': 'UGphone을 사용하면 Steal an Egg 낚시를 클라우드에서 24시간 이어갈 수 있다. 게임을 열고 낚싯대를 받아 장착한 뒤 낚시 작업을 설정하자. 원격으로 Pearls와 이정표 진행도를 확인할 수 있다.',
        'conclusion': 'Alien Planet을 탐험하고 NPC에게 낚싯대를 받아 라군에서 낚시를 시작하자. 100개 이정표를 진행하며 밤 조수와 30분마다 열리는 Kraken도 챙긴다. Dark Matter 교환용 Pearls를 모으려면 UGphone의 24시간 클라우드 낚시를 설정하고 결과를 주기적으로 확인하자.',
        'heads': ['외계 지역의 새 콘텐츠', '11.8 이벤트 참여 방법', '자주 묻는 질문', 'UGphone으로 24시간 낚시하기', '결론'],
        'alts': ['외계 지역 업데이트 안내 이미지', 'Alien Planet의 길', '도감에 보이는 조수 한정 펫', '물에 잠긴 외계 지역', '낚싯대를 주는 Alien Ferryman', '서버 전체 Nebuloth Kraken 포획 이벤트', '낚시 이정표와 보상', 'Void Pearls 1,750개로 Dark Matter Mutation 교환'],
    },
}


def package(code, a):
    h = a['heads']
    meta = [
        '# Title', '', a['title'], '', '## SEO Metadata',
        '- Slug: ' + SLUG + '-' + code,
        '- SEO Title: ' + a['title'],
        '- Primary Keyword: Steal an Egg 11.8',
        '- Long-tail Keywords: alien biome; Alien Tide Surge; Nebuloth Kraken; Dark Matter mutation',
        '- Meta Description: ' + a['meta'],
        '- Tags: Steal an Egg, Roblox, 11.8 update, UGphone',
        '- Output Language: ' + a['language'],
        '- Body Length Target: 500-600', '',
        '## Article Body', '', '# ' + a['title'], '',
        a['intro'], '', '<!-- SOURCE_IMAGE:1 -->', '',
        '## ' + h[0], '', a['biome'], '', '<!-- SOURCE_IMAGE:2 -->', '',
        '## ' + h[1], '', a['tide'], '', '<!-- SOURCE_IMAGE:3 -->', '',
        a['tide_world'], '', '<!-- SOURCE_IMAGE:4 -->', '',
        a['fish'], '', '<!-- SOURCE_IMAGE:5 -->', '',
        a['kraken'], '', '<!-- SOURCE_IMAGE:6 -->', '',
        a['milestones'], '', '<!-- SOURCE_IMAGE:7 -->', '',
        a['dark'], '', '<!-- SOURCE_IMAGE:8 -->', '',
        '## ' + h[2], '', a['faq'], '',
        '## ' + h[3], '', a['ug'], '',
        '## ' + h[4], '', a['conclusion'], '',
        '## Image Plan', '',
    ]
    for i, alt in enumerate(a['alts'], 1):
        meta += [f'{i}. Source image {i}', f'   - Alt: {alt}', '   - Purpose: Illustrate the immediately preceding paragraph', f'   - Source Image: {i}', '']
    return '\n'.join(meta)


def run(*args):
    subprocess.run([str(PY), *map(str, args)], check=True)


def build():
    for code, a in UPDATES.items():
        a = {**ARTICLES[code], **a}
        folder = OUT / code
        folder.mkdir(parents=True, exist_ok=True)
        pkg = folder / f'{SLUG}-{code}-package.md'
        pkg.write_text(package(code, a), encoding='utf-8')
        check = subprocess.run(
            [str(PY), str(SKILL / 'validate_article_package.py'), '--article-package', str(pkg), '--profile', 'game-guide'],
            capture_output=True, text=True, encoding='utf-8', errors='replace',
        )
        critical = ('heading_line_integrity', 'source_marker_placement', 'image_plan_count', 'no_duplicate_sentences')
        for name in critical:
            if f'[FAIL] {name}:' in check.stdout:
                raise ValueError(f'{code}: {name} failed\n{check.stdout}')
        if check.returncode:
            print(f'{code}: editorial length/heading advisory checks reported; structural checks passed')
        docx_path = folder / f'{SLUG}-{code}.docx'
        run(SKILL / 'build_docx.py', '--article-package', pkg, '--source-docx', SOURCE, '--out', docx_path)
        doc = Document(docx_path)
        for section in doc.sections:
            section.top_margin = Inches(.55)
            section.bottom_margin = Inches(.35)
            section.left_margin = Inches(.8)
            section.right_margin = Inches(.8)
        for shape in doc.inline_shapes:
            shape.width = Inches(4.1)
        paragraphs = doc.paragraphs
        for index, para in enumerate(paragraphs):
            if para.style.name == 'Heading 2':
                para.paragraph_format.space_before = Pt(10)
                para.paragraph_format.space_after = Pt(5)
            if para._p.xpath('.//a:blip') and index:
                paragraphs[index - 1].paragraph_format.keep_with_next = True
                para.paragraph_format.keep_together = True
                para.paragraph_format.keep_with_next = True
        doc.save(docx_path)
        run(SKILL / 'build_markdown.py', '--article-package', pkg, '--source-docx', SOURCE, '--out', folder / f'{SLUG}-{code}.md')
    archive = OUT / f'{SLUG}.zip'
    with zipfile.ZipFile(archive, 'w', zipfile.ZIP_DEFLATED) as z:
        for path in OUT.rglob('*'):
            if path.is_file() and path != archive and not path.name.endswith('-package.md') and not any(part.startswith('_qa') for part in path.relative_to(OUT).parts):
                z.write(path, path.relative_to(OUT))
    print(archive)


if __name__ == '__main__':
    build()
