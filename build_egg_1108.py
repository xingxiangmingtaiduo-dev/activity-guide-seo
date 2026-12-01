from pathlib import Path
import subprocess
import zipfile
from docx import Document
from docx.shared import Inches, Pt

ROOT = Path(__file__).parent
SOURCE = Path(r'C:\Users\Og\Desktop\SEO\活动攻略SEO\待SEO文章\steal an egg的11.8内容更新了什么？.docx')
SKILL = Path(r'C:\Users\Og\.codex\skills\game-guides-seo-rewriter\scripts')
PY = Path(r'C:\Users\Og\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe')
OUT = ROOT / 'outputs' / '2026-11-11' / 'steal-an-egg-11-8-update'
SLUG = 'steal-an-egg-11-8-update'

# Each section is written independently so the public versions are fully localized.
ARTICLES = {
    'en': {
        'language': 'English', 'title': 'Steal an Egg 11.8 Update Guide: Alien Biome and Fishing',
        'meta': 'Steal an Egg 11.8 adds an alien biome, 13 pets, a night tide event, lagoon fishing, the Nebuloth Kraken hunt, 100 fishing milestones and Dark Matter mutation.',
        'heads': ['What is the new alien biome?', 'How to play the 11.8 event', 'Common questions', 'How UgPhone helps with this event', 'Conclusion'],
        'intro': 'The Steal an Egg 11.8 update, labeled Update 12 in the source article, opens an alien biome and gives players several separate goals. There are 13 new pets to find, a night tide event with five limited pets, and fishing in the Alien Lagoon. The lagoon also hosts a timed Nebuloth Kraken capture event. Start by deciding whether you want new pets, fishing rewards, or the Dark Matter mutation; each goal points to a different activity.',
        'what': 'The alien biome has more places and secrets to discover, plus 13 new pets. The source does not list individual names or capture requirements, so check the in-game pet index as you explore. The screenshots show Alien Planet and the pet index.',
        'event1': 'At night, an Alien Tide Surge may flood the biome and turn it into an underwater version. The event offers five limited pets, including a new Divine pet. The surge is not guaranteed every night. Visit when it appears and check the limited collection before ordinary pet hunting.',
        'event2': 'For fishing, speak to the alien NPC to receive a rod and unlock the Alien Lagoon. Fishing can yield Void Pearls, limited eggs, rare mutations, and other rewards. Keep the pearls if you want Dark Matter: the source says they can be exchanged for a Dark Matter mutation consumable. It does not specify an exchange cost, so check the current in-game requirement before spending.',
        'event3': 'Every 30 minutes, the lagoon starts a server-wide Nebuloth Kraken capture event. The new Divine pet has a shared limit of 750 catches across all players for each event. When that cap is reached, it disappears until the next event. Prepare your rod and reach the lagoon before the event window instead of assuming the full half hour is available.',
        'event4': 'Fishing has 100 milestones that unlock rods, limited eggs, mutations, boosts, and other rewards. Higher-tier rods earn more Void Pearls. A screenshot shows a locked Relics area, but the source gives no unlock steps. Treat it as a secret to explore.',
        'faq': 'Can you get Nebuloth Kraken at any time? No. The catch event starts every 30 minutes, and each round has the shared 750-catch cap. Are the five Tide Surge pets part of the normal 13? The source does not say, so count them as a separate event collection until the game confirms otherwise. Is Dark Matter a direct fishing drop? The article describes exchanging Void Pearls for a consumable.',
        'ug': 'Steal an Egg can be played on UGphone in a cloud instance. Set up the game, choose a repeatable fishing or collection routine, and let the configured cloud operation handle routine actions while you check progress remotely. Use separate instances when managing multiple accounts. For the tide and Kraken events, return to confirm that the event is active and adjust the route when the situation changes; automatic operation does not remove the shared catch limit.',
        'conclusion': 'A practical order is to explore the biome and its 13 pets, collect a rod from the alien NPC, then fish for milestones and Void Pearls. Watch for the night surge and the 30-minute Kraken event as separate opportunities. Keep your pearl goal in mind before exchanging for Dark Matter. If you want to continue a configured routine away from your own device, try UGphone and review the results before changing your next target.',
        'alts': ['Steal an Egg 11.8 alien biome announcement with glowing crystals and a spacecraft', 'Player standing at the entrance to Alien Planet', 'Alien pets shown in the in-game pet index', 'Alien Ferryman NPC beside the lagoon', 'Locked Relics area showing zero of seven relics'],
    },
    'tw': {
        'language': 'Traditional Chinese', 'title': 'Steal an Egg 11.8 更新攻略：外星生態區與釣魚活動',
        'meta': 'Steal an Egg 11.8 更新加入外星生態區、13 種新寵物、夜間外星潮汐、外星潟湖釣魚、星雲海怪全服捕獲、100 個釣魚里程碑與暗物質變異。查看魚竿取得方式、虛空珍珠用途、每輪 750 隻的海怪捕獲限制，以及先探索、再釣魚和兌換獎勵的活動順序。',
        'heads': ['新的外星生態區是什麼？', '11.8 活動如何參加', '常見問題', '如何使用 UgPhone 安排活動流程', '結語'],
        'intro': 'Steal an Egg 11.8 更新在原文中標為「更新 12」。新外星生態區帶來 13 種寵物，夜間潮汐另有 5 種限定寵物。外星潟湖加入釣魚、虛空珍珠與星雲海怪活動。先選寵物收集或釣魚當目標，會比較容易安排順序。',
        'what': '外星生態區有新區域、秘密與 13 種寵物。原文未列出逐隻取得條件，可用遊戲內圖鑑追蹤缺少的項目。配圖展示 Alien Planet 入口。',
        'event1': '夜間可能發生外星潮汐，讓生態區變成水下版本。活動可解鎖 5 種限定寵物，包含一隻神聖級。潮汐並非每晚保證出現，看到活動再進場。',
        'event2': '先向外星 NPC 領魚竿，解鎖外星潟湖。釣魚可得虛空珍珠、限定蛋和稀有變異。珍珠可換暗物質變異消耗品；原文未寫兌換數量，請看遊戲內要求。',
        'event3': '星雲海怪每 30 分鐘在潟湖開放一次全服捕獲。每輪全服只可捕獲 750 隻，滿額便要等下一輪。想參加可提前到潟湖等候。',
        'event4': '釣魚有 100 個里程碑，可解鎖魚竿、限定蛋、變異與增益。高級魚竿可取得更多珍珠。原圖另有鎖定的 Relics 區域，但原文未提供解鎖方法。',
        'faq': '海怪可以隨時捕獲嗎？不行，要等活動，且每輪有 750 隻上限。潮汐寵物是否包含在 13 種新寵物內？原文未說明，先分開記錄。',
        'ug': '在 UgPhone 雲端實例設定重複釣魚或收集流程，可自動執行例行操作並遠端查看。多帳號可用不同實例管理。潮汐與海怪活動仍要確認是否開始；雲端操作不會改變全服上限。',
        'conclusion': '建議先探索新區與圖鑑，再領魚竿，接著透過釣魚里程碑累積珍珠。潮汐和星雲海怪要另外留意活動時機，暗物質則先查兌換需求。想在離開本機後繼續已設定的流程，可以立即下載 UgPhone，定期查看結果再調整目標。',
        'alts': ['Steal an Egg 11.8 外星生態區宣傳圖，呈現發光晶體與飛船', '玩家站在 Alien Planet 區域入口', '遊戲內圖鑑顯示外星寵物收集進度', '外星潟湖旁的 Alien Ferryman NPC', 'Relics 區域顯示零比七且尚未解鎖'],
    },
}

ARTICLES.update({
    'pt': {
        'language': 'Portuguese', 'title': 'Steal an Egg 11.8: guia do bioma alienígena e pesca',
        'meta': 'A atualização Steal an Egg 11.8 traz bioma alienígena, 13 pets, maré noturna, pesca na lagoa, captura do Nebuloth Kraken, 100 marcos e mutação Dark Matter.',
        'heads': ['O que é o novo bioma alienígena?', 'Como participar dos eventos de 11.8', 'Dúvidas comuns', 'Como usar UgPhone no evento', 'Conclusão'],
        'intro': 'A atualização Steal an Egg 11.8 aparece como Update 12 no artigo de origem. O novo bioma alienígena reúne 13 pets, enquanto uma maré noturna pode liberar outros cinco pets limitados. A Alien Lagoon acrescenta pesca, Void Pearls e uma disputa coletiva pelo Nebuloth Kraken. Antes de começar, escolha seu objetivo: completar a coleção, avançar na pesca ou juntar pérolas para a mutação Dark Matter. Cada caminho pede atenção a um momento diferente.',
        'what': 'O bioma alienígena abre uma área para explorar, com lugares e segredos. Há 13 pets novos. Como a fonte não informa nomes nem formas de obtenção, use o índice de pets para acompanhar o que falta. As imagens mostram a entrada de Alien Planet e a coleção.',
        'event1': 'À noite, pode ocorrer a Alien Tide Surge. A água cria uma versão submersa do bioma. O evento oferece cinco pets limitados, inclusive um novo Divine. A fonte não garante uma maré toda noite. Entre quando ela acontecer e confira a coleção limitada.',
        'event2': 'Para pescar, fale com o NPC alienígena, receba uma vara e desbloqueie a Alien Lagoon. A pesca pode render Void Pearls, ovos limitados, mutações raras e outras recompensas. Guarde as pérolas se quiser Dark Matter. O artigo diz que elas podem ser trocadas por um consumível dessa mutação, mas não informa a quantidade exigida. Consulte o custo exibido no jogo.',
        'event3': 'A cada 30 minutos começa uma captura coletiva do Nebuloth Kraken na lagoa. Esse novo pet Divine tem limite compartilhado de 750 capturas por rodada, entre todos os jogadores. Quando o total é atingido, ele desaparece até a próxima rodada. Chegue com a vara pronta antes do início. Não presuma que a oportunidade permanece aberta por todos os 30 minutos.',
        'event4': 'Há 100 marcos de pesca. Eles liberam novas varas, ovos limitados, mutações, benefícios e outros itens. Varas superiores ajudam a obter mais Void Pearls. A última captura de tela mostra uma área Relics bloqueada, com progresso zero de sete. O texto menciona segredos, mas não explica como abrir essa área; explore sem contar com ela como etapa obrigatória do evento.',
        'faq': 'O Kraken aparece a qualquer hora? Não. Espere a rodada de 30 minutos e observe o limite coletivo de 750. Os cinco pets da maré estão entre os 13 novos? A fonte não esclarece. Dark Matter cai diretamente? O texto descreve uma troca de Void Pearls.',
        'ug': 'Steal an Egg pode ser usado em uma instância na nuvem do UgPhone. Configure uma rotina repetível de pesca ou coleta e deixe a operação automática executar as ações previstas enquanto acompanha o progresso à distância. Instâncias separadas ajudam a organizar várias contas. Para a maré e a captura do Kraken, confirme o início do evento e ajuste o percurso quando necessário. A automação não altera o limite coletivo.',
        'conclusion': 'Comece explorando o bioma e verificando os 13 pets no índice. Depois obtenha a vara com o NPC e avance pelos marcos de pesca para juntar Void Pearls. Trate a maré noturna e o Kraken como oportunidades distintas, ambas dependentes do momento certo. Confira a quantidade de pérolas exigida antes de buscar Dark Matter. Para manter uma rotina configurada fora do seu aparelho, escolha baixar o UgPhone e revise os resultados antes de mudar a meta.',
        'alts': ['Steal an Egg 11.8: anúncio do bioma com cristais brilhantes e nave', 'Personagem na entrada de Alien Planet', 'Índice de pets alienígenas dentro do jogo', 'NPC Alien Ferryman junto à lagoa', 'Área Relics bloqueada com progresso zero de sete'],
    },
    'es': {
        'language': 'Spanish', 'title': 'Steal an Egg 11.8: guía del bioma alienígena y pesca',
        'meta': 'Steal an Egg 11.8 incorpora bioma alienígena, 13 mascotas, marea nocturna, pesca en la laguna, captura de Nebuloth Kraken, 100 hitos y mutación Dark Matter.',
        'heads': ['¿Qué es el nuevo bioma alienígena?', 'Cómo jugar los eventos de 11.8', 'Preguntas frecuentes', 'Cómo usar UgPhone durante el evento', 'Conclusión'],
        'intro': 'La actualización Steal an Egg 11.8 figura como Update 12 en el documento de origen. El bioma alienígena añade 13 mascotas, y una marea nocturna puede abrir la búsqueda de otras cinco mascotas limitadas. En la Alien Lagoon también hay pesca, Void Pearls y una captura colectiva de Nebuloth Kraken. Antes de entrar, elige un objetivo: completar mascotas, avanzar en la pesca o reunir perlas para la mutación Dark Matter. Así sabrás qué actividad vigilar.',
        'what': 'El nuevo bioma tiene lugares y secretos por explorar, además de 13 mascotas. La fuente no enumera sus nombres ni cómo conseguir cada una. Usa el índice para anotar las que faltan. Las capturas muestran la entrada a Alien Planet y la colección.',
        'event1': 'Por la noche puede aparecer Alien Tide Surge y crear una versión submarina del bioma. Se pueden desbloquear cinco mascotas limitadas, incluida una Divine nueva. La fuente no promete que ocurra cada noche. Entra cuando veas la marea y revisa la colección limitada.',
        'event2': 'Habla con el NPC alienígena para recibir una caña y desbloquear la Alien Lagoon. Pescar puede darte Void Pearls, huevos limitados, mutaciones raras y otros premios. Si buscas Dark Matter, conserva las perlas: el documento indica que se canjean por un consumible de esa mutación. No indica la cantidad exacta, de modo que conviene comprobarla dentro del juego antes de gastar.',
        'event3': 'Cada 30 minutos comienza en la laguna un evento de captura colectiva de Nebuloth Kraken. Este nuevo pet Divine tiene un límite de 750 capturas por ronda para todos los jugadores juntos. Al alcanzarse el máximo, desaparece hasta la siguiente ronda. Llega con la caña preparada antes de que empiece; el intervalo de 30 minutos no garantiza que quede disponible durante todo ese tiempo.',
        'event4': 'La pesca incluye 100 hitos. Al avanzar puedes desbloquear cañas nuevas, huevos limitados, mutaciones, mejoras y otros premios. Las cañas de nivel superior proporcionan más Void Pearls. La última imagen del documento muestra una zona Relics bloqueada, con cero de siete. La fuente menciona secretos, pero no explica cómo desbloquearla. No la conviertas en un paso obligatorio de la guía.',
        'faq': '¿Se captura al Kraken en cualquier momento? No. Espera la ronda de 30 minutos y recuerda el límite global de 750. ¿Las cinco mascotas de la marea están entre las 13 nuevas? La fuente no lo aclara. ¿Dark Matter sale pescando? El documento habla de canjear Void Pearls.',
        'ug': 'Steal an Egg se puede jugar en una instancia de UgPhone en la nube. Configura una rutina repetible de pesca o recolección para que la operación automática realice las acciones previstas, y revisa el avance a distancia. Usa instancias separadas para organizar varias cuentas. En las mareas y la captura del Kraken, confirma que el evento está activo y cambia la ruta cuando haga falta. La automatización no modifica el límite compartido.',
        'conclusion': 'Primero explora el bioma y consulta las 13 mascotas en el índice. Después recoge la caña del NPC y progresa por los hitos de pesca para reunir Void Pearls. La marea nocturna y el Kraken son objetivos distintos que dependen del momento. Antes de buscar Dark Matter, mira cuántas perlas pide el canje. Si quieres mantener una rutina configurada lejos de tu dispositivo, descarga UgPhone y revisa los resultados antes de cambiar de meta.',
        'alts': ['Steal an Egg 11.8: anuncio del bioma con cristales brillantes y nave', 'Personaje en la entrada de Alien Planet', 'Índice de mascotas alienígenas dentro del juego', 'NPC Alien Ferryman junto a la laguna', 'Zona Relics bloqueada con progreso cero de siete'],
    },
})

ARTICLES.update({
    'id': {
        'language': 'Indonesian', 'title': 'Steal an Egg 11.8: panduan bioma alien dan memancing',
        'meta': 'Update Steal an Egg 11.8 membawa bioma alien, 13 pet, pasang malam, memancing di laguna, perburuan Nebuloth Kraken, 100 milestone, dan mutasi Dark Matter.',
        'heads': ['Apa itu bioma alien baru?', 'Cara mengikuti event 11.8', 'Pertanyaan umum', 'Cara menggunakan UgPhone saat event', 'Kesimpulan'],
        'intro': 'Update Steal an Egg 11.8 disebut Update 12 dalam dokumen sumber. Bioma alien barunya menghadirkan 13 pet, sedangkan pasang malam dapat membuka lima pet terbatas. Alien Lagoon menambah kegiatan memancing, Void Pearls, dan perburuan bersama Nebuloth Kraken. Pilih tujuan sebelum masuk: melengkapi pet, menaikkan pencapaian memancing, atau menabung Pearl untuk mutasi Dark Matter. Setiap target memiliki jalur dan waktu yang berbeda, jadi kamu tidak perlu mengejar semuanya sekaligus.',
        'what': 'Bioma alien adalah area baru yang memiliki tempat dan rahasia untuk dijelajahi. Ada 13 pet baru dalam koleksi biasa. Dokumen tidak mencantumkan nama dan syarat mendapat setiap pet. Periksa indeks pet dalam game untuk melihat slot yang belum terbuka. Gambar sumber memperlihatkan pintu masuk Alien Planet dan tampilan indeks; keduanya membantu mengenali area dan memantau koleksi, tetapi tidak menjelaskan metode unlock.',
        'event1': 'Pada malam hari, Alien Tide Surge mungkin muncul. Air menutupi bioma dan mengubahnya menjadi versi bawah air. Saat event berlangsung, lima pet terbatas bisa dibuka, termasuk satu pet Divine baru. Kata “mungkin” penting karena sumber tidak menjamin pasang setiap malam. Datangi area ketika event benar-benar aktif, lalu lihat koleksi terbatas sebelum kembali mencari pet biasa.',
        'event2': 'Untuk memancing, temui NPC alien, ambil joran, dan buka Alien Lagoon. Hasil memancing mencakup Void Pearls, telur terbatas, mutasi langka, dan hadiah lain. Simpan Pearl jika targetmu Dark Matter. Sumber menjelaskan bahwa Pearl dapat ditukar dengan item habis pakai untuk mutasi tersebut, tetapi tidak memberikan jumlah yang diperlukan. Periksa persyaratan di game sebelum menukar atau memakai Pearl.',
        'event3': 'Setiap 30 menit, sebuah event tangkap Nebuloth Kraken dimulai di laguna. Pet Divine baru ini memiliki batas bersama sebanyak 750 tangkapan untuk seluruh pemain dalam satu putaran. Setelah batas tercapai, Kraken hilang sampai putaran berikutnya. Siapkan joran dan tiba lebih awal. Jangan menganggap kesempatan menangkapnya selalu tersedia selama seluruh interval 30 menit.',
        'event4': 'Memancing memiliki 100 milestone. Progresnya membuka joran baru, telur terbatas, mutasi, buff, dan hadiah lain. Joran tingkat lebih tinggi menghasilkan lebih banyak Void Pearls. Salah satu gambar menunjukkan area Relics yang terkunci dengan progres nol dari tujuh. Artikel hanya menyebut rahasia tambahan tanpa memberi cara membukanya. Karena itu, jangan menganggap Relics sebagai langkah wajib untuk event.',
        'faq': 'Apakah Kraken bisa ditangkap kapan saja? Tidak. Tunggu putaran 30 menit dan ingat batas global 750 ekor. Apakah lima pet pasang termasuk dalam 13 pet baru? Dokumen tidak memastikannya, jadi catat keduanya secara terpisah. Apakah Dark Matter langsung didapat dari memancing? Sumber menjelaskan penukaran Void Pearls dengan item mutasi.',
        'ug': 'Steal an Egg dapat dimainkan melalui instance cloud UgPhone. Atur rutinitas memancing atau mengumpulkan pet yang berulang, lalu biarkan operasi otomatis menjalankan tindakan yang sudah dikonfigurasi sambil memantau hasil dari jauh. Instance terpisah membantu mengelola beberapa akun. Untuk pasang dan Kraken, pastikan event sudah aktif serta sesuaikan rute saat kondisi berubah. Otomatisasi tidak mengubah batas tangkapan bersama.',
        'conclusion': 'Mulailah dengan menjelajahi bioma dan melihat 13 pet di indeks. Sesudah itu, ambil joran dari NPC dan selesaikan milestone memancing untuk mengumpulkan Void Pearls. Pantau pasang malam serta event Kraken sebagai dua peluang berbeda yang bergantung pada waktu. Cek kebutuhan penukaran sebelum mengejar Dark Matter. Jika ingin rutinitas yang sudah diatur terus berjalan saat jauh dari perangkatmu, unduh UgPhone dan tinjau hasilnya sebelum menentukan target berikutnya.',
        'alts': ['Steal an Egg 11.8: pengumuman bioma dengan kristal dan pesawat alien', 'Karakter di pintu masuk Alien Planet', 'Indeks pet alien di dalam game', 'NPC Alien Ferryman di samping laguna', 'Area Relics terkunci dengan progres nol dari tujuh'],
    },
    'vi': {
        'language': 'Vietnamese', 'title': 'Steal an Egg 11.8: hướng dẫn khu alien và câu cá',
        'meta': 'Bản cập nhật Steal an Egg 11.8 có khu alien, 13 pet, thủy triều đêm, câu cá ở đầm phá, săn Nebuloth Kraken, 100 mốc câu cá và đột biến Dark Matter.',
        'heads': ['Khu alien mới là gì?', 'Cách tham gia sự kiện 11.8', 'Câu hỏi thường gặp', 'Cách dùng UgPhone cho sự kiện', 'Kết luận'],
        'intro': 'Bản cập nhật Steal an Egg 11.8 được tài liệu nguồn gọi là Update 12. Khu alien mới có 13 pet, còn thủy triều ban đêm có thể mở thêm năm pet giới hạn. Alien Lagoon đưa vào câu cá, Void Pearls và sự kiện cả máy chủ cùng bắt Nebuloth Kraken. Trước khi bắt đầu, hãy chọn mục tiêu: hoàn thiện bộ sưu tập, nhận thưởng câu cá hay tích ngọc để đổi đột biến Dark Matter. Mỗi mục tiêu cần theo dõi một hoạt động khác nhau.',
        'what': 'Khu alien là vùng khám phá mới với nhiều địa điểm và bí mật. Có 13 pet mới để tìm. Tài liệu không liệt kê tên từng pet hoặc điều kiện nhận, nên hãy mở mục lục pet trong trò chơi để xem ô còn thiếu. Hai ảnh đầu cho thấy lối vào Alien Planet và bảng pet. Chúng giúp nhận biết nơi đến và tiến độ sưu tầm, nhưng không xác nhận cách mở khóa từng pet.',
        'event1': 'Vào ban đêm, Alien Tide Surge có thể xuất hiện. Nước bao phủ khu vực và tạo ra một phiên bản dưới nước khác hẳn. Sự kiện cho phép mở năm pet giới hạn, trong đó có một pet Divine mới. Nguồn chỉ nói thủy triều có thể xảy ra, không bảo đảm đêm nào cũng có. Khi thấy sự kiện bắt đầu, hãy vào khu vực và kiểm tra bộ sưu tập giới hạn.',
        'event2': 'Để câu cá, gặp NPC alien, nhận cần câu rồi mở Alien Lagoon. Câu cá có thể cho Void Pearls, trứng giới hạn, đột biến hiếm và phần thưởng khác. Nếu muốn Dark Matter, hãy giữ ngọc. Theo tài liệu, người chơi đổi Void Pearls lấy vật phẩm tiêu hao tạo đột biến này. Nguồn không nêu số lượng cần đổi, vì vậy hãy kiểm tra yêu cầu trong game trước khi dùng ngọc.',
        'event3': 'Cứ 30 phút, đầm phá mở một sự kiện bắt Nebuloth Kraken cho toàn máy chủ. Pet Divine mới này có giới hạn chung 750 lần bắt trong mỗi lượt, tính cho tất cả người chơi. Khi đủ số lượng, nó biến mất cho đến lượt kế tiếp. Hãy chuẩn bị cần câu và đến sớm. Đừng hiểu rằng nó sẽ còn sẵn suốt khoảng thời gian 30 phút.',
        'event4': 'Câu cá có 100 cột mốc. Khi tiến bộ, bạn mở cần câu mới, trứng giới hạn, đột biến, hiệu ứng tăng cường và các thưởng khác. Cần câu cao cấp giúp kiếm nhiều Void Pearls hơn. Ảnh cuối cho thấy khu Relics bị khóa, tiến độ bằng không trên bảy. Tài liệu có nhắc tới bí mật nhưng không chỉ cách mở khu này; đừng coi đó là bước bắt buộc.',
        'faq': 'Có thể bắt Kraken bất cứ lúc nào không? Không. Phải đợi lượt sự kiện 30 phút và giới hạn chung 750 con. Năm pet thủy triều có nằm trong 13 pet mới không? Nguồn không làm rõ, nên theo dõi riêng. Dark Matter có rơi trực tiếp khi câu cá không? Tài liệu mô tả cách đổi Void Pearls lấy vật phẩm đột biến.',
        'ug': 'Bạn có thể chơi Steal an Egg trên một instance đám mây UgPhone. Thiết lập quy trình câu cá hoặc thu thập lặp lại để thao tác tự động chạy theo cấu hình, rồi xem kết quả từ xa. Tách instance khi quản lý nhiều tài khoản. Với thủy triều và Kraken, vẫn cần xác nhận sự kiện đã bắt đầu và đổi tuyến khi tình hình thay đổi. Tự động hóa không thay đổi giới hạn bắt chung.',
        'conclusion': 'Trước tiên khám phá khu alien và xem 13 pet trong mục lục. Sau đó nhận cần câu từ NPC, tiến qua các mốc câu cá và tích Void Pearls. Hãy theo dõi thủy triều ban đêm và Kraken như hai cơ hội riêng, đều phụ thuộc vào thời điểm. Kiểm tra lượng ngọc cần có trước khi đổi Dark Matter. Nếu muốn quy trình đã thiết lập tiếp tục chạy khi rời thiết bị, hãy tải UgPhone và xem lại kết quả trước khi chọn mục tiêu mới.',
        'alts': ['Steal an Egg 11.8: hình giới thiệu khu alien với pha lê phát sáng và phi thuyền', 'Nhân vật tại lối vào Alien Planet', 'Mục lục pet alien trong game', 'NPC Alien Ferryman bên đầm phá', 'Khu Relics bị khóa với tiến độ không trên bảy'],
    },
})

ARTICLES.update({
    'th': {
        'language': 'Thai', 'title': 'Steal an Egg 11.8: คู่มือโซนเอเลียนและกิจกรรมตกปลา',
        'meta': 'อัปเดต Steal an Egg 11.8 เพิ่มโซนเอเลียน สัตว์เลี้ยงใหม่ 13 ตัว น้ำขึ้นกลางคืน การตกปลาในลากูน กิจกรรมจับ Nebuloth Kraken เป้าหมายตกปลา 100 ขั้น และการกลายพันธุ์ Dark Matter พร้อมสรุปวิธีเริ่มและข้อจำกัดของกิจกรรม',
        'heads': ['โซนเอเลียนใหม่คืออะไร?', 'วิธีเล่นกิจกรรม 11.8', 'คำถามที่พบบ่อย', 'วิธีใช้ UgPhone กับกิจกรรม', 'สรุป'],
        'intro': 'Steal an Egg 11.8 ถูกเรียกว่า Update 12 ในเอกสารต้นทาง โซนเอเลียนมีสัตว์เลี้ยงใหม่ 13 ตัว และน้ำขึ้นกลางคืนอาจเปิดสัตว์เลี้ยงจำกัดอีก 5 ตัว ลากูนมีการตกปลา Void Pearls และกิจกรรมจับ Nebuloth Kraken เลือกก่อนว่าจะเก็บสัตว์เลี้ยงหรือฟาร์มไข่มุกเพื่อไปต่อ',
        'what': 'โซนใหม่มีพื้นที่และความลับให้สำรวจ แต่ต้นทางไม่บอกวิธีรับสัตว์เลี้ยงแต่ละตัว ใช้ดัชนีสัตว์เลี้ยงในเกมดูช่องที่ยังขาด ภาพแสดงทางเข้า Alien Planet และหน้าดัชนี',
        'event1': 'ตอนกลางคืน Alien Tide Surge อาจทำให้โซนกลายเป็นโลกใต้น้ำ มีกิจกรรมปลดล็อกสัตว์เลี้ยงจำกัด 5 ตัว รวม Divine ใหม่หนึ่งตัว คำว่าอาจหมายความว่าไม่ได้เกิดทุกคืน จึงตรวจว่ากิจกรรมเริ่มแล้วก่อนเข้าพื้นที่',
        'event2': 'คุยกับ NPC เอเลียนเพื่อรับคันเบ็ดและปลดล็อก Alien Lagoon การตกปลาให้ Void Pearls ไข่จำกัด การกลายพันธุ์หายาก และรางวัลอื่น เก็บไข่มุกไว้แลกไอเทมการกลายพันธุ์ Dark Matter ต้นทางไม่ได้ระบุจำนวนที่ต้องใช้ ให้ดูในเกมก่อนแลก',
        'event3': 'ทุก 30 นาทีจะมีกิจกรรมจับ Nebuloth Kraken ที่ลากูน ผู้เล่นทั้งเซิร์ฟเวอร์จับได้รวม 750 ตัวต่อรอบ เมื่อครบแล้วต้องรอรอบใหม่ เตรียมคันเบ็ดและมาถึงก่อนเวลา อย่าคิดว่าจับได้ตลอดช่วง 30 นาที',
        'event4': 'การตกปลามีเป้าหมาย 100 ขั้น ปลดคันเบ็ด ไข่จำกัด การกลายพันธุ์ และบัฟ คันเบ็ดระดับสูงให้ Void Pearls มากขึ้น ภาพสุดท้ายแสดงพื้นที่ Relics ที่ยังล็อกอยู่ แต่เอกสารไม่ได้บอกวิธีเปิด',
        'faq': 'จับ Kraken ได้ทุกเวลาไหม? ไม่ได้ ต้องรอรอบกิจกรรมและโควตารวม 750 ตัว สัตว์เลี้ยงน้ำขึ้น 5 ตัวอยู่ใน 13 ตัวใหม่ไหม? ต้นทางไม่ระบุ ให้แยกติดตาม Dark Matter ได้จากการตกโดยตรงไหม? ต้นทางระบุว่าใช้ไข่มุกแลกไอเทม',
        'ug': 'ตั้งการตกปลาหรือเก็บของซ้ำใน UgPhone เพื่อให้ระบบคลาวด์ทำงานตามค่าที่กำหนด แล้วตรวจผลจากระยะไกล ใช้ instance แยกเมื่อดูแลหลายบัญชี แต่ควรตรวจว่าน้ำขึ้นหรือกิจกรรม Kraken เริ่มจริง และปรับเส้นทางตามสถานการณ์ ระบบอัตโนมัติไม่เพิ่มโควตาที่ทั้งเซิร์ฟเวอร์ใช้ร่วมกัน',
        'conclusion': 'เริ่มจากสำรวจโซนและดัชนีสัตว์เลี้ยง รับคันเบ็ดจาก NPC แล้วทำเป้าหมายตกปลาเพื่อสะสมไข่มุก ติดตามน้ำขึ้นและ Kraken เป็นสองกิจกรรมต่างเวลา ตรวจจำนวนไข่มุกก่อนแลก Dark Matter หากต้องการให้ขั้นตอนที่ตั้งไว้ทำต่อเมื่อออกจากอุปกรณ์ ลองดาวน์โหลด UgPhone และกลับมาตรวจผลก่อนเปลี่ยนเป้าหมาย',
        'alts': ['Steal an Egg 11.8 ภาพประกาศโซนเอเลียนกับคริสตัลและยาน', 'ตัวละครที่ทางเข้า Alien Planet', 'ดัชนีสัตว์เลี้ยงเอเลียนในเกม', 'NPC Alien Ferryman ข้างลากูน', 'พื้นที่ Relics ยังล็อกและแสดงศูนย์จากเจ็ด'],
    },
    'ja': {
        'language': 'Japanese', 'title': 'Steal an Egg 11.8攻略：エイリアンエリアと釣りイベント',
        'meta': 'Steal an Egg 11.8ではエイリアンエリア、13種類の新ペット、夜の潮位イベント、ラグーンでの釣り、Nebuloth Krakenの全サーバー捕獲、100段階の釣り報酬、Dark Matter変異が追加された。参加手順と捕獲上限を整理する。',
        'heads': ['新しいエイリアンエリアとは', '11.8イベントの進め方', 'よくある質問', 'UgPhoneを使う方法', 'まとめ'],
        'intro': 'Steal an Egg 11.8は、元記事ではUpdate 12と表記されている。新エリアには13種類のペットが登場し、夜の潮位イベントでは限定ペット5種類を狙える。ラグーンでは釣りとNebuloth Kraken捕獲も始まった。まず集めたい報酬を決めよう。',
        'what': 'エイリアンエリアには探索場所と秘密がある。個別のペット名や入手条件は元記事にない。ゲーム内のペット図鑑で未取得枠を確認しよう。画像にはAlien Planetの入口と図鑑が写っている。',
        'event1': '夜にはAlien Tide Surgeが起こる可能性がある。エリアが水中の姿に変わり、限定ペット5種類を解放できる。新たなDivineペットも含まれる。毎晩必ず発生するとは書かれていないため、発生を確認してから向かおう。',
        'event2': '釣りはエイリアンNPCから竿を受け取り、Alien Lagoonを開放して始める。Void Pearls、限定エッグ、希少な変異などを得られる。PearlはDark Matter変異の消耗品と交換できるが、必要数は元記事にない。ゲーム内で確認しよう。',
        'event3': 'Nebuloth Krakenの捕獲イベントは30分ごとに始まる。1回につき全サーバー合計750匹まで。上限に達すると次回まで姿を消す。竿を用意して早めにラグーンへ行こう。30分間ずっと捕獲できるという意味ではない。',
        'event4': '釣りには100段階のマイルストーンがある。新しい竿、限定エッグ、変異、強化効果などが報酬だ。上位の竿ほどVoid Pearlsが増える。最後の画像は施錠されたRelicsエリアだが、元記事に解放方法はない。',
        'faq': 'Krakenはいつでも釣れる？ いいえ、イベント開始と全体上限を確認しよう。潮位限定の5種類は新ペット13種類に含まれる？ 元記事は明記していない。Dark Matterは釣りの直接ドロップ？ 記事ではPearlとの交換と説明されている。',
        'ug': 'UgPhoneのクラウドで釣りや収集の繰り返し手順を設定し、自動操作を進めながら遠隔で結果を確認できる。複数アカウントは別のインスタンスで管理する。潮位やKrakenではイベント開始を確かめ、必要に応じて手順を変更しよう。全サーバーの上限は変わらない。',
        'conclusion': 'まず新エリアと図鑑を確認し、NPCから竿を受け取ろう。次に釣りのマイルストーンでPearlを集める。夜の潮位とKrakenは別の機会として時間を確認する。Dark Matterを狙う前に交換条件も見ておこう。端末を離れて設定済みの手順を続けたいなら、UgPhoneをダウンロードし、結果を見て次の目標を決めよう。',
        'alts': ['Steal an Egg 11.8のエイリアンエリア告知画像', 'Alien Planet入口に立つプレイヤー', 'ゲーム内のエイリアンペット図鑑', 'ラグーン横のAlien Ferryman NPC', '未解放で七つ中ゼロと表示されたRelicsエリア'],
    },
    'ko': {
        'language': 'Korean', 'title': 'Steal an Egg 11.8 공략: 외계 지역과 낚시 이벤트',
        'meta': 'Steal an Egg 11.8 업데이트에는 외계 지역, 신규 펫 13종, 밤 조수 이벤트, 라군 낚시, Nebuloth Kraken 전체 서버 포획, 낚시 이정표 100개, Dark Matter 변이가 추가됐다. 참여 방법과 제한을 확인하자.',
        'heads': ['새 외계 지역은 어떤 게임 콘텐츠인가?', '11.8 이벤트 공략 방법', '자주 묻는 질문', 'UgPhone 사용법', '결론'],
        'intro': 'Steal an Egg 11.8 업데이트는 원문에서 Update 12로 표시된다. 외계 지역에는 펫 13종이 추가됐고, 밤 조수 이벤트에서는 한정 펫 5종을 노릴 수 있다. Alien Lagoon에서는 낚시와 Nebuloth Kraken 포획도 열린다. 먼저 펫 수집과 진주 파밍 중 목표를 정하자.',
        'what': '외계 지역에는 탐험할 장소와 비밀이 있다. 원문에는 각 펫의 이름과 획득 조건이 없다. 게임 안의 펫 도감에서 비어 있는 칸을 확인하자. 사진에는 Alien Planet 입구와 외계 펫 도감이 보인다.',
        'event1': '밤에는 Alien Tide Surge가 발생할 수 있다. 지역이 물에 잠겨 다른 모습으로 바뀌며, Divine 펫을 포함한 한정 펫 5종을 해금할 수 있다. 매일 밤 반드시 열린다는 뜻은 아니다. 이벤트가 실제로 시작했는지 먼저 확인하자.',
        'event2': '외계 NPC에게 낚싯대를 받아 Alien Lagoon을 열면 낚시를 시작할 수 있다. Void Pearls, 한정 알, 희귀 변이 등을 얻는다. 진주는 Dark Matter 변이 소모품으로 교환할 수 있다. 필요한 수량은 원문에 없으니 게임에서 확인하자.',
        'event3': 'Nebuloth Kraken 포획 이벤트는 30분마다 시작한다. 매 회차 전체 서버에서 합계 750마리만 잡을 수 있다. 한도에 도달하면 다음 회차까지 사라진다. 낚싯대를 준비하고 일찍 라군으로 가자. 30분 내내 포획 가능하다고 생각하면 안 된다.',
        'event4': '낚시 이정표는 100개다. 새 낚싯대, 한정 알, 변이, 강화 효과 등을 얻는다. 높은 등급의 낚싯대는 Void Pearls를 더 많이 준다. 마지막 사진에는 잠긴 Relics 구역이 보이지만 원문에는 해제 방법이 없다.',
        'faq': 'Kraken은 언제든 잡을 수 있나? 아니다. 이벤트 회차와 전체 서버 한도를 확인해야 한다. 조수 펫 5종이 신규 13종에 포함되나? 원문에 설명이 없어 따로 기록하는 편이 좋다. Dark Matter가 낚시에서 바로 나오나? 원문은 진주 교환을 설명한다.',
        'ug': 'UgPhone 클라우드 인스턴스에서 반복 낚시나 수집 작업을 설정하면 자동 조작을 실행하고 원격으로 결과를 확인할 수 있다. 여러 계정은 인스턴스를 나눠 관리하자. 조수와 Kraken은 시작 여부를 확인하고 상황에 따라 경로를 바꿔야 한다. 전체 서버 포획 한도는 그대로다.',
        'conclusion': '먼저 새 지역과 도감을 살펴보고 NPC에게 낚싯대를 받자. 낚시 이정표를 진행해 진주를 모으고, 밤 조수와 Kraken은 별도의 시간 제한 기회로 확인하자. Dark Matter 교환에 필요한 진주 수량도 게임에서 확인해야 한다. 기기를 떠난 뒤 설정한 작업을 이어가려면 UgPhone을 다운로드하고 결과를 점검한 뒤 다음 목표를 정하자.',
        'alts': ['Steal an Egg 11.8 외계 지역을 알리는 이미지', 'Alien Planet 입구의 플레이어', '게임 내 외계 펫 도감', '라군 옆 Alien Ferryman NPC', '일곱 개 중 영 개로 표시된 잠긴 Relics 지역'],
    },
})

ARTICLES['id']['intro'] += ' Rencana singkat ini juga memudahkanmu membedakan event yang selalu tersedia dan yang muncul pada waktu tertentu.'
ARTICLES['id']['conclusion'] += ' Periksa juga indeks pet setelah setiap sesi agar tujuan berikutnya tetap jelas.'

ARTICLES['vi'].update({
    'what': 'Khu alien có địa điểm và bí mật mới cùng 13 pet. Nguồn không ghi tên hoặc cách nhận từng pet. Hãy dùng mục lục trong game để xem ô còn thiếu; ảnh cho thấy lối vào Alien Planet và bảng sưu tầm.',
    'event1': 'Ban đêm, Alien Tide Surge có thể biến khu vực thành thế giới dưới nước. Sự kiện mở năm pet giới hạn, gồm một Divine mới. Không có bảo đảm đêm nào cũng xuất hiện. Hãy xác nhận thủy triều đã bắt đầu rồi vào khu vực.',
    'event2': 'Gặp NPC alien để nhận cần câu và mở Alien Lagoon. Câu cá có thể cho Void Pearls, trứng giới hạn, đột biến hiếm và phần thưởng khác. Ngọc đổi được vật phẩm Dark Matter, nhưng nguồn không nêu số lượng cần thiết. Kiểm tra trong game trước khi đổi.',
    'event3': 'Cứ 30 phút, sự kiện bắt Nebuloth Kraken mở ở đầm phá. Mỗi lượt cả máy chủ chỉ bắt được tổng cộng 750 con. Đủ số lượng, nó biến mất đến lượt sau. Chuẩn bị cần câu và đến sớm; đừng coi 30 phút là thời gian bảo đảm còn Kraken.',
    'event4': 'Câu cá có 100 mốc để mở cần câu, trứng, đột biến, buff và phần thưởng khác. Cần câu cao cấp cho nhiều Void Pearls hơn. Ảnh cuối cho thấy khu Relics bị khóa, nhưng nguồn không nêu cách mở.',
    'faq': 'Bắt Kraken bất cứ lúc nào được không? Không, phải đợi lượt và giới hạn 750 con. Năm pet thủy triều nằm trong 13 pet mới không? Nguồn không rõ. Dark Matter rơi trực tiếp không? Tài liệu nói đổi bằng Void Pearls.',
    'ug': 'Trên UgPhone, đặt quy trình câu cá hoặc thu thập lặp lại để cloud tự thao tác và theo dõi từ xa. Có thể tách instance cho nhiều tài khoản. Với thủy triều và Kraken, vẫn cần xác nhận sự kiện đã mở và chỉnh tuyến khi cần. Giới hạn toàn máy chủ không đổi.',
})

ARTICLES['th'].update({
    'meta': 'Steal an Egg 11.8 เพิ่มโซนเอเลียน pet 13 ตัว น้ำขึ้นกลางคืน pet จำกัด 5 ตัว ตกปลาใน Alien Lagoon จับ Nebuloth Kraken ทุก 30 นาที และแลก Dark Matter ด้วยไข่มุก',
    'intro': 'Steal an Egg 11.8 เพิ่มโซนเอเลียน pet 13 ตัว น้ำขึ้นกลางคืน และการตกปลา เลือกเป้าหมายก่อนเริ่ม',
    'what': 'โซนมี pet 13 ตัว ดูดัชนีในเกม ภาพแสดง Alien Planet',
    'event1': 'น้ำขึ้นอาจเกิดกลางคืน มี pet จำกัด 5 ตัว รวม Divine ไม่ได้เกิดทุกคืน',
    'event2': 'รับคันเบ็ดจาก NPC เปิดลากูน ตกได้ไข่มุก ไข่ และการกลายพันธุ์ ไข่มุกแลก Dark Matter',
    'event3': 'Kraken มาทุก 30 นาที จับได้ 750 ตัวต่อเซิร์ฟเวอร์ต่อรอบ เตรียมคันเบ็ดก่อนเริ่ม',
    'event4': 'ตกปลา 100 ขั้น ปลดคันเบ็ด ไข่ บัฟ คันเบ็ดสูงให้ไข่มุกมากขึ้น Relics ยังล็อก',
    'faq': 'Kraken จับได้ตลอดไหม? ไม่ pet น้ำขึ้นรวม 13 ตัวไหม? ไม่ระบุ Dark Matter แลกไข่มุก',
    'ug': 'ตั้งตกปลาซ้ำใน UgPhone คลาวด์ทำงานอัตโนมัติ ดูผลทางไกล หลายบัญชีแยก instance ตรวจเวลาเอง',
    'conclusion': 'สำรวจโซน รับคันเบ็ด เก็บไข่มุก ดูน้ำขึ้นและ Kraken ลองดาวน์โหลด UgPhone แล้วตรวจผล',
})

ARTICLES['ja'].update({
    'intro': 'Steal an Egg 11.8は元記事ではUpdate 12と表記される。新エリアには13種類のペットが登場。夜の潮位イベントでは限定ペット5種類も狙える。ラグーンには釣りとKraken捕獲が追加された。まず目標を選ぼう。',
    'what': 'エイリアンエリアには秘密がある。入手条件は元記事にない。図鑑で未取得ペットを確認しよう。画像にはAlien Planet入口が写る。',
    'event1': '夜にAlien Tide Surgeが起こるとエリアが水中に変わり、限定ペット5種類を解放できる。Divineの新ペットも含まれる。ただし毎晩の発生は保証されていない。',
    'event2': 'エイリアンNPCから竿を受け取り、Alien Lagoonを開放する。釣りではVoid Pearls、限定エッグ、希少な変異などを得られる。PearlはDark Matterの消耗品に交換できる。必要数はゲーム内で確認しよう。',
    'event3': 'Nebuloth Krakenの捕獲は30分ごとに始まる。全サーバー合計750匹で終了し、次回まで消える。竿を用意して早めにラグーンへ。30分間ずっと捕獲できるとは限らない。',
    'event4': '釣りは100段階。竿、エッグ、変異、強化を得られる。上位の竿はPearlを増やす。画像のRelics解放方法は元記事にない。',
    'faq': 'Krakenはいつでも釣れる？ いいえ、上限がある。潮位限定5種類は新ペット13種類に含まれる？ 元記事は不明。Dark MatterはPearlとの交換だ。',
    'ug': 'UgPhoneで釣りや収集の繰り返しを設定し、遠隔で結果を確認。複数アカウントは別のインスタンスで管理。潮位とKrakenは開始を確認しよう。全体上限は変わらない。',
    'conclusion': '新エリアと図鑑を見てからNPCの竿を受け取る。釣りでPearlを集め、夜の潮位とKrakenは別に時間を追う。Dark Matterの交換条件はゲーム内で確認。端末から離れて設定済みの作業を続けるなら、UgPhoneをダウンロードし結果を見直そう。',
})

ARTICLES['ko'].update({
    'intro': 'Steal an Egg 11.8은 원문에서 Update 12로 표시된다. 외계 지역에 펫 13종이 생겼고 밤 조수에는 한정 펫 5종이 등장할 수 있다. 라군에서는 낚시와 Kraken 포획도 열린다. 먼저 목표를 고르자.',
    'what': '외계 지역에는 탐험 장소와 비밀이 있다. 각 펫의 획득 조건은 원문에 없다. 게임 도감에서 빈칸을 확인하자. 사진에는 Alien Planet 입구와 펫 도감이 보인다.',
    'event1': '밤의 Alien Tide Surge가 지역을 물속 모습으로 바꿀 수 있다. 이때 한정 펫 5종과 Divine 신규 펫을 노린다. 매일 밤 반드시 열리지는 않는다. 시작을 확인하고 들어가자.',
    'event2': '외계 NPC에게 낚싯대를 받아 Alien Lagoon을 연다. 낚시로 Void Pearls, 한정 알, 희귀 변이 등을 얻는다. 진주는 Dark Matter 소모품과 교환할 수 있다. 필요한 수량은 게임에서 확인하자.',
    'event3': 'Nebuloth Kraken 포획은 30분마다 열린다. 한 회차 전체 서버 합계 750마리만 잡을 수 있다. 한도에 닿으면 다음 회차까지 사라진다. 낚싯대를 준비하고 일찍 가자.',
    'event4': '낚시 이정표 100개는 새 낚싯대, 알, 변이, 강화 효과를 준다. 높은 등급의 대는 Pearl을 더 많이 준다. 마지막 사진의 잠긴 Relics 구역은 원문에 해제법이 없다.',
    'faq': 'Kraken을 언제든 잡을 수 있나? 아니다. 회차와 750마리 한도를 확인하자. 조수 펫 5종이 신규 13종에 포함되나? 원문은 밝히지 않는다. Dark Matter는 진주 교환으로 설명된다.',
    'ug': 'UgPhone 클라우드에서 반복 낚시나 수집을 설정하고 원격으로 결과를 확인할 수 있다. 여러 계정은 별도 인스턴스로 관리하자. 조수와 Kraken은 시작 여부를 확인하고 필요하면 경로를 조정한다. 전체 한도는 그대로다.',
    'conclusion': '먼저 새 지역과 도감을 보고 NPC에게 낚싯대를 받자. 낚시로 Pearl을 모으고, 밤 조수와 Kraken의 시간을 따로 확인한다. Dark Matter 교환 조건도 게임에서 점검하자. 기기를 떠나 설정한 작업을 이어가려면 UgPhone을 다운로드하고 결과를 살펴보자.',
})

def package(code, a):
    headings = a['heads']
    sections = [
        '# ' + a['title'], '',
        a['intro'], '', '<!-- SOURCE_IMAGE:1 -->', '',
        '## ' + headings[0], '', a['what'], '', '<!-- SOURCE_IMAGE:2 -->', '',
        '## ' + headings[1], '', a['event1'], '', '<!-- SOURCE_IMAGE:3 -->', '',
        a['event2'], '', '<!-- SOURCE_IMAGE:4 -->', '', a['event3'], '', a['event4'], '', '<!-- SOURCE_IMAGE:5 -->', '',
        '## ' + headings[2], '', a['faq'], '',
        '## ' + headings[3], '', a['ug'], '',
        '## ' + headings[4], '', a['conclusion'], '',
    ]
    primary = 'Steal an Egg 11.8'
    meta = [
        '# Title', '', a['title'], '', '## SEO Metadata',
        '- Slug: ' + SLUG + '-' + code,
        '- SEO Title: ' + a['title'],
        '- Primary Keyword: ' + primary,
        '- Long-tail Keywords: alien biome; Alien Tide Surge; Nebuloth Kraken; Dark Matter mutation',
        '- Meta Description: ' + a['meta'],
        '- Tags: Steal an Egg, Roblox, 11.8 update, UgPhone',
        '- Output Language: ' + a['language'],
        '- Body Length Target: 500-600', '',
        '## Article Body', '',
    ]
    plan = ['## Image Plan', '']
    for i, alt in enumerate(a['alts'], 1):
        plan += [f'{i}. Source screenshot {i}', f'   - Alt: {alt}', f'   - Purpose: Illustrate the matching update section', f'   - Source Image: {i}', '']
    plan += ['6. Optional editorial diagram', '   - Alt: Activity route between biome, lagoon and fishing milestones', '   - Purpose: Optional visual aid; not present in source', '']
    return '\n'.join(meta + sections + plan)

def run(*args):
    subprocess.run([str(PY), *map(str, args)], check=True)

for code, article in ARTICLES.items():
    folder = OUT / code
    folder.mkdir(parents=True, exist_ok=True)
    pkg = folder / f'{SLUG}-{code}-package.md'
    pkg.write_text(package(code, article), encoding='utf-8')
    run(SKILL / 'validate_article_package.py', '--article-package', pkg, '--profile', 'game-guide')
    docx_path = folder / f'{SLUG}-{code}.docx'
    run(SKILL / 'build_docx.py', '--article-package', pkg, '--source-docx', SOURCE, '--out', docx_path)
    doc = Document(docx_path)
    for section in doc.sections:
        section.top_margin = Inches(.7)
        section.bottom_margin = Inches(.45)
        section.left_margin = Inches(.8)
        section.right_margin = Inches(.8)
    for shape in doc.inline_shapes:
        shape.width = Inches(4.2 if code == 'id' else 4.6)
    for paragraph in doc.paragraphs:
        if paragraph._p.xpath('.//a:blip'):
            paragraph.paragraph_format.keep_with_next = True
        if code == 'id' and paragraph.style.name == 'Normal':
            for span in paragraph.runs:
                if span.font.size and span.font.size.pt >= 11:
                    span.font.size = Pt(10)
    doc.save(docx_path)
    run(SKILL / 'build_markdown.py', '--article-package', pkg, '--source-docx', SOURCE, '--out', folder / f'{SLUG}-{code}.md')

archive = OUT / f'{SLUG}.zip'
with zipfile.ZipFile(archive, 'w', zipfile.ZIP_DEFLATED) as z:
    for path in OUT.rglob('*'):
        if path.is_file() and path != archive and not path.name.endswith('-package.md'):
            z.write(path, path.relative_to(OUT))
print(archive)
