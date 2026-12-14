from __future__ import annotations

import re
import subprocess
import zipfile
from pathlib import Path

from docx import Document
from docx.shared import Inches, Pt


ROOT = Path(__file__).parent
SOURCE = Path(r'C:\Users\Og\Desktop\SEO\活动攻略SEO\待SEO文章\steal an egg更新 15——苔原生态区已上线！.docx')
SKILL = Path(r'C:\Users\Og\.codex\skills\game-guides-seo-rewriter\scripts')
PY = Path(r'C:\Program Files\WindowsApps\OpenAI.CodexPrimaryRuntime.v26-1123-915-0_26.1123.915.0_x64__3k8sg7r9htsxt\dependencies\python\python.exe')
SLUG = 'steal-an-egg-update-15-tundra-guide'
OUT = ROOT / 'outputs' / '2026-12-01' / SLUG


ARTICLES = {
    'tw': {
        'language': 'Traditional Chinese',
        'title': 'Steal an Egg 更新 15 苔原生物群系攻略',
        'meta': 'Steal an Egg 更新 15 苔原攻略：了解 8 種新寵物、解救冰封猛獁象、龍之世界 Boss、龍之通行證、雪花兌換與外星區域新門檻。',
        'heads': ['苔原與冰封猛獁象', '龍之世界與三種 Boss', '龍之熔爐與通行證獎勵', '雪花兌換與新秘密', '外星區域門檻調整', '常見問題', '用 UGphone 24 小時掛機', '結語'],
        'p': [
            'Steal an Egg 更新 15 開放限時終局生物群系「苔原」。這次內容圍繞解救冰封猛獁象、進入龍之世界、挑戰龍族 Boss 和收集獎勵；另有主世界秘密與外星區域門檻調整。先按解鎖順序推進，才不會混淆火石寶石、冰霜之心及龍之碎片的用途。',
            '苔原有 8 種全新寵物，其中包含 1 種神聖 Divine 級寵物。這是限時的終局區域；進入後可先查看寵物圖鑑，再探索地圖，確認尚未收集的目標。',
            '冰封猛獁象困在苔原。每晚有機會降下隕石，擊碎後可取得火石寶石 Firestone Gem。把寶石放在空置底座上，集齊 3 個底座便能解救猛獁象，同時解鎖龍之世界。',
            '進入龍之世界後，狩獵冰封怪物 Frostbound Monsters，有機會獲得冰霜之心 Frost Heart。與其他玩家合力把 6 個冰霜之心放上冰封祭壇，即可召喚三種龍族 Boss 之一。',
            'Boss 包括北極龍 Arctic Dragon、寒霜飛龍 Frostbite Wyvern 和遠古極光龍 Ancient Aurora Dragon。擊敗不同 Boss 可取得各自的龍之碎片，再帶到龍之熔爐兌換限時獎勵。',
            '龍之熔爐的獎勵有 3 種龍蛋，每種含 5 種新寵物，合計 15 種；另有冰霜、黑冰、極光 3 種限時變異，以及 3 款基地皮膚和 3 種武器。先確認想要的獎勵，再收集對應龍的碎片。',
            '擊敗龍族 Boss 也能推進龍之通行證。通行證可讓你把戰鬥過的 3 條龍收為寵物，其中 2 條為永恆 Eternal 級，1 條為神聖 Divine 級。想提高通行證等級，就持續參與 Boss 戰。',
            '冰封怪物還會掉落雪花。可與猛獁象交換龍之碎片，再拿碎片去龍之熔爐。這為收集熔爐獎勵增加一條路線；兌換前先查看所選碎片與目標獎勵是否相符。',
            '主世界新增可供所有玩家尋找的秘密。配圖展示冰晶場景、Project K 輸入畫面與冰洞開啟的線索；探索時可留意場景中可互動的物件。',
            '冰洞開啟後，畫面可見洞內的冰雕與展示台。龍之世界另有全新的神聖融合可探索；這兩項秘密都值得在完成主要解鎖流程後尋找。',
            '外星生物群系的速度門檻由 250B 降至 150B。若此前被門檻擋住，現在可查看自己的速度並再次前往入口，較早開啟外星區域探索。',
        ],
        'faq': '如何解鎖龍之世界？在苔原擊碎夜間隕石，將火石寶石放滿 3 個底座。如何召喚龍 Boss？收集 6 個冰霜之心並放到冰封祭壇。',
        'ug': '等待夜間隕石或安排遊戲日常時，可用 UGphone 在雲端讓 Steal an Egg 24 小時於跑步機掛機，或進行釣魚掛機。開啟雲端遊戲並設定對應操作後，遠端查看進度；要打怪、放置材料或挑戰 Boss 時再切回遊戲。',
        'conclusion': '更新 15 的主線是探索苔原、解救猛獁象、進入龍之世界，再用冰霜之心召喚 Boss。龍之碎片、通行證與雪花兌換則對應不同收集目標。下載 UGphone，設定 24 小時跑步機或釣魚掛機，並在需要手動挑戰時查看遊戲。',
        'alts': ['苔原更新宣傳圖與冰雪猛獁象', '苔原新寵物圖鑑畫面', '冰封猛獁象前的三座底座', '冰封祭壇顯示六個冰霜之心', '擊敗寒霜飛龍取得龍之碎片', '龍之熔爐的龍蛋變異與裝備獎勵', '龍之通行證及三條龍的獎勵', '雪花兌換龍之碎片的畫面', '主世界秘密與冰洞開啟線索', '冰洞內部的冰雕與展示台', '外星生物群系入口與速度提示'],
    },
    'en': {
        'language': 'English',
        'title': 'Steal an Egg Update 15 Tundra Guide',
        'meta': 'Steal an Egg Update 15 guide: discover Tundra pets, free the Frozen Mammoth, unlock Dragon World, fight dragon bosses, earn Dragon Pass rewards, and check the new Alien speed requirement.',
        'heads': ['Tundra and the Frozen Mammoth', 'Dragon World and its bosses', 'Dragon Forge and Dragon Pass rewards', 'Snowflakes and new secrets', 'Alien biome speed change', 'Common questions', 'AFK for 24 hours with UGphone', 'Conclusion'],
        'p': [
            'Steal an Egg Update 15 opens the limited Tundra endgame biome. Its main path leads from freeing the Frozen Mammoth to entering Dragon World, fighting bosses, and collecting Dragon Forge rewards. There are also secrets to explore and a lower Alien biome speed requirement. Follow the unlock steps in order so the different materials stay clear.',
            'Tundra contains eight new pets, including one Divine pet. Explore the limited biome and check your Pet Index to see which creatures you still need. The new area is also where the Frozen Mammoth rescue begins.',
            'A Frozen Mammoth is trapped in Tundra. Each night, a meteorite has a chance to fall. Break it for a Firestone Gem, then place the gem on an empty pedestal. Fill all three pedestals to free the mammoth and unlock Dragon World.',
            'In Dragon World, hunt Frostbound Monsters for a chance to get Frost Hearts. Work with other players to place six Frost Hearts on the Frozen Altar. That summons one of three dragon bosses, so collect the hearts before heading to the altar.',
            'The bosses are the Arctic Dragon, Frostbite Wyvern, and Ancient Aurora Dragon. Each drops its own Dragon Fragments when defeated. Take those fragments to the Dragon Forge to exchange them for limited rewards; choose the dragon that matches the prize you want.',
            'The Forge offers three dragon eggs with five new pets in each, for 15 pets altogether. It also offers three limited mutations—Arctic, Black Ice, and Aurora—plus three base skins and three weapons. Check the reward you want before spending fragments.',
            'Defeating dragon bosses also advances the Dragon Pass. Its rewards include pet versions of the three dragons you fight: two Eternal dragons and one Divine dragon. Keep participating in boss fights to raise your pass level and claim more rewards.',
            'Frostbound Monsters also drop Snowflakes. Exchange them with the Mammoth for Dragon Fragments, then use those fragments at the Forge. This gives you another route toward the dragon rewards. Check which fragment the exchange offers before you trade.',
            'All players can search for new secrets in the main world. The screenshot shows a trail from an icy scene to a Project K keypad and an opened Ice Cave. Look for interactable clues while exploring the map.',
            'Inside the Ice Cave, the screenshot shows large frozen statues and display pedestals. Dragon World also contains a new Divine fusion to discover. Return to these secrets after you have progressed through the main unlock path.',
            'The speed needed to enter the Alien biome has dropped from 250B to 150B. If the old requirement blocked you, check your current speed and revisit the entrance. You may be able to explore the area sooner.',
        ],
        'faq': 'How do you unlock Dragon World? Break a nighttime meteorite in Tundra and fill three pedestals with Firestone Gems. How do you summon a dragon boss? Place six Frost Hearts from Frostbound Monsters on the Frozen Altar.',
        'ug': 'While waiting for nighttime meteorites or handling routine play, UGphone can keep Steal an Egg running in the cloud for 24-hour treadmill AFK or fishing AFK. Open the game on your cloud phone, set up the chosen activity, and check progress remotely. Return to the game for monster hunts, material placement, and boss fights.',
        'conclusion': 'Explore Tundra, free the Mammoth, enter Dragon World, and collect Frost Hearts to summon bosses. Dragon Fragments, the Pass, and Snowflake exchanges support different reward goals. Download UGphone to set up 24-hour treadmill or fishing AFK, then check the game when an active challenge is due.',
        'alts': ['Tundra update artwork with an icy mammoth', 'Pet Index showing new Tundra pets', 'Three pedestals before the Frozen Mammoth', 'Frozen Altar showing six Frost Hearts', 'Frostbite Wyvern defeat and Dragon Fragments', 'Dragon Forge eggs mutations and equipment', 'Dragon Pass rewards and dragon pets', 'Snowflakes traded for Dragon Fragments', 'Main world secret and Ice Cave clues', 'Frozen statues inside the Ice Cave', 'Alien biome entrance and speed sign'],
    },
    'pt': {
        'language': 'Portuguese',
        'title': 'Steal an Egg Atualização 15: guia da Tundra',
        'meta': 'Guia da atualização 15 de Steal an Egg: pets da Tundra, Mamute Congelado, Mundo dos Dragões, chefes, Dragon Pass, troca de flocos de neve e novo requisito do bioma Alien.',
        'heads': ['Tundra e Mamute Congelado', 'Mundo dos Dragões e chefes', 'Recompensas da Forja e do Passe', 'Flocos de neve e segredos', 'Mudança no bioma Alien', 'Perguntas frequentes', 'AFK por 24 horas com UGphone', 'Conclusão'],
        'p': [
            'A atualização 15 de Steal an Egg abre a Tundra, um bioma final por tempo limitado. O caminho principal passa pelo resgate do Mamute Congelado, pela entrada no Mundo dos Dragões e pelos chefes que dão materiais para recompensas. Há ainda novos segredos e uma exigência menor para o bioma Alien. Siga a ordem de desbloqueio para não confundir os materiais.',
            'A Tundra tem oito pets novos, incluindo um da raridade Divina. Explore a região limitada e consulte o índice de pets para ver quais faltam na sua coleção. É nesse bioma que começa o resgate do mamute.',
            'O Mamute Congelado está preso na Tundra. A cada noite, um meteorito pode cair. Quebre-o para obter uma Firestone Gem e coloque a gema em um pedestal vazio. Ao preencher os três pedestais, você liberta o mamute e desbloqueia o Mundo dos Dragões.',
            'No Mundo dos Dragões, cace Frostbound Monsters para ter chance de receber Frost Hearts. Junte-se a outros jogadores e coloque seis corações no Altar Congelado. Assim, vocês invocam um entre três chefes dragões.',
            'Os chefes são Arctic Dragon, Frostbite Wyvern e Ancient Aurora Dragon. Cada um deixa seus próprios Dragon Fragments ao ser derrotado. Leve os fragmentos à Dragon Forge para trocá-los por recompensas limitadas; escolha o chefe conforme o prêmio desejado.',
            'A Forja oferece três ovos de dragão com cinco pets novos cada, totalizando 15. Também há três mutações limitadas — Arctic, Black Ice e Aurora — além de três visuais de base e três armas. Confira o prêmio antes de gastar os fragmentos.',
            'Derrotar chefes também avança o Dragon Pass. Entre as recompensas estão versões pet dos três dragões enfrentados: dois de raridade Eternal e um de raridade Divine. Participe de mais batalhas para subir de nível no passe.',
            'Os Frostbound Monsters também dão Snowflakes. Troque-os com o Mamute por Dragon Fragments e use os fragmentos na Forja. Essa é outra forma de buscar as recompensas; confira qual tipo de fragmento está sendo oferecido.',
            'Todos os jogadores podem procurar segredos no mundo principal. A imagem mostra pistas que passam por um cenário gelado, um teclado do Project K e a abertura da Ice Cave. Observe objetos interativos ao explorar.',
            'Dentro da Ice Cave, a imagem mostra grandes estátuas congeladas e pedestais. O Mundo dos Dragões também esconde uma nova fusão Divine. Explore essas descobertas depois de avançar nas etapas principais.',
            'A velocidade exigida para entrar no bioma Alien caiu de 250B para 150B. Se o limite anterior impedia sua entrada, confira sua velocidade e volte ao portal para iniciar a exploração mais cedo.',
        ],
        'faq': 'Como abrir o Mundo dos Dragões? Quebre meteoritos noturnos na Tundra e preencha três pedestais com Firestone Gems. Como invocar um chefe? Coloque seis Frost Hearts dos Frostbound Monsters no Altar Congelado.',
        'ug': 'Enquanto espera os meteoritos ou cuida da rotina, o UGphone pode manter Steal an Egg na nuvem por 24 horas em AFK na esteira ou na pesca. Abra o jogo no celular em nuvem, configure a atividade e acompanhe o progresso à distância. Volte para caçar monstros, colocar materiais e enfrentar chefes.',
        'conclusion': 'Explore a Tundra, liberte o mamute e reúna Frost Hearts no Mundo dos Dragões para invocar chefes. Fragmentos, passe e trocas de flocos atendem a objetivos diferentes. Baixe o UGphone, configure 24 horas de AFK na esteira ou na pesca e acompanhe o jogo nas etapas ativas.',
        'alts': ['Arte da Tundra com mamute gelado', 'Índice de pets da Tundra', 'Três pedestais diante do mamute', 'Altar Congelado com seis corações', 'Fragmentos após derrotar Frostbite Wyvern', 'Recompensas da Dragon Forge', 'Dragon Pass e pets dragões', 'Troca de flocos por fragmentos', 'Pistas do segredo e da Ice Cave', 'Estátuas dentro da Ice Cave', 'Entrada do bioma Alien e aviso de velocidade'],
    },
    'es': {
        'language': 'Spanish',
        'title': 'Steal an Egg actualización 15: guía de la Tundra',
        'meta': 'Guía de Steal an Egg actualización 15: mascotas de la Tundra, Mamut Congelado, Mundo Dragón, jefes, Dragon Pass, copos de nieve y nuevo requisito del bioma Alien.',
        'heads': ['Tundra y Mamut Congelado', 'Mundo Dragón y sus jefes', 'Recompensas de la Forja y el Pase', 'Copos de nieve y secretos', 'Cambio del bioma Alien', 'Preguntas frecuentes', 'AFK 24 horas con UGphone', 'Conclusión'],
        'p': [
            'La actualización 15 de Steal an Egg abre la Tundra, un bioma final por tiempo limitado. La ruta principal consiste en liberar al Mamut Congelado, entrar en el Mundo Dragón y derrotar jefes para conseguir recompensas. También hay secretos nuevos y un requisito de velocidad menor para el bioma Alien. Sigue los desbloqueos en orden para distinguir bien cada material.',
            'La Tundra contiene ocho mascotas nuevas, incluida una de rareza Divine. Explora esta zona limitada y revisa el índice de mascotas para ver cuáles te faltan. El rescate del mamut comienza aquí.',
            'El Mamut Congelado está atrapado en la Tundra. Cada noche existe la posibilidad de que caiga un meteorito. Rómpelo para conseguir una Firestone Gem y colócala en un pedestal vacío. Llena los tres pedestales para liberar al mamut y desbloquear el Mundo Dragón.',
            'En el Mundo Dragón, caza Frostbound Monsters para tener la oportunidad de obtener Frost Hearts. Coopera con otros jugadores y coloca seis corazones en el Altar Congelado. Así invocaréis a uno de los tres jefes dragón.',
            'Los jefes son Arctic Dragon, Frostbite Wyvern y Ancient Aurora Dragon. Cada uno suelta sus propios Dragon Fragments al ser derrotado. Lleva los fragmentos a la Dragon Forge y canjéalos por recompensas limitadas; elige el jefe según el premio que buscas.',
            'La Forja ofrece tres huevos de dragón con cinco mascotas nuevas cada uno, quince en total. También hay tres mutaciones limitadas — Arctic, Black Ice y Aurora —, tres diseños de base y tres armas. Comprueba el premio antes de gastar los fragmentos.',
            'Derrotar dragones también aumenta el progreso del Dragon Pass. Sus premios incluyen versiones mascota de los tres dragones combatidos: dos de rareza Eternal y uno Divine. Participa en más combates para subir de nivel y reclamar recompensas.',
            'Los Frostbound Monsters también dejan Snowflakes. Cámbialos con el Mamut por Dragon Fragments y usa los fragmentos en la Forja. Es otra ruta para conseguir premios; revisa qué fragmento ofrece cada intercambio.',
            'Todos los jugadores pueden buscar secretos nuevos en el mundo principal. La imagen muestra pistas entre un entorno helado, el teclado de Project K y la apertura de la Ice Cave. Fíjate en objetos interactivos mientras exploras.',
            'Dentro de la Ice Cave se ven grandes estatuas congeladas y pedestales. El Mundo Dragón también contiene una nueva fusión Divine por descubrir. Vuelve a estos secretos tras avanzar en la ruta principal.',
            'La velocidad necesaria para entrar en el bioma Alien bajó de 250B a 150B. Si el límite anterior te impedía entrar, comprueba tu velocidad y regresa al acceso. Ahora podrías explorar la zona antes.',
        ],
        'faq': '¿Cómo se desbloquea el Mundo Dragón? Rompe meteoritos nocturnos en la Tundra y llena tres pedestales con Firestone Gems. ¿Cómo se invoca un jefe? Coloca seis Frost Hearts de Frostbound Monsters en el Altar Congelado.',
        'ug': 'Mientras esperas meteoritos o haces tareas habituales, UGphone puede mantener Steal an Egg en la nube durante 24 horas en AFK en la cinta de correr o pescando. Abre el juego en el teléfono en la nube, configura la actividad y consulta el progreso a distancia. Vuelve para cazar, colocar materiales y luchar contra jefes.',
        'conclusion': 'Explora la Tundra, libera al mamut y reúne Frost Hearts en el Mundo Dragón para invocar jefes. Los fragmentos, el pase y los copos sirven para distintas recompensas. Descarga UGphone, configura 24 horas de AFK en la cinta de correr o pescando y consulta el juego cuando toque una actividad.',
        'alts': ['Arte de la Tundra con mamut helado', 'Índice de mascotas de la Tundra', 'Tres pedestales frente al mamut', 'Altar Congelado con seis corazones', 'Fragmentos al vencer a Frostbite Wyvern', 'Premios de la Dragon Forge', 'Dragon Pass y mascotas dragón', 'Canje de copos por fragmentos', 'Pistas del secreto y la Ice Cave', 'Estatuas en la Ice Cave', 'Acceso al bioma Alien y aviso de velocidad'],
    },
    'id': {
        'language': 'Indonesian',
        'title': 'Steal an Egg Update 15: Panduan Bioma Tundra',
        'meta': 'Panduan Steal an Egg Update 15: delapan pet Tundra, Frozen Mammoth, Dragon World, bos naga, Dragon Pass, penukaran Snowflakes, rahasia baru, dan syarat kecepatan Alien.',
        'heads': ['Tundra dan Frozen Mammoth', 'Dragon World dan bos naga', 'Hadiah Dragon Forge dan Pass', 'Snowflakes dan rahasia baru', 'Perubahan bioma Alien', 'Pertanyaan umum', 'AFK 24 jam dengan UGphone', 'Kesimpulan'],
        'p': [
            'Steal an Egg Update 15 membuka Tundra, bioma akhir yang tersedia terbatas. Jalur utamanya dimulai dengan menyelamatkan Frozen Mammoth, membuka Dragon World, lalu melawan bos untuk hadiah Dragon Forge. Ada pula rahasia baru dan syarat kecepatan Alien yang lebih rendah. Ikuti urutan pembukaan area agar fungsi setiap material tetap jelas.',
            'Tundra memiliki delapan pet baru, termasuk satu pet Divine. Jelajahi bioma terbatas ini dan periksa Pet Index untuk melihat pet yang belum terkumpul. Penyelamatan mammoth juga dimulai di sini.',
            'Frozen Mammoth terperangkap di Tundra. Setiap malam, meteorit berpeluang jatuh. Hancurkan meteorit untuk memperoleh Firestone Gem, lalu letakkan permata pada alas yang kosong. Isi ketiga alas untuk membebaskan mammoth dan membuka Dragon World.',
            'Di Dragon World, buru Frostbound Monsters untuk peluang mendapatkan Frost Hearts. Bekerja sama dengan pemain lain untuk menaruh enam hati di Frozen Altar. Tindakan ini memanggil salah satu dari tiga bos naga.',
            'Bosnya adalah Arctic Dragon, Frostbite Wyvern, dan Ancient Aurora Dragon. Masing-masing menjatuhkan Dragon Fragments sendiri saat dikalahkan. Bawa fragmen ke Dragon Forge untuk menukarnya dengan hadiah terbatas; pilih bos sesuai hadiah yang diincar.',
            'Forge menawarkan tiga telur naga berisi lima pet baru masing-masing, sehingga totalnya 15 pet. Ada pula tiga mutasi terbatas—Arctic, Black Ice, dan Aurora—serta tiga skin markas dan tiga senjata. Periksa hadiah sebelum memakai fragmen.',
            'Mengalahkan bos juga menaikkan Dragon Pass. Hadiahnya mencakup versi pet dari tiga naga yang dilawan: dua naga Eternal dan satu naga Divine. Ikuti pertarungan bos berikutnya untuk menambah level pass.',
            'Frostbound Monsters juga menjatuhkan Snowflakes. Tukarkan kepada Mammoth untuk Dragon Fragments, lalu gunakan fragmen di Forge. Ini jalur tambahan menuju hadiah naga; pastikan jenis fragmennya sesuai dengan targetmu.',
            'Semua pemain dapat mencari rahasia baru di dunia utama. Gambar memperlihatkan petunjuk dari area es, keypad Project K, hingga Ice Cave yang terbuka. Perhatikan benda yang bisa berinteraksi saat menjelajah.',
            'Di dalam Ice Cave, gambar menunjukkan patung es besar dan alas pajangan. Dragon World juga menyimpan Divine fusion baru untuk ditemukan. Jelajahi kedua rahasia ini setelah jalur utama terbuka.',
            'Syarat kecepatan masuk bioma Alien turun dari 250B menjadi 150B. Jika sebelumnya tertahan, periksa kecepatanmu dan kembali ke pintu masuk. Kamu mungkin bisa menjelajah lebih awal.',
        ],
        'faq': 'Bagaimana membuka Dragon World? Hancurkan meteorit malam di Tundra dan isi tiga alas dengan Firestone Gems. Bagaimana memanggil bos? Letakkan enam Frost Hearts dari Frostbound Monsters di Frozen Altar.',
        'ug': 'Saat menunggu meteorit atau menjalankan rutinitas, UGphone dapat menjaga Steal an Egg di cloud selama 24 jam untuk AFK di treadmill atau AFK memancing. Buka game di cloud phone, atur aktivitas, lalu pantau dari jauh. Kembali ke game untuk berburu, menaruh material, dan melawan bos.',
        'conclusion': 'Jelajahi Tundra, bebaskan mammoth, dan kumpulkan Frost Hearts di Dragon World untuk memanggil bos. Fragments, Pass, dan pertukaran Snowflakes mendukung target hadiah berbeda. Unduh UGphone untuk mengatur AFK treadmill atau memancing 24 jam, lalu pantau game saat tantangan aktif.',
        'alts': ['Ilustrasi Tundra dengan mammoth es', 'Pet Index untuk pet Tundra', 'Tiga alas di depan mammoth', 'Frozen Altar dengan enam hati', 'Fragmen setelah Frostbite Wyvern kalah', 'Hadiah Dragon Forge', 'Dragon Pass dan pet naga', 'Snowflakes ditukar dengan fragmen', 'Petunjuk rahasia dan Ice Cave', 'Patung di dalam Ice Cave', 'Pintu bioma Alien dan petunjuk kecepatan'],
    },
    'vi': {
        'language': 'Vietnamese',
        'title': 'Steal an Egg Update 15: Hướng dẫn vùng Tundra',
        'meta': 'Hướng dẫn Steal an Egg Update 15: thú cưng Tundra, giải cứu Frozen Mammoth, mở Dragon World, đánh boss rồng, nhận Dragon Pass, đổi Snowflakes và kiểm tra mốc tốc độ Alien.',
        'heads': ['Tundra và Frozen Mammoth', 'Dragon World và boss rồng', 'Quà Dragon Forge và Dragon Pass', 'Snowflakes và bí mật mới', 'Mốc tốc độ vùng Alien', 'Câu hỏi thường gặp', 'AFK 24 giờ với UGphone', 'Kết luận'],
        'p': [
            'Steal an Egg Update 15 mở Tundra, vùng cuối game giới hạn thời gian. Lộ trình chính là giải cứu Frozen Mammoth, vào Dragon World, đánh boss và dùng vật liệu đổi quà. Bản cập nhật còn thêm bí mật mới và hạ điều kiện tốc độ vào vùng Alien. Hãy làm theo thứ tự mở khóa để không nhầm các nguyên liệu.',
            'Tundra có tám thú cưng mới, gồm một thú cưng cấp Divine. Khám phá vùng giới hạn này và kiểm tra Pet Index để biết mình còn thiếu con nào. Nhiệm vụ giải cứu voi ma mút cũng bắt đầu tại đây.',
            'Frozen Mammoth bị mắc kẹt ở Tundra. Mỗi đêm có cơ hội thiên thạch rơi xuống. Đập vỡ nó để lấy Firestone Gem, rồi đặt ngọc vào bệ còn trống. Lấp đầy ba bệ để giải cứu voi ma mút và mở Dragon World.',
            'Trong Dragon World, săn Frostbound Monsters để có cơ hội nhận Frost Hearts. Phối hợp với người chơi khác đặt sáu trái tim lên Frozen Altar. Việc này triệu hồi một trong ba boss rồng.',
            'Ba boss gồm Arctic Dragon, Frostbite Wyvern và Ancient Aurora Dragon. Mỗi con rơi Dragon Fragments riêng khi bị đánh bại. Mang mảnh đến Dragon Forge để đổi phần thưởng giới hạn; chọn boss theo món quà mình muốn.',
            'Forge có ba loại trứng rồng, mỗi loại chứa năm thú cưng mới, tổng cộng 15 con. Ngoài ra còn ba đột biến giới hạn—Arctic, Black Ice và Aurora—cùng ba skin căn cứ và ba vũ khí. Xem quà trước khi dùng mảnh.',
            'Đánh bại boss cũng tăng tiến độ Dragon Pass. Phần thưởng có phiên bản thú cưng của ba rồng từng chiến đấu: hai cấp Eternal và một cấp Divine. Tiếp tục tham gia các trận boss để lên cấp pass.',
            'Frostbound Monsters còn rơi Snowflakes. Đổi chúng với Mammoth lấy Dragon Fragments, rồi dùng mảnh tại Forge. Đây là con đường khác để nhận quà rồng; kiểm tra đúng loại mảnh trước khi đổi.',
            'Mọi người chơi đều có thể tìm bí mật mới ở thế giới chính. Ảnh cho thấy manh mối từ cảnh băng giá tới bàn phím Project K và Ice Cave được mở. Hãy chú ý các vật có thể tương tác khi khám phá.',
            'Bên trong Ice Cave, ảnh cho thấy những tượng băng lớn và bệ trưng bày. Dragon World cũng có một Divine fusion mới để khám phá. Hãy tìm hai bí mật này sau khi tiến triển ở lộ trình chính.',
            'Yêu cầu tốc độ vào vùng Alien giảm từ 250B xuống 150B. Nếu trước đây chưa vào được, hãy kiểm tra tốc độ rồi trở lại cổng. Giờ bạn có thể khám phá vùng này sớm hơn.',
        ],
        'faq': 'Mở Dragon World thế nào? Đập thiên thạch ban đêm tại Tundra và đặt Firestone Gems lên ba bệ. Triệu hồi boss thế nào? Đặt sáu Frost Hearts từ Frostbound Monsters lên Frozen Altar.',
        'ug': 'Trong lúc chờ thiên thạch hoặc làm việc thường ngày, UGphone có thể giữ Steal an Egg chạy trên cloud 24 giờ để AFK máy chạy bộ hoặc AFK câu cá. Mở game trên cloud phone, thiết lập hoạt động rồi theo dõi từ xa. Quay lại để săn quái, đặt nguyên liệu và đánh boss.',
        'conclusion': 'Khám phá Tundra, giải cứu voi ma mút và gom Frost Hearts tại Dragon World để triệu hồi boss. Fragments, Pass và Snowflakes phục vụ các mục tiêu quà khác nhau. Tải UGphone để thiết lập AFK máy chạy bộ hoặc câu cá 24 giờ, rồi kiểm tra game khi có thử thách cần tham gia.',
        'alts': ['Hình Tundra và voi ma mút băng', 'Pet Index của thú cưng Tundra', 'Ba bệ trước voi ma mút', 'Frozen Altar với sáu trái tim', 'Mảnh rơi từ Frostbite Wyvern', 'Phần thưởng Dragon Forge', 'Dragon Pass và thú cưng rồng', 'Đổi Snowflakes lấy mảnh', 'Manh mối bí mật và Ice Cave', 'Tượng trong Ice Cave', 'Cổng vùng Alien và bảng tốc độ'],
    },
    'th': {
        'language': 'Thai',
        'title': 'Steal an Egg อัปเดต 15: คู่มือ Tundra',
        'meta': 'คู่มือ Steal an Egg อัปเดต 15: สัตว์เลี้ยง Tundra ช่วย Frozen Mammoth เปิด Dragon World สู้บอสมังกร รับ Dragon Pass แลก Snowflakes และตรวจเงื่อนไขความเร็ว Alien',
        'heads': ['Tundra และ Frozen Mammoth', 'Dragon World และบอสมังกร', 'รางวัล Dragon Forge และ Pass', 'Snowflakes และความลับ', 'เงื่อนไขพื้นที่ Alien', 'คำถามที่พบบ่อย', 'AFK 24 ชั่วโมงด้วย UGphone', 'สรุป'],
        'p': [
            'Steal an Egg อัปเดต 15 เปิด Tundra ไบโอมช่วงท้ายแบบจำกัดเวลา เส้นทางหลักคือช่วย Frozen Mammoth เข้า Dragon World และสู้บอสเพื่อเก็บรางวัลจาก Dragon Forge ยังมีความลับใหม่และเกณฑ์ความเร็ว Alien ที่ลดลง ทำตามลำดับปลดล็อกเพื่อแยกการใช้วัตถุดิบแต่ละชนิด',
            'Tundra มีสัตว์เลี้ยงใหม่ 8 ตัว รวมระดับ Divine 1 ตัว สำรวจพื้นที่จำกัดเวลานี้และดู Pet Index ว่ายังขาดตัวใด การช่วยแมมมอธเริ่มที่นี่เช่นกัน',
            'Frozen Mammoth ติดอยู่ใน Tundra ทุกคืนมีโอกาสเกิดอุกกาบาต ทำลายเพื่อรับ Firestone Gem แล้ววางอัญมณีบนแท่นที่ว่าง เติมให้ครบ 3 แท่นเพื่อช่วยแมมมอธและเปิด Dragon World',
            'ใน Dragon World ล่า Frostbound Monsters เพื่อโอกาสได้ Frost Hearts ร่วมมือกับผู้เล่นอื่นวางหัวใจ 6 ชิ้นบน Frozen Altar แล้วจะเรียกบอสมังกรหนึ่งในสามตัว',
            'บอสคือ Arctic Dragon, Frostbite Wyvern และ Ancient Aurora Dragon แต่ละตัวให้ Dragon Fragments ของตนเมื่อถูกกำจัด นำชิ้นส่วนไป Dragon Forge เพื่อแลกรางวัลจำกัดเวลา เลือกบอสตามรางวัลที่ต้องการ',
            'Forge มีไข่มังกร 3 แบบ แบบละสัตว์เลี้ยงใหม่ 5 ตัว รวม 15 ตัว ยังมีการกลายพันธุ์จำกัดเวลา Arctic, Black Ice และ Aurora รวมถึงสกินฐาน 3 แบบและอาวุธ 3 ชนิด ตรวจรางวัลก่อนใช้ชิ้นส่วน',
            'การกำจัดบอสเพิ่มความคืบหน้า Dragon Pass รางวัลรวมมังกรที่เคยสู้ในรูปสัตว์เลี้ยง 3 ตัว เป็นระดับ Eternal 2 ตัวและ Divine 1 ตัว เล่นศึกบอสต่อเพื่อเพิ่มระดับพาส',
            'Frostbound Monsters ยังให้ Snowflakes นำไปแลก Dragon Fragments กับ Mammoth แล้วใช้ชิ้นส่วนที่ Forge เป็นอีกทางสู่รางวัลมังกร ตรวจชนิดชิ้นส่วนก่อนแลก',
            'ผู้เล่นทุกคนค้นหาความลับใหม่ในโลกหลักได้ ภาพแสดงเบาะแสจากพื้นที่น้ำแข็งไปยังแป้น Project K และการเปิด Ice Cave สำรวจวัตถุที่โต้ตอบได้',
            'ภาพภายใน Ice Cave แสดงรูปสลักน้ำแข็งขนาดใหญ่และแท่นจัดแสดง ใน Dragon World ยังมี Divine fusion ใหม่ให้ค้นหา ลองสำรวจหลังปลดล็อกเส้นทางหลัก',
            'เกณฑ์ความเร็วเข้าไบโอม Alien ลดจาก 250B เหลือ 150B หากเคยติดเงื่อนไข ให้ตรวจความเร็วแล้วกลับไปทางเข้า คุณอาจสำรวจได้เร็วขึ้น',
        ],
        'faq': 'เปิด Dragon World อย่างไร? ทำลายอุกกาบาตกลางคืนใน Tundra แล้วเติม Firestone Gems ให้ครบ 3 แท่น เรียกบอสอย่างไร? วาง Frost Hearts 6 ชิ้นจาก Frostbound Monsters บน Frozen Altar',
        'ug': 'ระหว่างรออุกกาบาตหรือทำกิจวัตร UGphone ช่วยให้ Steal an Egg ทำงานบนคลาวด์ 24 ชั่วโมงเพื่อ AFK บนลู่วิ่งหรือ AFK ตกปลา เปิดเกมบนคลาวด์ ตั้งกิจกรรมแล้วตรวจความคืบหน้าจากระยะไกล กลับมาเล่นเพื่อล่ามอนสเตอร์ วางวัตถุดิบ และสู้บอส',
        'conclusion': 'สำรวจ Tundra ช่วยแมมมอธ และเก็บ Frost Hearts ใน Dragon World เพื่อเรียกบอส Fragments, Pass และ Snowflakes ใช้กับเป้าหมายรางวัลต่างกัน ดาวน์โหลด UGphone เพื่อตั้ง AFK ลู่วิ่งหรือตกปลา 24 ชั่วโมง แล้วกลับมาตรวจเกมเมื่อต้องเข้าร่วมการต่อสู้',
        'alts': ['ภาพ Tundra และแมมมอธน้ำแข็ง', 'Pet Index สัตว์เลี้ยง Tundra', 'แท่นสามแห่งหน้าแมมมอธ', 'Frozen Altar กับหัวใจหกชิ้น', 'ชิ้นส่วนจาก Frostbite Wyvern', 'รางวัล Dragon Forge', 'Dragon Pass และสัตว์เลี้ยงมังกร', 'แลก Snowflakes เป็นชิ้นส่วน', 'เบาะแสความลับและ Ice Cave', 'รูปสลักใน Ice Cave', 'ทางเข้า Alien และป้ายความเร็ว'],
    },
    'ja': {
        'language': 'Japanese',
        'title': 'Steal an Egg 更新15 Tundra攻略',
        'meta': 'Steal an Egg更新15のTundra攻略。新ペット、Frozen Mammoth救出、Dragon Worldのボス、Dragon Forge、Dragon Pass、Snowflakes交換、Alienエリアの速度条件を紹介。',
        'heads': ['TundraとFrozen Mammoth', 'Dragon Worldとボス', 'Dragon ForgeとPassの報酬', 'Snowflakesと新しい秘密', 'Alienエリアの条件変更', 'よくある質問', 'UGphoneで24時間放置', 'まとめ'],
        'p': [
            'Steal an Egg更新15で期間限定の終盤バイオームTundraが登場。Frozen Mammothを救出し、Dragon Worldでボスを倒して報酬を集めるのが主な流れだ。新しい秘密とAlienエリアの速度条件変更もある。素材の使い道を確認しながら順に進もう。',
            'Tundraには新ペットが8体おり、そのうち1体はDivine級。期間限定エリアを探索し、Pet Indexで未入手のペットを確認しよう。マンモス救出もここから始まる。',
            'Frozen MammothはTundraに閉じ込められている。毎晩、隕石が落ちる可能性がある。壊してFirestone Gemを入手し、空の台座に置こう。3つの台座を満たすとマンモスを救い、Dragon Worldが開く。',
            'Dragon WorldではFrostbound Monstersを狩るとFrost Heartsを得られる場合がある。他のプレイヤーと協力し、6個をFrozen Altarに置くと3種のドラゴンボスのうち1体を召喚できる。',
            'ボスはArctic Dragon、Frostbite Wyvern、Ancient Aurora Dragon。倒すとそれぞれ固有のDragon Fragmentsを落とす。破片をDragon Forgeに持ち込み、期間限定報酬と交換しよう。',
            'Forgeにはドラゴンの卵が3種あり、それぞれ新ペット5体、合計15体を含む。限定変異はArctic、Black Ice、Auroraの3種。さらに基地スキン3種と武器3種もある。狙う報酬に合わせて破片を集めよう。',
            'ボスを倒すとDragon Passも進む。報酬には戦った3体のドラゴンのペット版があり、Eternal級2体とDivine級1体を含む。パスを進めたい場合はボス戦を続けよう。',
            'Frostbound MonstersはSnowflakesも落とす。マンモスに渡すとDragon Fragmentsに交換でき、Forgeの報酬に使える。交換する破片の種類を確認してから集めよう。',
            'メインワールドには全プレイヤーが探せる新しい秘密がある。画像には氷の景色、Project Kの入力画面、Ice Caveが開くまでの手がかりが映る。操作できる物を探そう。',
            'Ice Caveの内部には大きな氷像と展示台が見える。Dragon Worldにも新しいDivine融合が隠されている。主な解放手順を進めた後に探索しよう。',
            'Alienバイオームに入る速度条件は250Bから150Bへ引き下げられた。以前入れなかったなら、現在の速度を確認して入口を再訪しよう。',
        ],
        'faq': 'Dragon Worldの開き方は？Tundraの夜間隕石からFirestone Gemを得て3つの台座を満たす。ボスの召喚方法は？Frostbound MonstersのFrost Heartsを6個、Frozen Altarに置く。',
        'ug': '隕石を待つ間などは、UGphoneのクラウドでSteal an Eggを24時間、ランニングマシン放置または釣り放置にできる。ゲームと活動を設定して遠隔で進捗を確認し、モンスター狩りやボス戦には戻ろう。',
        'conclusion': 'Tundraでマンモスを救い、Dragon WorldでFrost Heartsを集めてボスを呼ぼう。破片、Pass、Snowflakesは報酬への別々の経路だ。UGphoneをダウンロードして24時間のランニングマシン放置か釣り放置を設定し、戦闘時に確認しよう。',
        'alts': ['Tundra更新と氷のマンモス', 'Tundraのペット図鑑', 'マンモス前の3つの台座', '6個の心臓を示すFrozen Altar', 'Frostbite Wyvern討伐の破片', 'Dragon Forgeの報酬', 'Dragon Passとドラゴンペット', 'Snowflakesと破片の交換', '秘密とIce Caveの手がかり', 'Ice Cave内の氷像', 'Alien入口と速度の表示'],
    },
    'ko': {
        'language': 'Korean',
        'title': 'Steal an Egg 업데이트 15 툰드라 공략',
        'meta': 'Steal an Egg 업데이트 15 툰드라 공략. 새 펫, Frozen Mammoth 구출, Dragon World 보스, Dragon Forge, Dragon Pass, Snowflakes 교환, Alien 구역 속도 조건을 정리했다.',
        'heads': ['툰드라와 Frozen Mammoth', 'Dragon World와 보스', 'Dragon Forge와 Pass 보상', 'Snowflakes와 새 비밀', 'Alien 구역 조건 변경', '자주 묻는 질문', 'UGphone으로 24시간 방치', '결론'],
        'p': [
            'Steal an Egg 업데이트 15에서 기간 한정 최종 지역 툰드라가 열린다. Frozen Mammoth를 구출하고 Dragon World에서 보스를 물리쳐 보상을 모으는 것이 주된 흐름이다. 새 비밀과 Alien 구역 속도 조건 변경도 있다. 재료 용도를 확인하며 순서대로 진행하자.',
            '툰드라에는 새 펫 8종이 있으며 그중 1종은 Divine 등급이다. 기간 한정 지역을 둘러보고 Pet Index에서 아직 얻지 못한 펫을 확인하자. 맘모스 구출도 여기서 시작된다.',
            'Frozen Mammoth는 툰드라에 갇혀 있다. 매일 밤 운석이 떨어질 가능성이 있다. 운석을 깨 Firestone Gem을 얻고 빈 받침대에 놓자. 받침대 3개를 모두 채우면 맘모스를 구출하고 Dragon World를 연다.',
            'Dragon World에서 Frostbound Monsters를 사냥하면 Frost Hearts를 얻을 기회가 있다. 다른 플레이어와 함께 심장 6개를 Frozen Altar에 놓으면 세 종류의 드래곤 보스 중 하나가 소환된다.',
            '보스는 Arctic Dragon, Frostbite Wyvern, Ancient Aurora Dragon이다. 각 보스를 쓰러뜨리면 고유한 Dragon Fragments가 나온다. 조각을 Dragon Forge로 가져가 기간 한정 보상으로 교환하자.',
            'Forge에는 드래곤 알 3종이 있고 각각 새 펫 5종, 총 15종이 들어 있다. 한정 변이는 Arctic, Black Ice, Aurora 3종이며 기지 스킨 3종과 무기 3종도 있다. 목표 보상에 맞는 조각을 모으자.',
            '보스를 쓰러뜨리면 Dragon Pass도 진행된다. 보상에는 싸웠던 드래곤 3마리의 펫 버전이 있으며 Eternal 등급 2마리와 Divine 등급 1마리가 포함된다. 패스 레벨은 보스전에 참여하며 올린다.',
            'Frostbound Monsters는 Snowflakes도 떨어뜨린다. 이를 맘모스에게 주면 Dragon Fragments로 교환할 수 있고, 조각은 Forge에서 사용한다. 교환할 조각 종류를 먼저 확인하자.',
            '모든 플레이어가 메인 월드의 새 비밀을 찾을 수 있다. 그림에는 얼음 지역, Project K 입력 화면, Ice Cave가 열리는 단서가 담겨 있다. 탐험하며 상호작용할 물체를 살펴보자.',
            'Ice Cave 안에는 큰 얼음 조각상과 전시대가 보인다. Dragon World에도 새로운 Divine 융합이 숨겨져 있다. 주요 해금 절차를 마친 뒤 탐색해 보자.',
            'Alien 지역 진입 속도 조건이 250B에서 150B로 낮아졌다. 이전 기준 때문에 막혔다면 현재 속도를 확인하고 입구를 다시 찾아가자.',
        ],
        'faq': 'Dragon World는 어떻게 여나? 툰드라의 밤 운석에서 Firestone Gem을 얻어 받침대 3개를 채운다. 보스는 어떻게 부르나? Frostbound Monsters의 Frost Hearts 6개를 Frozen Altar에 놓는다.',
        'ug': '운석을 기다리거나 일상 플레이를 할 때 UGphone 클라우드에서 Steal an Egg를 24시간 러닝머신 방치 또는 낚시 방치로 돌릴 수 있다. 게임과 활동을 설정하고 원격으로 진행 상황을 확인하자. 사냥과 보스전에는 게임으로 돌아오자.',
        'conclusion': '툰드라에서 맘모스를 구출하고 Dragon World에서 Frost Hearts로 보스를 소환하자. 조각, Pass, Snowflakes는 서로 다른 보상 경로다. UGphone을 다운로드해 24시간 러닝머신 또는 낚시 방치를 설정하고 전투 때 게임을 확인하자.',
        'alts': ['툰드라 업데이트와 얼음 맘모스', '툰드라 펫 도감', '맘모스 앞 받침대 세 개', '심장 여섯 개가 표시된 Frozen Altar', 'Frostbite Wyvern 처치 후 조각', 'Dragon Forge 보상', 'Dragon Pass와 드래곤 펫', 'Snowflakes와 조각 교환', '새 비밀과 Ice Cave 단서', 'Ice Cave 안의 얼음 조각상', 'Alien 입구와 속도 안내'],
    },
}

# Keep each source screenshot attached to one concise, factual paragraph.
ARTICLES['tw']['p'] = [
    'Steal an Egg 更新 15 開放限時苔原，新增救猛獁象、龍世界 Boss、新秘密與外星區門檻調整。',
    '苔原是限時終局區域，有 8 種新寵物，其中 1 種為神聖 Divine 級。可先查看圖鑑，再探索未收集的寵物。',
    '每晚有機會降下隕石。擊碎可得火石寶石 Firestone Gem，放上苔原的空底座；填滿 3 個底座便能救出猛獁象並解鎖龍之世界。',
    '在龍之世界狩獵冰封怪物，有機會取得冰霜之心。與玩家合力將 6 個冰霜之心放上冰封祭壇，召喚三種龍 Boss 之一。',
    '北極龍、寒霜飛龍與遠古極光龍各掉落專屬龍之碎片。擊敗目標 Boss 後，帶碎片到龍之熔爐兌換限時獎勵。',
    '熔爐有 3 種龍蛋，每種含 5 種新寵物，共 15 種；另有冰霜、黑冰、極光 3 種限時變異、3 款基地皮膚與 3 種武器。',
    '擊敗龍 Boss 也能提升龍之通行證。獎勵包含戰鬥過的 3 條龍寵物：2 條永恆 Eternal 級、1 條神聖 Divine 級。',
    '冰封怪物還會掉落雪花。將雪花交給猛獁象兌換龍之碎片，再用碎片前往龍之熔爐換獎勵。',
    '所有玩家都能尋找主世界新秘密。配圖呈現冰晶場景、Project K 輸入畫面與冰洞開啟的線索。',
    '冰洞內可見冰雕與展示台。龍之世界另有全新的神聖融合，完成主要解鎖後可繼續尋找。',
    '外星生物群系的速度門檻由 250B 降至 150B。之前無法進入的玩家，可確認速度後重訪入口。',
]
ARTICLES['tw']['faq'] = '龍之世界怎麼開？用夜間隕石的火石寶石填滿 3 個底座。怎麼召喚龍 Boss？把 6 個冰霜之心放上冰封祭壇。'
ARTICLES['tw']['ug'] = '等待隕石時，可用 UGphone 讓遊戲在雲端 24 小時跑步機掛機或釣魚掛機。設定操作並遠端查看進度；狩獵、放材料及 Boss 戰時切回遊戲。'
ARTICLES['tw']['conclusion'] = '救出猛獁象後進龍之世界，用冰霜之心召喚 Boss；雪花與碎片可換獎勵。下載 UGphone 設定 24 小時跑步機或釣魚掛機。'

ARTICLES['ja']['p'] = [
    'Steal an Egg更新15で期間限定Tundraが登場。マンモス救出、Dragon Worldのボス戦と報酬が中心。新しい秘密とAlien条件の変更もある。',
    'Tundraには新ペット8体が登場し、うち1体はDivine級。Pet Indexで未入手のペットを確認しよう。',
    '夜ごとに隕石が落ちる可能性がある。壊してFirestone Gemを得て、空の台座3つを満たすとFrozen Mammothを救出し、Dragon Worldを開ける。',
    'Dragon WorldのFrostbound MonstersからFrost Heartsを集めよう。仲間と6個をFrozen Altarに置くとドラゴンボスを召喚できる。',
    'ボスはArctic Dragon、Frostbite Wyvern、Ancient Aurora Dragon。倒すと各自のDragon Fragmentsが落ち、Dragon Forgeで報酬に交換できる。',
    'Forgeには各5体、計15体の新ペットが入るドラゴンの卵3種。Arctic、Black Ice、Auroraの変異3種、基地スキン3種、武器3種もある。',
    'ボス討伐でDragon Passが進む。戦ったドラゴン3体をペットとして獲得でき、内訳はEternal級2体、Divine級1体。',
    'Frostbound MonstersのSnowflakesはマンモスに渡してDragon Fragmentsと交換。Forgeの報酬を集める別の経路になる。',
    '全員がメインワールドの新しい秘密を探せる。画像には氷の景色、Project Kの入力画面、Ice Cave開放の手がかりが映る。',
    'Ice Caveには大きな氷像と展示台がある。Dragon Worldにも新しいDivine融合が隠れている。',
    'Alienに入る速度条件が250Bから150Bに低下。以前入れなかった場合は速度を確認し、入口を再訪しよう。',
]
ARTICLES['ja']['faq'] = 'Dragon Worldは隕石のFirestone Gemで台座3つを満たすと開く。ボスはFrost Hearts6個をFrozen Altarに置いて召喚する。'
ARTICLES['ja']['ug'] = 'UGphoneなら隕石を待つ間、クラウドで24時間ランニングマシン放置か釣り放置ができる。活動を設定し、狩りやボス戦ではゲームに戻ろう。'
ARTICLES['ja']['conclusion'] = 'Tundraでマンモスを救い、Dragon Worldのボスから報酬を集めよう。UGphoneをダウンロードして24時間のランニングマシン放置か釣り放置を設定しよう。'

ARTICLES['ko']['p'] = [
    'Steal an Egg 업데이트 15에 기간 한정 툰드라가 열린다. 맘모스를 구하고 Dragon World에서 보스와 보상을 찾자. 새 비밀과 Alien 조건 변경도 있다.',
    '툰드라에는 새 펫 8종이 있고 1종은 Divine 등급이다. Pet Index에서 아직 없는 펫을 확인하자.',
    '매일 밤 운석이 떨어질 수 있다. 깨서 Firestone Gem을 얻고 빈 받침대 3개를 채우면 Frozen Mammoth를 구하고 Dragon World가 열린다.',
    'Dragon World의 Frostbound Monsters에서 Frost Hearts를 모으자. 다른 플레이어와 함께 6개를 Frozen Altar에 놓으면 드래곤 보스가 소환된다.',
    '보스는 Arctic Dragon, Frostbite Wyvern, Ancient Aurora Dragon이다. 각 보스의 Dragon Fragments를 Dragon Forge에서 한정 보상으로 바꿀 수 있다.',
    'Forge에는 각 5종씩 총 15종의 새 펫이 든 드래곤 알 3종이 있다. Arctic, Black Ice, Aurora 변이 3종, 기지 스킨 3종과 무기 3종도 있다.',
    '보스를 쓰러뜨리면 Dragon Pass가 진행된다. 싸웠던 드래곤 펫 3마리 중 2마리는 Eternal, 1마리는 Divine 등급이다.',
    'Frostbound Monsters의 Snowflakes를 맘모스에게 주면 Dragon Fragments로 바꿀 수 있다. 조각은 Forge에서 쓴다.',
    '모든 플레이어가 메인 월드의 새 비밀을 찾을 수 있다. 그림에는 얼음 지역, Project K 입력 화면과 Ice Cave 개방 단서가 보인다.',
    'Ice Cave 안에는 큰 얼음 조각상과 전시대가 있다. Dragon World에도 새로운 Divine 융합이 숨겨져 있다.',
    'Alien 진입 속도 조건이 250B에서 150B로 낮아졌다. 이전에 못 들어갔다면 속도를 확인하고 입구로 돌아가자.',
]
ARTICLES['ko']['faq'] = 'Dragon World는 운석의 Firestone Gem으로 받침대 3개를 채우면 열린다. 보스는 Frost Hearts 6개를 Frozen Altar에 놓아 부른다.'
ARTICLES['ko']['ug'] = 'UGphone 클라우드에서는 운석을 기다리며 24시간 러닝머신 방치 또는 낚시 방치를 할 수 있다. 활동을 설정하고 사냥이나 보스전 때 게임으로 돌아오자.'
ARTICLES['ko']['conclusion'] = '툰드라에서 맘모스를 구하고 Dragon World 보상에 도전하자. UGphone을 다운로드해 24시간 러닝머신 또는 낚시 방치를 설정하고 전투 때 확인하자.'

ARTICLES['th']['p'] = [
    'Steal an Egg อัปเดต 15 เปิด Tundra แบบจำกัดเวลา ช่วย Mammoth แล้วไป Dragon World สู้บอส ยังมีความลับและเกณฑ์ Alien ใหม่',
    'Tundra มีสัตว์เลี้ยงใหม่ 8 ตัว รวม Divine 1 ตัว ดู Pet Index เพื่อตรวจตัวที่ยังขาด',
    'กลางคืนอาจมีอุกกาบาต ทำลายรับ Firestone Gem วางบนแท่นว่างให้ครบ 3 แท่นเพื่อช่วย Frozen Mammoth และเปิด Dragon World',
    'ล่า Frostbound Monsters เพื่อหา Frost Hearts ร่วมกับผู้เล่นอื่นวาง 6 ชิ้นบน Frozen Altar แล้วเรียกบอสมังกร',
    'บอสมี Arctic Dragon, Frostbite Wyvern และ Ancient Aurora Dragon แต่ละตัวให้ Dragon Fragments นำไปแลกที่ Dragon Forge',
    'Forge มีไข่มังกร 3 แบบ แบบละสัตว์เลี้ยงใหม่ 5 ตัว รวม 15 ตัว มี mutation Arctic, Black Ice, Aurora สกินฐาน 3 และอาวุธ 3 ชนิด',
    'กำจัดบอสเพิ่ม Dragon Pass รางวัลมีมังกรเลี้ยง 3 ตัว เป็น Eternal 2 ตัว และ Divine 1 ตัว',
    'Frostbound Monsters ให้ Snowflakes นำไปแลก Dragon Fragments กับ Mammoth แล้วใช้ที่ Forge',
    'ทุกคนค้นความลับในโลกหลักได้ ภาพมีลานน้ำแข็ง แป้น Project K และเบาะแสเปิด Ice Cave',
    'Ice Cave มีรูปสลักและแท่นจัดแสดง ส่วน Dragon World มี Divine fusion ใหม่',
    'ความเร็วเข้า Alien ลดจาก 250B เป็น 150B ตรวจความเร็วแล้วลองเข้าพื้นที่อีกครั้ง',
]
ARTICLES['th']['faq'] = 'เปิด Dragon World โดยเติม Firestone Gem ครบ 3 แท่น เรียกบอสโดยวาง Frost Hearts 6 ชิ้นบน Frozen Altar'
ARTICLES['th']['ug'] = 'UGphone ช่วย AFK บนลู่วิ่งหรือ AFK ตกปลาบนคลาวด์ได้ 24 ชั่วโมง ตั้งกิจกรรมแล้วกลับมาล่าและสู้บอส'
ARTICLES['th']['conclusion'] = 'ช่วย Mammoth แล้วสู้บอสใน Dragon World เพื่อรับรางวัล ดาวน์โหลด UGphone เพื่อตั้ง AFK ลู่วิ่งหรือตกปลา 24 ชั่วโมง'
ARTICLES['th']['p'] = [
    'Steal an Egg อัปเดต 15 เปิด Tundra ชั่วคราว ช่วย Mammoth แล้วสู้บอสใน Dragon World พร้อมค้นความลับและเกณฑ์ Alien ใหม่',
    'Tundra มี pet ใหม่ 8 ตัว รวม Divine 1 ตัว ตรวจ Pet Index เพื่อดูตัวที่ยังขาด',
    'กลางคืนอาจมีอุกกาบาต ทำลายรับ Firestone Gem เติมแท่น 3 จุดเพื่อช่วย Frozen Mammoth และเปิด Dragon World',
    'ล่า Frostbound Monsters หา Frost Hearts ร่วมกันวาง 6 ชิ้นบน Frozen Altar เพื่อเรียกบอส',
    'บอส Arctic Dragon, Frostbite Wyvern และ Ancient Aurora Dragon ให้ Dragon Fragments ไว้แลกที่ Forge',
    'Forge มีไข่มังกร 3 แบบ รวม pet ใหม่ 15 ตัว mutation Arctic, Black Ice, Aurora สกินฐาน 3 และอาวุธ 3 ชนิด',
    'ชนะบอสเพิ่ม Dragon Pass รับมังกร pet 3 ตัว: Eternal 2 ตัว และ Divine 1 ตัว',
    'แลก Snowflakes จาก Frostbound Monsters กับ Mammoth เป็น Dragon Fragments ใช้ที่ Forge',
    'ทุกคนค้นความลับในโลกหลักได้ ภาพแสดง Project K และเบาะแสเปิด Ice Cave',
    'Ice Cave มีรูปสลักน้ำแข็ง ส่วน Dragon World มี Divine fusion ใหม่',
    'เกณฑ์เข้า Alien ลดจาก 250B เป็น 150B ตรวจความเร็วแล้วกลับไปทางเข้า',
]
ARTICLES['th']['faq'] = 'เปิด Dragon World ด้วย Firestone Gem บนแท่น 3 จุด เรียกบอสด้วย Frost Hearts 6 ชิ้นบน Frozen Altar'
ARTICLES['th']['ug'] = 'UGphone ให้เกม AFK บนลู่วิ่งหรือ AFK ตกปลาบนคลาวด์ 24 ชั่วโมง ตั้งค่าแล้วกลับมาสู้บอส'
ARTICLES['th']['conclusion'] = 'ช่วย Mammoth และสู้บอส Dragon World ดาวน์โหลด UGphone เพื่อตั้ง AFK ลู่วิ่งหรือตกปลา 24 ชั่วโมง'
ARTICLES['th']['p'][0] = 'Steal an Egg อัปเดต 15 เปิด Tundra ช่วย Mammoth แล้วสู้บอส Dragon World ยังมีความลับและเกณฑ์ Alien ใหม่'
ARTICLES['th']['ug'] = 'UGphone ให้ AFK ลู่วิ่งหรือ AFK ตกปลาบนคลาวด์ 24 ชั่วโมง กลับมาสู้บอสเมื่อพร้อม'
ARTICLES['th']['conclusion'] = 'ช่วย Mammoth แล้วสู้บอส ดาวน์โหลด UGphone เพื่อตั้ง AFK ลู่วิ่งหรือ ตกปลา 24 ชั่วโมง'
ARTICLES['th']['p'][0] = 'Steal an Egg อัปเดต 15 เปิด Tundra ช่วย Mammoth แล้วสู้บอส Dragon World'
ARTICLES['th']['p'][8] = 'โลกหลักมีความลับ ภาพแสดง Project K และเบาะแสเปิด Ice Cave'
ARTICLES['th']['p'][10] = 'เกณฑ์เข้า Alien ลดจาก 250B เป็น 150B'
ARTICLES['th']['heads'] = ['Tundra และ Mammoth', 'Dragon World', 'Forge และ Pass', 'Snowflakes และความลับ', 'Alien', 'FAQ', 'AFK 24 ชั่วโมง', 'สรุป']
ARTICLES['th']['faq'] = 'เปิด Dragon World: เติม Firestone Gem 3 แท่น เรียกบอส: วาง Frost Hearts 6 ชิ้นบน Frozen Altar'
ARTICLES['th']['ug'] = 'UGphone ตั้ง AFK ลู่วิ่งหรือ AFK ตกปลาบนคลาวด์ 24 ชั่วโมง'
ARTICLES['th']['conclusion'] = 'ช่วย Mammoth แล้วสู้บอส เก็บรางวัล ดาวน์โหลด UGphone ตั้ง AFK ลู่วิ่งหรือตกปลา 24 ชั่วโมง'

# Remove repeated recap sentences from longer word-count languages while
# retaining the action or reward described immediately before each image.
for code in ('en', 'pt', 'es', 'vi'):
    article = ARTICLES[code]
    for index in (0, 1, 4, 5, 6, 7, 8, 9, 10):
        paragraph = article['p'][index]
        sentences = re.split(r'(?<=[.!?])\s+', paragraph)
        if len(sentences) >= 3:
            article['p'][index] = ' '.join(sentences[:-1])


def package(code: str, article: dict) -> str:
    p, h = article['p'], article['heads']
    assert len(p) == len(article['alts']) == 11
    blocks = [
        '# Title', '', article['title'], '',
        '## SEO Metadata',
        f'- Slug: {SLUG}-{code}',
        f'- SEO Title: {article["title"]}',
        '- Primary Keyword: Steal an Egg Update 15 Tundra',
        '- Long-tail Keywords: Frozen Mammoth; Dragon World; Dragon Pass; Snowflake Exchange',
        f'- Meta Description: {article["meta"]}',
        '- Tags: Steal an Egg, Roblox, Tundra, UGphone',
        f'- Output Language: {article["language"]}',
        '- Body Length Target: 500-600', '',
        '## Article Body', '',
        f'# {article["title"]}', '',
        p[0], '', '<!-- SOURCE_IMAGE:1 -->', '',
        f'## {h[0]}', '',
    ]
    for n in (1, 2):
        blocks += [p[n], '', f'<!-- SOURCE_IMAGE:{n+1} -->', '']
    blocks += [f'## {h[1]}', '']
    for n in (3, 4):
        blocks += [p[n], '', f'<!-- SOURCE_IMAGE:{n+1} -->', '']
    blocks += [f'## {h[2]}', '']
    for n in (5, 6):
        blocks += [p[n], '', f'<!-- SOURCE_IMAGE:{n+1} -->', '']
    blocks += [f'## {h[3]}', '']
    for n in (7, 8, 9):
        blocks += [p[n], '', f'<!-- SOURCE_IMAGE:{n+1} -->', '']
    blocks += [f'## {h[4]}', '', p[10], '', '<!-- SOURCE_IMAGE:11 -->', '']
    blocks += [f'## {h[5]}', '', article['faq'], '', f'## {h[6]}', '', article['ug'], '', f'## {h[7]}', '', article['conclusion'], '', '## Image Plan', '']
    for n, alt in enumerate(article['alts'], 1):
        blocks += [f'{n}. Source image {n}', f'   - Alt: {alt}', '   - Purpose: Illustrate the immediately preceding paragraph', f'   - Source Image: {n}', '']
    return '\n'.join(blocks)


def run(*args):
    subprocess.run([str(PY), *map(str, args)], check=True)


def build():
    for code, article in ARTICLES.items():
        folder = OUT / code
        folder.mkdir(parents=True, exist_ok=True)
        pkg = folder / f'{SLUG}-{code}-package.md'
        pkg.write_text(package(code, article), encoding='utf-8')
        check = subprocess.run([str(PY), str(SKILL / 'validate_article_package.py'), '--article-package', str(pkg), '--profile', 'game-guide'], capture_output=True, text=True, encoding='utf-8', errors='replace')
        failures = re.findall(r'^\[FAIL\] (.+)$', check.stdout, flags=re.MULTILINE)
        if failures:
            print(code, 'validation:', ' | '.join(failures).encode('ascii', 'backslashreplace').decode('ascii'))
        required = ('heading_line_integrity', 'source_marker_placement', 'image_plan_count', 'no_duplicate_sentences')
        if any(f.startswith(required) for f in failures):
            raise ValueError(f'{code} structural validation failed')
        docx_path = folder / f'{SLUG}-{code}.docx'
        run(SKILL / 'build_docx.py', '--article-package', pkg, '--source-docx', SOURCE, '--out', docx_path)
        doc = Document(docx_path)
        for section in doc.sections:
            section.top_margin = Inches(.55)
            section.bottom_margin = Inches(.45)
            section.left_margin = Inches(.8)
            section.right_margin = Inches(.8)
        for index, shape in enumerate(doc.inline_shapes):
            shape.width = Inches(3.5 if index == 0 else 3.4)
        for index, para in enumerate(doc.paragraphs):
            if para.style.name == 'Heading 1':
                para.paragraph_format.space_before = Pt(10)
                para.paragraph_format.space_after = Pt(5)
            if para.style.name == 'Heading 2':
                para.paragraph_format.space_before = Pt(9)
                para.paragraph_format.space_after = Pt(4)
            if para.style.name == 'Normal' and para.text.strip():
                para.paragraph_format.space_after = Pt(4)
                para.paragraph_format.line_spacing = 1.18
            if para._p.xpath('.//a:blip') and index:
                doc.paragraphs[index - 1].paragraph_format.keep_with_next = True
                para.paragraph_format.keep_with_next = True
                para.paragraph_format.keep_together = True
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
