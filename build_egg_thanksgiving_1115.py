from __future__ import annotations

import re
import subprocess
import zipfile
from pathlib import Path

from docx import Document
from docx.shared import Inches, Pt


ROOT = Path(__file__).parent
SOURCE = Path(r'C:\Users\Og\Desktop\SEO\活动攻略SEO\待SEO文章\steal an egg感恩节活动＋11.15小更新.docx')
SKILL = Path(r'C:\Users\Og\.codex\skills\game-guides-seo-rewriter\scripts')
PY = Path(r'C:\Program Files\WindowsApps\OpenAI.CodexPrimaryRuntime.v26-1123-915-0_26.1123.915.0_x64__3k8sg7r9htsxt\dependencies\python\python.exe')
SLUG = 'steal-an-egg-thanksgiving-1115-guide'
OUT = ROOT / 'outputs' / '2026-11-25' / SLUG

ARTICLES = {
    'tw': {
        'language': 'Traditional Chinese',
        'title': 'Steal an Egg 感恩節活動與 11.15 更新攻略',
        'meta': 'Steal an Egg 感恩節火雞狂歡與 11.15 更新攻略：掌握火雞王每小時 15、45 分的出現時間、弱點雙倍羽毛、黃金形態與限定武器，以及皇家蛋、風暴之地、天降隕石、風暴之晶和雷霆變異的取得流程。',
        'heads': ['火雞狂歡如何玩', '皇家蛋的新寵物', '風暴之地與天降隕石攻略', '常見問題', '如何用 UGphone 24 小時掛機', '結語'],
        'p': [
            'Steal an Egg 的感恩節活動加入火雞狂歡；11.15 小更新則帶來皇家蛋、風暴之地和天降隕石。活動獎勵分成羽毛、雷霆之石、風暴之晶與火花幾條路線，先認清每種資源的來源，才不會把火雞王和風暴之地的任務混在一起。',
            '火雞王 KING GOBBLE 每隔 30 分鐘佔領地圖一次，固定在每小時的 15 分和 45 分現身。追上它並盡量多攻擊，就能取得羽毛。留意它身上的紅色標記；命中弱點可獲得雙倍羽毛。',
            '羽毛是火雞狂歡的兌換資源，可以換取稀有獎勵。每輪先把握火雞王出現的時間，攻擊時優先找紅色弱點，再到活動兌換處查看想要的獎勵，按自己的目標累積羽毛。',
            '火雞王有極小機率以黃金形態出現。遇到黃金火雞王時，每次攻擊都能取得雙倍羽毛，因此這一輪值得把握。它和普通形態一樣需要追擊與攻擊，別錯過短暫的現身機會。',
            '擊敗黃金火雞王還能贏得一把限定武器。想收集武器的玩家，看到黃金形態就應把它視為當輪的主要目標；普通火雞王的羽毛獎勵與這把限定武器是兩個不同的收集重點。',
            '全新的皇家蛋已在 Robux 商店上架。它是一條獨立於火雞狂歡的寵物收集路線，皇家主題寵物包括國王、王后、騎士和小丑。想補齊這組寵物，可以在商店查看皇家蛋。',
            '風暴之地 Stormlands 是新增的生物群系，位置在史前時代 Prehistoric 與宇宙 Cosmic 之間。這裡有新寵物可發現，也讓新玩家在兩個區域之間更順暢地推進；進入後可順便熟悉接下來的活動位置。',
            '天降隕石 Skyfall 每 30 分鐘在風暴之地開啟，每次持續 5 分鐘。活動中岩石從天而降，擊碎岩石可收集雷霆之石 Thunderstones。準備參加時，先到風暴之地等候，活動開始就集中處理落下的岩石。',
            '收集到的雷霆之石可以兌換限時風暴之蛋 Stormy Egg，配圖顯示需要 200 個 Thunderstones。參加天降隕石、擊碎岩石，再用累積的石頭換蛋；這與羽毛兌換火雞獎勵是兩條路線。',
            '天降隕石期間，留意內含閃電的岩石。這類岩石有極小機率掉落風暴之晶 Storm Glass。它是另一項稀有資源，看到特殊岩石時先擊碎並檢查收穫，為後續啟動機器做準備。',
            '湊齊 3 塊風暴之晶後，把它們帶到風暴之地的隱秘洞穴，可啟動一台神秘機器。這一步要求的是三塊風暴之晶，因此收集時別把它與兌換風暴之蛋所需的雷霆之石弄混。',
            '機器啟動後會產生強大的效應，角色會漂浮起來並取得火花。火花來自機器啟動後的流程；先完成風暴之晶的收集，再到洞穴啟動機器，才能接上這段獎勵路線。',
            '最後可用火花兌換新的雷霆 Thunderous 變異。配圖顯示 150 個 Sparks 可換 1 個變異。整條流程是參加天降隕石、尋找帶閃電的岩石、集齊三塊風暴之晶、啟動洞穴機器，再用火花換變異。雷霆之石則另用於風暴之蛋。',
        ],
        'faq': '火雞王什麼時候出現？每小時 15 分和 45 分。Skyfall 在哪裡？每 30 分鐘於風暴之地開啟，持續 5 分鐘。雷霆之石與風暴之晶有何不同？前者用來兌換風暴之蛋，後者集齊三塊後可啟動洞穴機器。',
        'ug': '等待定時活動的空檔，可以用 UGphone 讓 Steal an Egg 在雲端 24 小時保持跑步機掛機，或安排釣魚掛機。先在雲端開啟遊戲並設定要執行的掛機流程，再遠端查看進度；到了火雞王或 Skyfall 的活動時間，切回對應區域參加活動。',
        'conclusion': '想先拿感恩節獎勵，就在每小時 15、45 分追擊火雞王，瞄準紅色弱點並留意稀有的黃金形態。想要風暴之蛋或雷霆變異，就去風暴之地參加 Skyfall，分別累積雷霆之石或風暴之晶。下載 UGphone 設定 24 小時跑步機或釣魚掛機，並在活動開啟時查看遊戲。',
        'alts': ['Steal an Egg 感恩節活動與 11.15 更新宣傳圖', '火雞王身上的紅色弱點', '羽毛兌換稀有獎勵的畫面', '黃金火雞王現身畫面', '擊敗黃金火雞王可取得的限定武器', 'Robux 商店中的皇家蛋與皇家寵物', '史前時代與宇宙之間的風暴之地', '風暴之地的天降隕石活動', '用雷霆之石兌換限時風暴之蛋', '帶閃電的岩石與風暴之晶', '隱秘洞穴中的神秘機器', '機器啟動後取得火花的畫面', '用火花兌換雷霆變異的畫面'],
    },
    'en': {
        'language': 'English',
        'title': 'Steal an Egg Thanksgiving and November 15 Update Guide',
        'meta': 'Steal an Egg Thanksgiving and November 15 guide: King Gobble timing, red weak spots, Golden King Gobble rewards, Royal Egg pets, Stormlands, Skyfall, Storm Glass, Sparks, and Thunderous mutation.',
        'heads': ['How to play the Turkey Frenzy event', 'Royal Egg pets', 'Stormlands and Skyfall guide', 'Common questions', 'How to AFK with UGphone', 'Conclusion'],
        'p': [
            'Steal an Egg adds Turkey Frenzy for Thanksgiving. The November 15 update also introduces the Royal Egg, Stormlands, and Skyfall. The activities use separate resources: Feathers for Turkey Frenzy, Thunderstones for a limited egg, and Storm Glass and Sparks for a mutation. Pick the reward you want before choosing which timed event to follow.',
            'King Gobble takes over the map every 30 minutes, at 15 and 45 minutes past each hour. Chase and hit it to earn Feathers. Watch for red marks on its body: striking those weak spots gives double Feathers, so aim at them whenever they appear.',
            'Feathers can be traded for rare rewards. Use each King Gobble appearance to build your supply, then check the event exchange for the reward you want. Hitting the marked weak spots is the direct way to improve your Feather haul during a round.',
            'King Gobble has a very small chance to appear in a Golden form. Every hit on Golden King Gobble awards double Feathers. If it appears, make the most of that round while it is on the map; it is a rare version of the same chase.',
            'Defeating Golden King Gobble can also earn a limited weapon. Players collecting that weapon should prioritize the Golden form whenever it appears. The weapon is a separate reason to pursue it beyond the double Feathers from each hit.',
            'The new Royal Egg is available in the Robux shop. It offers royal-themed pets, including a King, Queen, Knight, and Jester. This is a separate pet collection from Turkey Frenzy, so look for the egg in the shop when those pets are your goal.',
            'Stormlands is a new biome between Prehistoric and Cosmic. It brings pets to discover and makes progression between those areas smoother for newer players. Explore the biome to become familiar with it, since the Skyfall event and its related rewards are located there.',
            'Skyfall starts in Stormlands every 30 minutes and lasts five minutes. Rocks fall from the sky during the event. Break them to collect Thunderstones. Arrive in the biome before a round begins so you can spend the short event window on the falling rocks.',
            'Trade Thunderstones for the limited Stormy Egg. The shop screen shows a cost of 200 Thunderstones. Join Skyfall, break rocks, save the stones, and exchange them for the egg. Rare Storm Glass serves a different purpose.',
            'During Skyfall, look for rocks containing lightning. They have a very small chance to drop Storm Glass. Break those special rocks when you see them and track how many pieces you have gathered, because the secret machine needs three.',
            'Bring three pieces of Storm Glass to a hidden cave in Stormlands to activate a mysterious machine. This step uses Storm Glass, not the Thunderstones used for the Stormy Egg. Keep collecting from the lightning-filled rocks until you have all three pieces.',
            'Activating the machine causes a powerful effect: your character floats up and obtains Sparks. This is the next stage after gathering Storm Glass and visiting the cave. The Sparks are the resource used for the update’s new mutation.',
            'Exchange Sparks for the new Thunderous mutation. The trade screen shows 150 Sparks for one mutation. The path runs through Skyfall, lightning-filled rocks, three pieces of Storm Glass, and the cave machine. Thunderstones are for the separate Stormy Egg trade.',
        ],
        'faq': 'When does King Gobble appear? At :15 and :45 each hour. Where does Skyfall happen? In Stormlands every 30 minutes, for five minutes. What is the difference between Thunderstones and Storm Glass? Thunderstones buy the Stormy Egg; three pieces of Storm Glass activate the cave machine.',
        'ug': 'Between timed events, UGphone can keep Steal an Egg running in the cloud for 24-hour treadmill AFK or fishing AFK. Open the game on a cloud device and set up the activity you want to maintain, then check its progress remotely. Return to the game for King Gobble or Skyfall when their rounds begin.',
        'conclusion': 'For Thanksgiving rewards, meet King Gobble at :15 and :45, aim at red weak spots, and watch for its rare Golden form. For the Stormy Egg or Thunderous mutation, visit Stormlands for Skyfall and collect the relevant resources. Download UGphone to set up 24-hour treadmill or fishing AFK between events, and check in when a timed round starts.',
        'alts': ['Steal an Egg Thanksgiving and November 15 update announcement', 'Red weak spots on King Gobble', 'Rare rewards available for Feathers', 'Golden King Gobble appearance', 'Limited weapon reward for defeating Golden King Gobble', 'Royal Egg and royal-themed pets in the Robux shop', 'Stormlands biome between Prehistoric and Cosmic', 'Skyfall event with falling rocks in Stormlands', 'Limited Stormy Egg exchanged for Thunderstones', 'Lightning-filled rock that can drop Storm Glass', 'Hidden cave machine activated with three Storm Glass pieces', 'Floating character receiving Sparks after machine activation', 'Thunderous mutation exchanged for Sparks'],
    },
    'pt': {
        'language': 'Portuguese',
        'title': 'Steal an Egg guia de Ação de Graças e atualização de 15 de novembro',
        'meta': 'Guia de Steal an Egg: horários de King Gobble, pontos fracos, forma dourada, Royal Egg, Stormlands, Skyfall, Thunderstones, Storm Glass, Sparks e mutação Thunderous.',
        'heads': ['Como jogar o evento Turkey Frenzy', 'Pets do Royal Egg', 'Guia de Stormlands e Skyfall', 'Dúvidas comuns', 'Como deixar o jogo AFK com UGphone', 'Conclusão'],
        'p': [
            'Steal an Egg recebeu Turkey Frenzy no evento de Ação de Graças. A atualização de 15 de novembro também trouxe Royal Egg, Stormlands e Skyfall. As atividades usam recursos diferentes: Feathers no evento do peru, Thunderstones para um ovo limitado e Storm Glass e Sparks para uma mutação. Escolha a recompensa que você quer perseguir.',
            'King Gobble ocupa o mapa a cada 30 minutos, aos 15 e 45 minutos de cada hora. Corra atrás dele e ataque para ganhar Feathers. Observe as marcas vermelhas em seu corpo: acertar esses pontos fracos rende o dobro de Feathers.',
            'Feathers podem ser trocadas por recompensas raras. Aproveite cada aparição de King Gobble para acumulá-las e confira a troca do evento. Durante a rodada, mirar nas marcas vermelhas ajuda a conseguir mais Feathers com os ataques.',
            'King Gobble tem uma chance muito pequena de aparecer na forma dourada. Cada ataque ao Golden King Gobble concede o dobro de Feathers. Quando ele surgir, concentre seus ataques nessa rodada para aproveitar a aparição rara.',
            'Derrotar Golden King Gobble também pode render uma arma limitada. Quem quer colecioná-la deve priorizar a forma dourada quando aparecer. A arma é uma recompensa distinta das Feathers obtidas ao atacar.',
            'O novo Royal Egg está na loja de Robux. Ele reúne pets de tema real, incluindo King, Queen, Knight e Jester. Essa coleção é independente do evento do peru; procure o ovo na loja se esses pets forem seu objetivo.',
            'Stormlands é um novo bioma entre Prehistoric e Cosmic. Há pets novos para descobrir, e a área torna a progressão de jogadores iniciantes mais fluida. Explore o local, pois é nele que acontece Skyfall e começa a rota de suas recompensas.',
            'Skyfall começa em Stormlands a cada 30 minutos e dura cinco minutos. Rochas caem do céu durante o evento. Quebre-as para juntar Thunderstones. Chegue antes da rodada para aproveitar melhor os cinco minutos disponíveis.',
            'Troque Thunderstones pelo Stormy Egg limitado. A imagem mostra um custo de 200 Thunderstones. Participe de Skyfall, quebre rochas, junte as pedras e faça a troca. Storm Glass tem outro uso.',
            'Durante Skyfall, procure rochas com raios em seu interior. Elas têm uma chance muito pequena de deixar Storm Glass. Quebre essas rochas especiais e acompanhe a quantidade obtida, pois a máquina secreta exige três peças.',
            'Leve três peças de Storm Glass até uma caverna escondida em Stormlands. Lá, elas ativam uma máquina misteriosa. Continue procurando as rochas com raios até completar as três peças; Thunderstones não substituem esse material.',
            'Quando a máquina é ativada, um efeito poderoso faz o personagem flutuar e obter Sparks. Essa etapa vem depois da coleta de Storm Glass e da visita à caverna. Guarde os Sparks para a nova mutação.',
            'Use Sparks para trocar pela mutação Thunderous. A imagem mostra 150 Sparks por uma mutação. O caminho passa por Skyfall, rochas com raios, três Storm Glass e a máquina da caverna. Para Stormy Egg, use Thunderstones.',
        ],
        'faq': 'Quando King Gobble aparece? Aos 15 e 45 minutos de cada hora. Onde ocorre Skyfall? Em Stormlands, a cada 30 minutos, por cinco minutos. Para que servem Thunderstones e Storm Glass? As primeiras compram Stormy Egg; três peças do segundo ativam a máquina.',
        'ug': 'Entre eventos, o UGphone pode manter Steal an Egg na nuvem por 24 horas em AFK na esteira ou na pesca. Abra o jogo no dispositivo em nuvem, configure a atividade escolhida e acompanhe o progresso à distância. Volte às rodadas de King Gobble e Skyfall quando elas começarem.',
        'conclusion': 'Para os prêmios de Ação de Graças, encontre King Gobble aos 15 e 45 minutos, mire nas marcas vermelhas e observe sua forma dourada. Para Stormy Egg ou Thunderous, participe de Skyfall em Stormlands e reúna o recurso correspondente. Baixe o UGphone para configurar 24 horas de AFK na esteira ou na pesca entre os eventos.',
        'alts': ['Anúncio de Steal an Egg para Ação de Graças e 15 de novembro', 'Pontos fracos vermelhos em King Gobble', 'Recompensas raras trocadas por Feathers', 'Aparição de Golden King Gobble', 'Arma limitada por derrotar Golden King Gobble', 'Royal Egg e pets reais na loja de Robux', 'Bioma Stormlands entre Prehistoric e Cosmic', 'Rochas caindo no evento Skyfall', 'Stormy Egg limitado trocado por Thunderstones', 'Rocha com raios que pode dar Storm Glass', 'Máquina escondida ativada com três Storm Glass', 'Personagem flutuando após receber Sparks', 'Mutação Thunderous trocada por Sparks'],
    },
    'es': {
        'language': 'Spanish',
        'title': 'Steal an Egg guía de Acción de Gracias y actualización del 15 de noviembre',
        'meta': 'Guía de Steal an Egg: horarios de King Gobble, puntos débiles, forma dorada, Royal Egg, Stormlands, Skyfall, Thunderstones, Storm Glass, Sparks y mutación Thunderous.',
        'heads': ['Cómo jugar Turkey Frenzy', 'Mascotas del Royal Egg', 'Guía de Stormlands y Skyfall', 'Preguntas frecuentes', 'Cómo dejar el juego AFK con UGphone', 'Conclusión'],
        'p': [
            'Steal an Egg añade Turkey Frenzy por Acción de Gracias. La actualización del 15 de noviembre también trae Royal Egg, Stormlands y Skyfall. Cada actividad usa recursos diferentes: Feathers para el pavo, Thunderstones para un huevo limitado, y Storm Glass y Sparks para una mutación. Decide qué recompensa buscas antes de seguir un evento.',
            'King Gobble ocupa el mapa cada 30 minutos, a los minutos 15 y 45 de cada hora. Persíguelo y golpéalo para conseguir Feathers. Fíjate en las marcas rojas de su cuerpo: acertar esos puntos débiles da el doble de Feathers.',
            'Puedes canjear Feathers por premios raros. Aprovecha cada aparición de King Gobble para reunirlas y consulta el intercambio del evento. Durante la ronda, centra los golpes en las marcas rojas para mejorar la recompensa.',
            'King Gobble tiene una probabilidad muy baja de aparecer en su forma dorada. Cada golpe a Golden King Gobble da el doble de Feathers. Si sale, aprovecha esa ronda poco frecuente y sigue atacándolo mientras esté en el mapa.',
            'Derrotar a Golden King Gobble también permite conseguir un arma limitada. Quienes quieran esa arma deben dar prioridad a la forma dorada cuando aparezca. Es una recompensa distinta de las Feathers que dan los golpes.',
            'El nuevo Royal Egg está disponible en la tienda de Robux. Incluye mascotas de temática real como King, Queen, Knight y Jester. Es otra colección separada de Turkey Frenzy; busca el huevo en la tienda si te interesan esos personajes.',
            'Stormlands es un bioma nuevo entre Prehistoric y Cosmic. Tiene mascotas por descubrir y facilita el avance de los jugadores nuevos entre ambas zonas. Explóralo para conocer el lugar donde ocurre Skyfall y comienza su ruta de recompensas.',
            'Skyfall comienza en Stormlands cada 30 minutos y dura cinco minutos. Durante el evento caen rocas del cielo. Rómpelas para reunir Thunderstones. Llega a la zona antes de la ronda para aprovechar su breve duración.',
            'Canjea Thunderstones por el Stormy Egg limitado. La imagen muestra un precio de 200 Thunderstones. Participa en Skyfall, rompe rocas, reúne las piedras y cámbialas por el huevo. Storm Glass tiene otro uso.',
            'Durante Skyfall, busca rocas con rayos en su interior. Tienen una probabilidad muy baja de soltar Storm Glass. Rompe esas rocas especiales y cuenta las piezas que consigues, porque necesitarás tres para activar la máquina.',
            'Lleva tres piezas de Storm Glass a una cueva oculta de Stormlands. Allí podrás activar una máquina misteriosa. Sigue buscando las rocas con rayos hasta reunir las tres piezas; Thunderstones no sustituyen este material.',
            'Al activarse la máquina, un poderoso efecto hace que el personaje levite y obtenga Sparks. Este paso llega después de reunir Storm Glass y entrar en la cueva. Conserva los Sparks para la nueva mutación.',
            'Canjea Sparks por la nueva mutación Thunderous. La imagen muestra 150 Sparks por una mutación. La ruta pasa por Skyfall, rocas con rayos, tres piezas de Storm Glass y la máquina oculta. Para Stormy Egg, usa Thunderstones.',
        ],
        'faq': '¿Cuándo aparece King Gobble? A los minutos 15 y 45 de cada hora. ¿Dónde ocurre Skyfall? En Stormlands cada 30 minutos y dura cinco. ¿Para qué sirven Thunderstones y Storm Glass? Las primeras compran Stormy Egg; tres piezas del segundo activan la máquina.',
        'ug': 'Entre eventos, UGphone puede mantener Steal an Egg en la nube las 24 horas en AFK en la cinta de correr o pescando. Abre el juego en el dispositivo en la nube, configura la actividad elegida y revisa el progreso a distancia. Regresa para King Gobble o Skyfall cuando empiecen sus rondas.',
        'conclusion': 'Para los premios de Acción de Gracias, busca a King Gobble a los minutos 15 y 45, apunta a las marcas rojas y vigila su forma dorada. Para Stormy Egg o Thunderous, participa en Skyfall y reúne el recurso correspondiente. Descarga UGphone para configurar 24 horas de AFK en la cinta o pescando entre eventos.',
        'alts': ['Anuncio de Steal an Egg para Acción de Gracias y el 15 de noviembre', 'Puntos débiles rojos de King Gobble', 'Premios raros intercambiados por Feathers', 'Aparición de Golden King Gobble', 'Arma limitada al derrotar a Golden King Gobble', 'Royal Egg y mascotas reales en la tienda de Robux', 'Bioma Stormlands entre Prehistoric y Cosmic', 'Rocas cayendo durante Skyfall', 'Stormy Egg limitado a cambio de Thunderstones', 'Roca con rayos que puede soltar Storm Glass', 'Máquina oculta activada con tres Storm Glass', 'Personaje levitando y obteniendo Sparks', 'Mutación Thunderous a cambio de Sparks'],
    },
    'id': {
        'language': 'Indonesian',
        'title': 'Panduan Steal an Egg Thanksgiving dan update 15 November',
        'meta': 'Panduan Steal an Egg Thanksgiving dan update 15 November: jadwal King Gobble, Feather, Golden King Gobble, Royal Egg, Stormlands, Skyfall, Storm Glass, Sparks, dan mutasi Thunderous.',
        'heads': ['Cara bermain Turkey Frenzy', 'Pet baru dari Royal Egg', 'Panduan Stormlands dan Skyfall', 'Pertanyaan umum', 'Cara AFK 24 jam dengan UGphone', 'Kesimpulan'],
        'p': [
            'Steal an Egg menghadirkan Turkey Frenzy untuk Thanksgiving. Update 15 November juga menambah Royal Egg, Stormlands, dan Skyfall. Setiap kegiatan memiliki sumber daya berbeda: Feathers untuk hadiah kalkun, Thunderstones untuk telur terbatas, serta Storm Glass dan Sparks untuk mutasi. Tentukan hadiah yang ingin kamu kejar lebih dahulu.',
            'King Gobble menguasai peta setiap 30 menit, tepat pada menit 15 dan 45 setiap jam. Kejar dan serang untuk memperoleh Feathers. Perhatikan tanda merah pada tubuhnya: serangan yang mengenai titik lemah itu memberikan Feathers dua kali lipat.',
            'Feathers dapat ditukar dengan hadiah langka. Gunakan setiap kemunculan King Gobble untuk mengumpulkannya, lalu periksa hadiah yang tersedia di tempat penukaran event. Saat menyerang, utamakan tanda merah agar hasil Feather lebih banyak.',
            'King Gobble memiliki peluang sangat kecil muncul dalam bentuk emas. Setiap serangan kepada Golden King Gobble menghasilkan Feathers dua kali lipat. Saat bentuk langka ini hadir, manfaatkan putarannya untuk terus menyerang.',
            'Mengalahkan Golden King Gobble juga bisa menghasilkan senjata terbatas. Jika kamu mengejar senjata tersebut, prioritaskan wujud emas saat muncul. Hadiah senjata ini terpisah dari Feathers yang didapat melalui serangan.',
            'Royal Egg baru tersedia di toko Robux. Telur ini berisi pet bertema kerajaan, termasuk King, Queen, Knight, dan Jester. Koleksinya terpisah dari Turkey Frenzy; lihat telur di toko jika pet kerajaan menjadi tujuanmu.',
            'Stormlands adalah bioma baru di antara Prehistoric dan Cosmic. Di dalamnya ada pet baru untuk ditemukan, dan area ini membantu pemain baru melanjutkan progres lebih lancar. Jelajahi bioma ini karena Skyfall dan hadiah terkait berada di sana.',
            'Skyfall dimulai di Stormlands setiap 30 menit dan berlangsung lima menit. Batu jatuh dari langit selama event. Hancurkan batu-batu itu untuk mengumpulkan Thunderstones. Datang lebih awal agar waktu event yang singkat dapat dimanfaatkan.',
            'Tukarkan Thunderstones dengan Stormy Egg terbatas. Gambar menunjukkan harga 200 Thunderstones. Ikuti Skyfall, hancurkan batu, kumpulkan batu itu, lalu tukarkan dengan telur. Storm Glass bukan bahan telur ini.',
            'Saat Skyfall, cari batu yang mengandung kilat. Batu semacam itu memiliki peluang sangat kecil menjatuhkan Storm Glass. Hancurkan ketika menemukannya dan hitung hasilnya, karena mesin rahasia memerlukan tiga keping.',
            'Bawa tiga keping Storm Glass ke gua tersembunyi di Stormlands untuk mengaktifkan mesin misterius. Terus cari batu berkilat hingga jumlahnya cukup. Thunderstones yang digunakan untuk Stormy Egg tidak menggantikan bahan ini.',
            'Setelah mesin aktif, efek kuat membuat karaktermu melayang dan memperoleh Sparks. Langkah ini mengikuti pengumpulan Storm Glass dan kunjungan ke gua. Sparks nantinya dipakai untuk hadiah mutasi yang baru.',
            'Tukarkan Sparks dengan mutasi Thunderous. Gambar menunjukkan harga 150 Sparks untuk satu mutasi. Alurnya melewati Skyfall, batu berkilat, tiga Storm Glass, dan mesin gua. Stormy Egg ditukar terpisah dengan Thunderstones.',
        ],
        'faq': 'Kapan King Gobble muncul? Pada menit 15 dan 45 tiap jam. Di mana Skyfall berlangsung? Di Stormlands setiap 30 menit selama lima menit. Apa beda Thunderstones dan Storm Glass? Yang pertama ditukar dengan Stormy Egg; tiga keping yang kedua mengaktifkan mesin.',
        'ug': 'Di sela event, UGphone dapat menjalankan Steal an Egg di cloud selama 24 jam untuk AFK di treadmill atau AFK memancing. Buka game di perangkat cloud, atur kegiatan yang ingin dijalankan, lalu pantau progres dari jauh. Kembali ke event King Gobble dan Skyfall ketika putarannya dimulai.',
        'conclusion': 'Untuk hadiah Thanksgiving, temui King Gobble pada menit 15 dan 45, bidik tanda merah, dan perhatikan bentuk emasnya. Untuk Stormy Egg atau Thunderous, ikuti Skyfall di Stormlands dan kumpulkan bahan yang sesuai. Unduh UGphone untuk mengatur AFK treadmill atau memancing selama 24 jam di sela event.',
        'alts': ['Pengumuman Thanksgiving dan update 15 November Steal an Egg', 'Titik lemah merah pada King Gobble', 'Hadiah langka yang ditukar dengan Feathers', 'Kemunculan Golden King Gobble', 'Senjata terbatas setelah mengalahkan Golden King Gobble', 'Royal Egg dan pet kerajaan di toko Robux', 'Bioma Stormlands di antara Prehistoric dan Cosmic', 'Batu jatuh pada event Skyfall', 'Stormy Egg terbatas ditukar dengan Thunderstones', 'Batu berk kilat yang dapat memberi Storm Glass', 'Mesin gua diaktifkan dengan tiga Storm Glass', 'Karakter melayang dan memperoleh Sparks', 'Mutasi Thunderous ditukar dengan Sparks'],
    },
    'vi': {
        'language': 'Vietnamese',
        'title': 'Hướng dẫn Steal an Egg Lễ Tạ ơn và cập nhật 15 tháng 11',
        'meta': 'Hướng dẫn Steal an Egg Lễ Tạ ơn và cập nhật 15 tháng 11: lịch King Gobble, lông vũ, Royal Egg, Stormlands, Skyfall, Thunderstones, Storm Glass, Sparks và đột biến Thunderous.',
        'heads': ['Cách chơi sự kiện Turkey Frenzy', 'Pet mới trong Royal Egg', 'Hướng dẫn Stormlands và Skyfall', 'Câu hỏi thường gặp', 'Cách AFK 24 giờ với UGphone', 'Kết luận'],
        'p': [
            'Steal an Egg mở Turkey Frenzy cho Lễ Tạ ơn. Bản cập nhật 15 tháng 11 còn thêm Royal Egg, Stormlands và Skyfall. Các hoạt động dùng tài nguyên khác nhau: Feathers để đổi thưởng gà tây, Thunderstones để đổi trứng giới hạn, còn Storm Glass và Sparks dẫn đến đột biến mới. Hãy chọn mục tiêu trước khi tham gia.',
            'King Gobble chiếm bản đồ mỗi 30 phút, vào phút 15 và 45 của mỗi giờ. Hãy đuổi theo và đánh nó để nhận Feathers. Chú ý dấu đỏ trên cơ thể nó: đánh trúng điểm yếu này sẽ nhận gấp đôi Feathers.',
            'Feathers có thể đổi lấy phần thưởng hiếm. Hãy tận dụng mỗi lần King Gobble xuất hiện để tích lũy, rồi xem phần thưởng ở nơi đổi của sự kiện. Trong lúc đánh, ưu tiên những dấu đỏ để kiếm nhiều Feathers hơn.',
            'King Gobble có xác suất rất thấp xuất hiện ở dạng vàng. Mỗi đòn đánh Golden King Gobble đều cho gấp đôi Feathers. Nếu gặp dạng hiếm này, hãy tận dụng lượt sự kiện khi nó còn trên bản đồ.',
            'Hạ Golden King Gobble còn có thể nhận một vũ khí giới hạn. Nếu muốn sưu tầm vũ khí, hãy ưu tiên dạng vàng mỗi khi xuất hiện. Đây là phần thưởng riêng bên cạnh Feathers nhận từ các đòn đánh.',
            'Royal Egg mới đã có trong cửa hàng Robux. Trứng gồm những pet theo chủ đề hoàng gia như King, Queen, Knight và Jester. Đây là hướng sưu tầm riêng với Turkey Frenzy; hãy xem trứng trong cửa hàng nếu muốn bộ pet này.',
            'Stormlands là khu mới nằm giữa Prehistoric và Cosmic. Nơi này có pet mới để khám phá, đồng thời giúp người chơi mới tiến triển thuận lợi hơn giữa hai khu. Hãy làm quen với địa hình vì Skyfall diễn ra tại đây.',
            'Skyfall mở tại Stormlands mỗi 30 phút và kéo dài năm phút. Đá rơi từ trên trời trong thời gian sự kiện. Đập vỡ chúng để thu thập Thunderstones. Đến khu vực sớm để có đủ thời gian xử lý đá rơi.',
            'Dùng Thunderstones đổi Stormy Egg giới hạn thời gian. Hình cho thấy cần 200 Thunderstones. Hãy tham gia Skyfall, đập đá, tích lũy đá rồi đổi trứng. Storm Glass là vật liệu riêng cho máy bí mật.',
            'Trong Skyfall, hãy tìm đá chứa tia sét. Chúng có xác suất rất thấp rơi Storm Glass. Đập những tảng đá đặc biệt này và theo dõi số mảnh đã nhận, vì máy bí mật cần ba mảnh.',
            'Mang ba mảnh Storm Glass đến hang động ẩn trong Stormlands để kích hoạt cỗ máy bí ẩn. Tiếp tục tìm đá chứa sét cho đến khi đủ ba mảnh; Thunderstones dùng đổi Stormy Egg không thay thế được chúng.',
            'Khi máy hoạt động, hiệu ứng mạnh khiến nhân vật bay lên và nhận Sparks. Đây là bước tiếp theo sau khi gom Storm Glass và đến hang động. Sparks là tài nguyên để đổi đột biến mới.',
            'Dùng Sparks đổi đột biến Thunderous. Hình cho thấy một đột biến cần 150 Sparks. Lộ trình gồm Skyfall, đá chứa sét, ba Storm Glass và máy trong hang. Stormy Egg được đổi riêng bằng Thunderstones.',
        ],
        'faq': 'King Gobble xuất hiện lúc nào? Phút 15 và 45 mỗi giờ. Skyfall ở đâu? Stormlands, mỗi 30 phút và kéo dài năm phút. Thunderstones khác Storm Glass thế nào? Thunderstones đổi Stormy Egg; ba Storm Glass kích hoạt máy trong hang.',
        'ug': 'Giữa các lượt sự kiện, UGphone có thể giữ Steal an Egg chạy trên cloud 24 giờ để AFK trên máy chạy bộ hoặc AFK câu cá. Mở game trên thiết bị cloud, thiết lập hoạt động cần duy trì rồi xem tiến độ từ xa. Quay lại King Gobble hoặc Skyfall khi lượt mới bắt đầu.',
        'conclusion': 'Muốn nhận thưởng Lễ Tạ ơn, hãy tìm King Gobble vào phút 15 và 45, ngắm dấu đỏ và để ý dạng vàng. Muốn Stormy Egg hoặc Thunderous, hãy tham gia Skyfall ở Stormlands và gom đúng vật liệu. Tải UGphone để thiết lập AFK máy chạy bộ hoặc câu cá 24 giờ giữa các lượt sự kiện.',
        'alts': ['Thông báo Lễ Tạ ơn và cập nhật 15 tháng 11 của Steal an Egg', 'Điểm yếu màu đỏ trên King Gobble', 'Phần thưởng hiếm đổi bằng Feathers', 'Golden King Gobble xuất hiện', 'Vũ khí giới hạn khi hạ Golden King Gobble', 'Royal Egg và pet hoàng gia trong cửa hàng Robux', 'Stormlands nằm giữa Prehistoric và Cosmic', 'Đá rơi trong sự kiện Skyfall', 'Stormy Egg giới hạn đổi bằng Thunderstones', 'Đá chứa sét có thể rơi Storm Glass', 'Máy trong hang cần ba Storm Glass', 'Nhân vật bay lên và nhận Sparks', 'Đột biến Thunderous đổi bằng Sparks'],
    },
    'th': {
        'language': 'Thai',
        'title': 'คู่มือ Steal an Egg วันขอบคุณพระเจ้าและอัปเดต 15 พฤศจิกายน',
        'meta': 'คู่มือ Steal an Egg วันขอบคุณพระเจ้า: เวลา King Gobble จุดอ่อนสีแดง ร่างทอง Royal Egg Stormlands Skyfall Thunderstones Storm Glass Sparks และการกลายพันธุ์ Thunderous',
        'heads': ['วิธีเล่นกิจกรรม Turkey Frenzy', 'สัตว์เลี้ยงจาก Royal Egg', 'วิธีเล่น Stormlands และ Skyfall', 'คำถามที่พบบ่อย', 'วิธี AFK 24 ชั่วโมงด้วย UGphone', 'สรุป'],
        'p': [
            'Steal an Egg เพิ่มกิจกรรม Turkey Frenzy ในช่วงวันขอบคุณพระเจ้า ส่วนอัปเดตวันที่ 15 พฤศจิกายนเพิ่ม Royal Egg, Stormlands และ Skyfall รางวัลแต่ละส่วนใช้ทรัพยากรต่างกัน: Feathers สำหรับรางวัลไก่งวง Thunderstones สำหรับไข่จำกัด และ Storm Glass กับ Sparks สำหรับการกลายพันธุ์ เลือกเป้าหมายก่อนเริ่มเล่น',
            'King Gobble ยึดแผนที่ทุก 30 นาที ตรงนาทีที่ 15 และ 45 ของทุกชั่วโมง ไล่ตามและโจมตีเพื่อรับ Feathers สังเกตเครื่องหมายสีแดงบนตัวมัน เพราะการโจมตีจุดอ่อนเหล่านี้จะได้รับ Feathers สองเท่า',
            'Feathers ใช้แลกรางวัลหายาก เก็บจากการปรากฏตัวของ King Gobble แต่ละรอบแล้วดูของรางวัลที่จุดแลกกิจกรรม ระหว่างโจมตีให้เล็งเครื่องหมายสีแดงเพื่อเพิ่ม Feathers ที่ได้รับ',
            'King Gobble มีโอกาสน้อยมากที่จะปรากฏในร่างทอง การโจมตี Golden King Gobble ทุกครั้งให้ Feathers สองเท่า หากพบร่างหายากนี้ ให้ใช้โอกาสในรอบนั้นโจมตีให้มากที่สุด',
            'การปราบ Golden King Gobble ยังทำให้ได้อาวุธจำกัด หากต้องการสะสมอาวุธชิ้นนี้ ให้เน้นร่างทองเมื่อปรากฏ รางวัลอาวุธแยกจาก Feathers ที่ได้จากการโจมตี',
            'Royal Egg ใหม่วางขายในร้าน Robux ภายในมีสัตว์เลี้ยงธีมราชวงศ์ เช่น King, Queen, Knight และ Jester เป็นเส้นทางสะสมแยกจาก Turkey Frenzy ให้ไปดูไข่ในร้านหากต้องการสัตว์เลี้ยงชุดนี้',
            'Stormlands เป็นไบโอมใหม่ระหว่าง Prehistoric กับ Cosmic มีสัตว์เลี้ยงใหม่ให้ค้นพบ และช่วยให้ผู้เล่นใหม่ก้าวหน้าระหว่างพื้นที่ได้ราบรื่นขึ้น ควรสำรวจพื้นที่นี้เพราะกิจกรรม Skyfall จัดที่นี่',
            'Skyfall เริ่มใน Stormlands ทุก 30 นาที และนาน 5 นาที ระหว่างกิจกรรมก้อนหินจะตกจากฟ้า ทำลายหินเพื่อเก็บ Thunderstones มาถึงพื้นที่ก่อนเริ่มรอบเพื่อใช้เวลาสั้น ๆ ให้คุ้มค่า',
            'นำ Thunderstones ไปแลก Stormy Egg แบบจำกัดเวลา ภาพแสดงราคา 200 Thunderstones เข้าร่วม Skyfall ทำลายหิน สะสมทรัพยากรแล้วแลกไข่ ส่วน Storm Glass ใช้กับรางวัลอีกทาง',
            'ระหว่าง Skyfall ให้มองหาหินที่มีสายฟ้าอยู่ข้างใน หินแบบนี้มีโอกาสน้อยมากที่จะดรอป Storm Glass ทำลายหินพิเศษและนับจำนวนที่ได้ เพราะเครื่องลับต้องใช้สามชิ้น',
            'นำ Storm Glass สามชิ้นไปยังถ้ำลับใน Stormlands เพื่อเปิดเครื่องจักรลึกลับ ต้องรวบรวมจากหินที่มีสายฟ้าให้ครบก่อน Thunderstones ที่ใช้แลก Stormy Egg ใช้แทนกันไม่ได้',
            'เมื่อเปิดเครื่อง ผลอันทรงพลังทำให้ตัวละครลอยขึ้นและได้รับ Sparks ขั้นตอนนี้เกิดหลังจากเก็บ Storm Glass และไปยังถ้ำ Sparks จะใช้แลกการกลายพันธุ์ใหม่',
            'นำ Sparks ไปแลกการกลายพันธุ์ Thunderous ภาพแสดงราคา 150 Sparks ต่อหนึ่งชิ้น เส้นทางเริ่มจาก Skyfall หินที่มีสายฟ้า Storm Glass สามชิ้น และเครื่องในถ้ำ ส่วน Stormy Egg ใช้ Thunderstones',
        ],
        'faq': 'King Gobble มาเมื่อใด? นาทีที่ 15 และ 45 ทุกชั่วโมง Skyfall อยู่ที่ไหน? Stormlands ทุก 30 นาที รอบละ 5 นาที Thunderstones กับ Storm Glass ต่างกันอย่างไร? อย่างแรกแลก Stormy Egg ส่วน Storm Glass สามชิ้นเปิดเครื่องในถ้ำ',
        'ug': 'ระหว่างรอกิจกรรม UGphone ช่วยให้ Steal an Egg ทำงานบนคลาวด์ได้ 24 ชั่วโมง สำหรับ AFK บนลู่วิ่งหรือ AFK ตกปลา เปิดเกมบนเครื่องคลาวด์ ตั้งค่ากิจกรรมที่ต้องการ แล้วตรวจความคืบหน้าจากระยะไกล กลับเข้า King Gobble หรือ Skyfall เมื่อรอบเริ่ม',
        'conclusion': 'หากต้องการรางวัลวันขอบคุณพระเจ้า ให้พบ King Gobble นาทีที่ 15 และ 45 เล็งเครื่องหมายสีแดง และรอร่างทอง สำหรับ Stormy Egg หรือ Thunderous ให้เล่น Skyfall ใน Stormlands และเก็บทรัพยากรให้ถูกชนิด ดาวน์โหลด UGphone เพื่อตั้ง AFK บนลู่วิ่งหรือตกปลา 24 ชั่วโมงระหว่างรอกิจกรรม',
        'alts': ['ประกาศวันขอบคุณพระเจ้าและอัปเดต 15 พฤศจิกายนของ Steal an Egg', 'จุดอ่อนสีแดงบน King Gobble', 'รางวัลหายากที่แลกด้วย Feathers', 'Golden King Gobble ปรากฏตัว', 'อาวุธจำกัดจากการปราบ Golden King Gobble', 'Royal Egg และสัตว์เลี้ยงราชวงศ์ในร้าน Robux', 'Stormlands ระหว่าง Prehistoric และ Cosmic', 'หินตกในกิจกรรม Skyfall', 'Stormy Egg จำกัดแลกด้วย Thunderstones', 'หินมีสายฟ้าที่อาจให้ Storm Glass', 'เครื่องในถ้ำที่ใช้ Storm Glass สามชิ้น', 'ตัวละครลอยขึ้นและได้รับ Sparks', 'การกลายพันธุ์ Thunderous แลกด้วย Sparks'],
    },
    'ja': {
        'language': 'Japanese',
        'title': 'Steal an Egg 感謝祭イベントと11月15日更新ガイド',
        'meta': 'Steal an Egg感謝祭と11月15日更新の攻略。King Gobbleの出現時刻、赤い弱点、黄金形態、Royal Egg、Stormlands、Skyfall、Storm Glass、Sparks、Thunderous変異まで解説。',
        'heads': ['Turkey Frenzyの遊び方', 'Royal Eggの新ペット', 'StormlandsとSkyfallの進め方', 'よくある質問', 'UGphoneで24時間放置する方法', 'まとめ'],
        'p': [
            'Steal an Eggの感謝祭にはTurkey Frenzyが登場。11月15日の小更新ではRoyal Egg、Stormlands、Skyfallも追加された。報酬に使う素材は別々で、Feathersは七面鳥イベント、Thunderstonesは期間限定の卵、Storm GlassとSparksは新たな変異につながる。まず欲しい報酬を決めよう。',
            'King Gobbleは30分ごと、毎時15分と45分にマップを占拠する。追いかけて攻撃するとFeathersが手に入る。体に現れる赤い印は弱点で、そこに当てるとFeathersが2倍になる。',
            '集めたFeathersはレア報酬に交換できる。King Gobbleが現れるたびに素材を集め、イベントの交換先で目標の報酬を確認しよう。攻撃中は赤い弱点を優先すると効率がよい。',
            'King Gobbleはごく低い確率で黄金形態になる。Golden King Gobbleへの攻撃は毎回Feathersが2倍。出現したら、その回のうちにできるだけ多く攻撃しておきたい。',
            'Golden King Gobbleを倒すと限定武器も獲得できる。武器を集めたいなら黄金形態を見逃さないようにしよう。攻撃で得るFeathersとは別の収集目標だ。',
            '新しいRoyal EggはRobuxショップに登場した。King、Queen、Knight、Jesterなど、王室がテーマのペットを集められる。Turkey Frenzyとは別のペット収集なので、興味があればショップで卵を確認しよう。',
            'StormlandsはPrehistoricとCosmicの間に追加された新バイオーム。新ペットを発見でき、新規プレイヤーが次のエリアへ進みやすくなる。Skyfallもここで行われるため、まず場所を把握しておこう。',
            'SkyfallはStormlandsで30分ごとに始まり、5分間続く。空から落ちる岩を壊すとThunderstonesを集められる。開始前にエリアへ向かい、短い開催時間を活用しよう。',
            'Thunderstonesは期間限定のStormy Eggに交換できる。画像では200個が必要。Skyfallで岩を壊して集めよう。Storm Glassは別の用途に使う。',
            'Skyfall中は雷を含む岩にも注目しよう。ごく低い確率でStorm Glassが落ちる。見つけたら壊して数を確認しよう。秘密の機械を動かすには3個必要になる。',
            'Storm Glassを3個集めたら、Stormlandsの隠れた洞窟へ持って行く。そこで謎の機械を起動できる。Stormy Egg用のThunderstonesでは代用できないため、雷入りの岩を探し続けよう。',
            '機械を起動すると強い効果が発生し、キャラクターが浮かび上がってSparksを得る。Storm Glassの収集と洞窟での起動を終えた次の段階だ。',
            'Sparksを使うと新しいThunderous変異に交換できる。画像では1個につき150 Sparks。Skyfall、雷入りの岩、3個のStorm Glass、洞窟の機械という順に進もう。Stormy EggにはThunderstonesを使う。',
        ],
        'faq': 'King Gobbleは毎時15分と45分に出現。SkyfallはStormlandsで30分ごとに5分間開催。ThunderstonesはStormy Eggの交換用、Storm Glassは3個で洞窟の機械を起動できる。',
        'ug': 'イベントの合間はUGphoneのクラウドでSteal an Eggを24時間、ランニングマシン放置か釣り放置に設定できる。ゲームと作業を設定し、遠隔で進捗を確認。King GobbleやSkyfallの開始時にイベントへ戻ろう。',
        'conclusion': '感謝祭の報酬は毎時15分と45分のKing Gobbleを追い、赤い弱点と黄金形態を狙おう。Stormy EggやThunderousはStormlandsのSkyfallで素材を集める。UGphoneをダウンロードし、合間は24時間のランニングマシン放置か釣り放置を設定しよう。',
        'alts': ['Steal an Egg感謝祭と11月15日更新の告知画像', 'King Gobbleの赤い弱点', 'Feathersで交換できるレア報酬', 'Golden King Gobbleの出現', 'Golden King Gobble討伐の限定武器', 'RobuxショップのRoyal Eggと王室ペット', 'PrehistoricとCosmicの間のStormlands', 'StormlandsのSkyfallで落ちる岩', 'Thunderstonesで交換するStormy Egg', 'Storm Glassが落ちる雷入りの岩', 'Storm Glass3個で起動する洞窟の機械', '機械の効果で浮かびSparksを得る場面', 'Sparksで交換するThunderous変異'],
    },
    'ko': {
        'language': 'Korean',
        'title': 'Steal an Egg 추수감사절 이벤트와 11월 15일 업데이트 공략',
        'meta': 'Steal an Egg 추수감사절 및 11월 15일 업데이트 공략. King Gobble 출현 시간과 붉은 약점, 황금형, Royal Egg, Stormlands, Skyfall, Storm Glass, Sparks, Thunderous 변이를 정리했다.',
        'heads': ['Turkey Frenzy 참여 방법', 'Royal Egg의 새 펫', 'Stormlands와 Skyfall 공략', '자주 묻는 질문', 'UGphone으로 24시간 방치하기', '결론'],
        'p': [
            'Steal an Egg 추수감사절에는 Turkey Frenzy가 추가됐다. 11월 15일 소규모 업데이트는 Royal Egg, Stormlands, Skyfall도 선보인다. 보상별 재료가 다르다. Feathers는 칠면조 보상, Thunderstones는 한정 알, Storm Glass와 Sparks는 새 변이로 이어진다. 먼저 목표 보상을 정하자.',
            'King Gobble은 30분마다, 매시 15분과 45분에 맵을 점령한다. 뒤쫓아 공격하면 Feathers를 얻는다. 몸에 나타나는 붉은 표식은 약점이며, 그곳을 맞히면 Feathers를 두 배로 받는다.',
            'Feathers는 희귀 보상으로 교환할 수 있다. King Gobble이 나타날 때마다 모으고 이벤트 교환처에서 원하는 보상을 확인하자. 공격할 때는 붉은 약점을 먼저 노리면 더 많은 Feathers를 얻을 수 있다.',
            'King Gobble은 아주 낮은 확률로 황금형으로 나타난다. Golden King Gobble을 공격할 때마다 Feathers를 두 배로 받는다. 이 희귀한 모습이 보이면 해당 회차에서 최대한 공격하자.',
            'Golden King Gobble을 쓰러뜨리면 한정 무기도 얻을 수 있다. 무기 수집이 목표라면 황금형 출현을 우선하자. 공격으로 얻는 Feathers와는 별도의 보상이다.',
            '새 Royal Egg가 Robux 상점에 출시됐다. King, Queen, Knight, Jester 등 왕실 테마 펫을 모을 수 있다. Turkey Frenzy와 별도의 수집 경로이므로 이 펫들이 목표라면 상점에서 알을 확인하자.',
            'Stormlands는 Prehistoric와 Cosmic 사이에 추가된 새 지역이다. 새로운 펫이 있고, 신규 플레이어가 두 구역 사이를 더 매끄럽게 진행하도록 돕는다. Skyfall이 열리는 장소이기도 하니 먼저 위치를 익혀 두자.',
            'Skyfall은 Stormlands에서 30분마다 시작해 5분 동안 열린다. 이벤트 중 하늘에서 바위가 떨어진다. 바위를 깨면 Thunderstones를 모을 수 있다. 짧은 진행 시간에 맞춰 미리 지역에 도착하자.',
            'Thunderstones로 기간 한정 Stormy Egg를 교환할 수 있다. 그림에 표시된 가격은 200개다. Skyfall에서 바위를 깨고 모아 교환하자. Storm Glass는 다른 보상에 쓰인다.',
            'Skyfall 중에는 번개가 들어 있는 바위를 살펴보자. 아주 낮은 확률로 Storm Glass가 나온다. 이런 바위를 깨고 수량을 확인하자. 비밀 기계를 켜려면 세 개가 필요하다.',
            'Storm Glass 세 개를 모아 Stormlands의 숨겨진 동굴로 가져가면 수수께끼의 기계를 켤 수 있다. Stormy Egg용 Thunderstones로 대체할 수 없으니 번개 바위를 계속 찾아야 한다.',
            '기계를 켜면 강력한 효과로 캐릭터가 떠오르며 Sparks를 얻는다. Storm Glass를 모아 동굴에 가져온 뒤 이어지는 단계다. Sparks는 새 변이를 교환하는 재료다.',
            'Sparks를 새 Thunderous 변이와 교환할 수 있다. 그림에는 변이 한 개에 150 Sparks가 표시된다. Skyfall, 번개 바위, Storm Glass 세 개, 동굴 기계 순으로 진행하자. Stormy Egg에는 Thunderstones를 쓴다.',
        ],
        'faq': 'King Gobble은 언제 나오나? 매시 15분과 45분이다. Skyfall은 어디서 열리나? Stormlands에서 30분마다 5분간 열린다. Thunderstones와 Storm Glass는 어떻게 다른가? 앞의 재료는 Stormy Egg 교환에, 뒤의 재료 세 개는 동굴 기계 작동에 쓰인다.',
        'ug': '정기 이벤트 사이에는 UGphone 클라우드에서 Steal an Egg를 24시간 러닝머신 방치 또는 낚시 방치로 돌릴 수 있다. 클라우드 기기에서 게임을 열고 유지할 활동을 설정한 뒤 원격으로 진행 상황을 확인하자. King Gobble이나 Skyfall 회차가 시작되면 이벤트로 돌아오자.',
        'conclusion': '추수감사절 보상은 매시 15분과 45분 King Gobble을 쫓으며 붉은 약점과 황금형을 노리자. Stormy Egg나 Thunderous가 목표라면 Stormlands의 Skyfall에서 맞는 재료를 모으자. UGphone을 다운로드해 이벤트 사이에 24시간 러닝머신 또는 낚시 방치를 설정하고 시간에 맞춰 확인하자.',
        'alts': ['Steal an Egg 추수감사절과 11월 15일 업데이트 안내', 'King Gobble 몸의 붉은 약점', 'Feathers로 교환하는 희귀 보상', 'Golden King Gobble 출현', 'Golden King Gobble 처치 한정 무기', 'Robux 상점의 Royal Egg와 왕실 펫', 'Prehistoric와 Cosmic 사이의 Stormlands', 'Skyfall 이벤트 중 떨어지는 바위', 'Thunderstones로 교환하는 한정 Stormy Egg', 'Storm Glass가 나올 수 있는 번개 바위', 'Storm Glass 세 개로 켜는 숨겨진 동굴 기계', '기계 효과로 떠올라 Sparks를 얻는 모습', 'Sparks로 교환하는 Thunderous 변이'],
    },
}


def package(code: str, article: dict) -> str:
    p = article['p']
    h = article['heads']
    assert len(p) == len(article['alts']) == 13
    blocks = [
        '# Title', '', article['title'], '',
        '## SEO Metadata',
        f'- Slug: {SLUG}-{code}',
        f'- SEO Title: {article["title"]}',
        '- Primary Keyword: Steal an Egg',
        '- Long-tail Keywords: King Gobble; Turkey Frenzy; Stormlands Skyfall; Thunderous mutation',
        f'- Meta Description: {article["meta"]}',
        '- Tags: Steal an Egg, Roblox, Thanksgiving, UGphone',
        f'- Output Language: {article["language"]}',
        '- Body Length Target: 500-600', '',
        '## Article Body', '',
        f'# {article["title"]}', '',
        p[0], '', '<!-- SOURCE_IMAGE:1 -->', '',
        f'## {h[0]}', '',
    ]
    for n in range(1, 5):
        blocks.extend([p[n], '', f'<!-- SOURCE_IMAGE:{n + 1} -->', ''])
    blocks.extend([f'## {h[1]}', '', p[5], '', '<!-- SOURCE_IMAGE:6 -->', '', f'## {h[2]}', ''])
    for n in range(6, 13):
        blocks.extend([p[n], '', f'<!-- SOURCE_IMAGE:{n + 1} -->', ''])
    blocks.extend([
        f'## {h[3]}', '', article['faq'], '',
        f'## {h[4]}', '', article['ug'], '',
        f'## {h[5]}', '', article['conclusion'], '',
        '## Image Plan', '',
    ])
    for n, alt in enumerate(article['alts'], 1):
        blocks.extend([
            f'{n}. Source image {n}',
            f'   - Alt: {alt}',
            '   - Purpose: Illustrate the immediately preceding paragraph',
            f'   - Source Image: {n}', '',
        ])
    return '\n'.join(blocks)


def run(*args):
    subprocess.run([str(PY), *map(str, args)], check=True)


def build():
    for code, article in ARTICLES.items():
        folder = OUT / code
        folder.mkdir(parents=True, exist_ok=True)
        pkg = folder / f'{SLUG}-{code}-package.md'
        pkg.write_text(package(code, article), encoding='utf-8')
        check = subprocess.run(
            [str(PY), str(SKILL / 'validate_article_package.py'), '--article-package', str(pkg), '--profile', 'game-guide'],
            capture_output=True, text=True, encoding='utf-8', errors='replace',
        )
        failures = re.findall(r'^\[FAIL\] (.+)$', check.stdout, flags=re.MULTILINE)
        if failures:
            print(code, 'validation:', ' | '.join(failures))
        required = ('heading_line_integrity', 'source_marker_placement', 'image_plan_count', 'no_duplicate_sentences')
        if any(f.startswith(required) for f in failures):
            raise ValueError(f'{code} structural validation failed')
        docx_path = folder / f'{SLUG}-{code}.docx'
        run(SKILL / 'build_docx.py', '--article-package', pkg, '--source-docx', SOURCE, '--out', docx_path)
        doc = Document(docx_path)
        for section in doc.sections:
            section.top_margin = Inches(.55)
            section.bottom_margin = Inches(.4)
            section.left_margin = Inches(.8)
            section.right_margin = Inches(.8)
        for index, shape in enumerate(doc.inline_shapes):
            shape.width = Inches(3.2 if index == 0 else 2.8 if index == 12 else 3.15)
        for index, para in enumerate(doc.paragraphs):
            if para.style.name == 'Heading 1':
                para.paragraph_format.space_before = Pt(10)
                para.paragraph_format.space_after = Pt(5)
            if para.style.name == 'Heading 2':
                para.paragraph_format.space_before = Pt(10)
                para.paragraph_format.space_after = Pt(5)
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
