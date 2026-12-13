"""References list (APA 7) for the whole report. *text* is set in italics. Entries were checked against publisher or index pages."""
import re
import docx
from docx.shared import Inches
from docx.opc.constants import RELATIONSHIP_TYPE as RT

PROJ = r"C:\DSC651\MovieMetrics"
d = docx.Document(PROJ + r"\Chapter 3 Methodology (MovieMetrics) - FULL.docx")
for el in list(d.element.body):
    if not el.tag.endswith("sectPr"): d.element.body.remove(el)
for rid, rel in list(d.part.rels.items()):
    if rel.reltype == RT.IMAGE: del d.part.rels[rid]

REFS = [
 "Ajani, K., Lee, E., Xiong, C., Knaflic, C. N., Kemper, W., & Franconeri, S. (2022). Declutter and focus: Empirically evaluating design guidelines for effective data communication. *IEEE Transactions on Visualization and Computer Graphics, 28*(10), 3351–3364.",
 "Almustanyir, A. (2025). A global perspective of color vision deficiency: Awareness, diagnosis, and lived experiences. *Healthcare, 13*(16), Article 2031. https://doi.org/10.3390/healthcare13162031",
 "Aparicio, M., & Costa, C. J. (2015). Data visualization. *Communication Design Quarterly, 3*(1), 7–11.",
 "Bach, B., Freeman, E., Abdul-Rahman, A., Turkay, C., Khan, S., Fan, Y., & Chen, M. (2023). Dashboard design patterns. *IEEE Transactions on Visualization and Computer Graphics, 29*(1), 342–352. https://doi.org/10.1109/TVCG.2022.3209448",
 "Chiu, Y.-L., Du, J., Sun, Y., & Wang, J.-N. (2022). Do critical reviews affect box office revenues through community engagement and user reviews? *Frontiers in Psychology, 13*, Article 900360. https://doi.org/10.3389/fpsyg.2022.900360",
 "Chui, H. (2024). Shifting evaluations: The impact of status increase on quality evaluations in the movie industry. *International Journal of Business Strategy and Social Sciences, 7*(1). https://doi.org/10.18488/171.v7i1.3847",
 "Cleveland, W. S., & McGill, R. (1984). Graphical perception: Theory, experimentation, and application to the development of graphical methods. *Journal of the American Statistical Association, 79*(387), 531–554. https://doi.org/10.1080/01621459.1984.10478080",
 "Comiran, F., Kaltcheva, V. D., & Patino, A. (2025). Motion picture reviews as determinants of box office revenue in the post-COVID environment. *Journal of Applied Marketing Theory, 12*(2), 117–131. https://doi.org/10.20429/jamt.2025.120207",
 "Erdoğan, M., Alkan, N., Erdoğan, E. O., Durmuş-Özdemir, E., & Özdemir, Ş. (2026). Audience engagement or production scale? Determinants of film return on investment in the motion picture industry. *International Journal of Financial Studies, 14*(9), Article 228. https://doi.org/10.3390/ijfs14090228",
 "Ke, J., Liao, P., Li, J., & Luo, X. (2023). Effect of information load and cognitive style on cognitive load of visualized dashboards for construction-related activities. *Automation in Construction*, Article 105029. https://doi.org/10.1016/j.autcon.2023.105029",
 "Knaflic, C. N., Cisneros, M., & Velez, A. (2025). *Storytelling with data: Before and after: Practical makeovers for powerful data stories*. Wiley.",
 "Liu, Y., Pozdniakov, S., & Martinez-Maldonado, R. (2024). The effects of visualisation literacy and data storytelling dashboards on teachers' cognitive load. *Australasian Journal of Educational Technology, 40*(1). https://doi.org/10.14742/ajet.8988",
 "McKenzie, J. (2023). The economics of movies (revisited): A survey of recent literature. *Journal of Economic Surveys, 37*(2), 480–525. https://doi.org/10.1111/joes.12498",
 "Munzner, T. (2014). *Visualization analysis and design*. CRC Press.",
 "Oliva, D. (2024). *Movies (IMDb, earnings and more)* [Data set]. Kaggle. https://www.kaggle.com/datasets/delfinaoliva/movies",
 "Patel, A. M., Baxter, W., & Porat, T. (2024). Toward guidelines for designing holistic integrated information visualizations for time-critical contexts: Systematic review. *Journal of Medical Internet Research, 26*, Article e58088. https://doi.org/10.2196/58088",
 "Pozdniakov, S., Martinez-Maldonado, R., Tsai, Y.-S., Echeverria, V., Srivastava, N., & Gasevic, D. (2023). How do teachers use dashboards enhanced with data storytelling elements according to their data visualisation literacy skills? In *LAK23: 13th International Learning Analytics and Knowledge Conference*. ACM. https://doi.org/10.1145/3576050.3576063",
 "Quenum, V. J., Gagnon, E., & Mosconi, E. (2025). Enhancing data storytelling: A conceptual framework. In *Proceedings of the 58th Hawaii International Conference on System Sciences*.",
 "Schröder, K., Eberhardt, W., & Calero Valdez, A. (2023). *Telling stories with data: A systematic review* (arXiv:2312.01164). arXiv. https://doi.org/10.48550/arXiv.2312.01164",
 "Shahid, M., & Islam, M. A. (2023). Investigation of time series-based genre popularity features for box office success prediction. *PeerJ Computer Science, 9*, Article e1603. https://doi.org/10.7717/peerj-cs.1603",
 "Souza, T. L. D., Nishijima, M., & Pires, R. (2023). Revisiting predictions of movie economic success: Random forest applied to profits. *Multimedia Tools and Applications, 82*, 38397–38420. https://doi.org/10.1007/s11042-023-15169-4",
 "World Wide Web Consortium. (2018). *Web content accessibility guidelines (WCAG) 2.1*. https://www.w3.org/TR/WCAG21/",
 "Yang, L., Xu, X., Lan, X., Liu, Z., Guo, S., Shi, Y., Qu, H., & Cao, N. (2022). A design space for applying the Freytag's pyramid structure to data stories. *IEEE Transactions on Visualization and Computer Graphics, 28*(1), 922–932. https://doi.org/10.1109/TVCG.2021.3114774",
 "Zhang, [initials], & Shen, [initials]. (2026). [Title, journal and DOI to be confirmed by the author of Chapter 2.]",
]
assert REFS == sorted(REFS, key=lambda s: s.lower()), "not alphabetical"

d.add_heading("References", 1)
for ref in REFS:
    p = d.add_paragraph()
    pf = p.paragraph_format; pf.left_indent = Inches(0.5); pf.first_line_indent = Inches(-0.5)
    for i, part in enumerate(re.split(r"\*", ref)):
        if part: p.add_run(part).italic = (i % 2 == 1)
    if "[" in ref:
        for r in p.runs: r.font.highlight_color = 7  # yellow: needs completing
d.save(PROJ + r"\References (MovieMetrics).docx")
print(len(REFS), "references saved")
