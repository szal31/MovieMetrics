"""Builds Chapter 5 as a Word file using Chapter 3's styles. Figures come from the dashboard (via Chapter 4) and the draft."""
import copy, sys
import docx
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE as RT

PROJ = r"C:\DSC651\MovieMetrics"
FIG = sys.argv[1]
OUT = PROJ + r"\Chapter 5 Data Analysis and Storytelling (MovieMetrics).docx"

d = docx.Document(PROJ + r"\Chapter 3 Methodology (MovieMetrics) - FULL.docx")
body = d.element.body
for el in list(body):
    if not el.tag.endswith("sectPr"): body.remove(el)
for rid, rel in list(d.part.rels.items()):
    if rel.reltype == RT.IMAGE: del d.part.rels[rid]

def H(t, l): d.add_heading(t, l)
def P(t):
    p = d.add_paragraph(t); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY; return p
def S(t):  # bold step label inside a research question
    d.add_paragraph().add_run(t).bold = True
def L(label, t):  # pattern paragraph with a bold lead-in
    p = d.add_paragraph(); p.add_run(label).bold = True
    d.add_paragraph(t).alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
def F(name, cap, w=5.0):
    d.add_paragraph().add_run().add_picture(f"{FIG}\\{name}", width=Inches(w))
    d.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    c = d.add_paragraph(); c.add_run(cap).bold = True; c.alignment = WD_ALIGN_PARAGRAPH.CENTER
def T(cap, rows, widths=None):
    d.add_paragraph().add_run(cap).bold = True
    t = d.add_table(rows=len(rows), cols=len(rows[0])); t.style = "Table Grid"
    for i, r in enumerate(rows):
        for j, v in enumerate(r):
            c = t.cell(i, j); c.text = v
            if i == 0: c.paragraphs[0].runs[0].bold = True
            if widths: c.width = Inches(widths[j])
    d.add_paragraph()

# ============================================================ 5.1
H("Chapter 5: Data Analysis and Storytelling", 1)
H("5.1 Introduction", 2)
P("This chapter tells the story behind the MovieMetrics dashboard built in Chapter 4. It uses the charts in the Power BI "
  "dashboard to answer the research questions of this study, based on the cleaned dataset of 3,907 movies released between "
  "1929 and 2016. Each chart is read as part of a story, so the reader can see what the data shows, why it might be happening "
  "and what it means for the people who make and fund films.")
P("There are five research questions, and each one comes from a problem statement in Chapter 1 and an analytical objective in "
  "Section 3.4. The first looks at which of the 14 genres earn the most and whether the genre with the highest revenue also "
  "gives the best return per dollar spent. The second looks at how much budget is safe and how often movies lose money at each "
  "budget level. The third checks whether films with high IMDb scores or Oscar and Golden Globe wins make more money than other "
  "films. The fourth ranks the directors and lead actors whose films bring in the most at the box office, and the fifth follows "
  "how budgets, box office revenue and returns have changed from 1929 to 2016.")
P("Every research question follows the same six-step flow: introduction, graph, pattern, evidence, interpretation and "
  "conclusion. The introduction states what the question is trying to find out and which measures are used, such as total "
  "earnings, median return on investment (ROI) or loss rate. The graph presentation then names the chart type and explains "
  "what it shows. In the pattern analysis, the main trends are described, including the highest and lowest values, rises and "
  "falls over time, and any outliers.")
P("The supporting evidence gives the actual numbers from the charts and compares the groups by their values or by the "
  "percentage difference between them. The interpretation explains why the pattern might be happening, using what is known "
  "about the film industry, the studies reviewed in Chapter 2 and the limits of the dataset, such as genres that contain very "
  "few movies. Finally, the conclusion sums up what the pattern shows and links the answer back to its analytical objective, "
  "so that studio executives, producers, investors, directors and marketing managers can use it when they plan a new film. "
  "Section 5.7 then brings the five answers together into one overall message and a set of recommendations.")

# ============================================================ 5.2 RQ1
H("5.2 Research Question 1: How do the 14 movie genres differ in terms of total box office revenue, total earnings, median "
  "return on investment (ROI), and loss rate?", 2)
S("1. Introduction to the Research Question")
P("This research question examines the financial performance and profitability of the 14 movie genres in the MovieMetrics "
  "dataset. The analysis focuses on four financial indicators, namely total box office revenue, total earnings, median Return "
  "on Investment (ROI), and loss rate. Total box office revenue represents the overall income generated through movie ticket "
  "sales, while total earnings indicate the profit remaining after deducting production budgets from box office revenue. "
  "Median ROI measures the typical percentage return generated relative to the production budget, whereas loss rate "
  "represents the percentage of movies that experienced financial losses.")
P("These indicators are used to compare the financial performance of different movie genres and identify which genres "
  "generate the highest revenue, provide better investment returns, and experience lower financial risks. The analysis also "
  "examines whether genres with the highest total revenue necessarily provide the best return per dollar spent.")
P("By considering these four indicators together, the findings provide a more comprehensive understanding of movie "
  "profitability and can support studio executives, producers, and investors in making more informed financial decisions.")
S("2. Graph Presentation (pattern)")
P("This section presents the visualizations used to examine the financial performance of the 14 movie genres.")
F("bo_genre.png", "Figure 5.1: Total Box Office Revenue by Genre")
P("Figure 5.1 presents the total box office revenue generated by each of the 14 movie genres. Box office revenue refers to the "
  "total amount of money collected from ticket sales when movies are shown in cinemas. This indicator is used to measure the "
  "overall commercial performance of movies within each genre. By comparing total revenue, the analysis helps identify which "
  "genres attract the most audience spending and contribute the most to the film industry's overall box office revenue.")
F("roi_genre.png", "Figure 5.2: Median Return on Investment (ROI) by Genre")
P("Figure 5.2 presents the median Return on Investment (ROI) across movie genres. ROI measures the percentage of earnings "
  "generated relative to the production budget, while the median represents the middle ROI value when the movies are arranged "
  "from the lowest to the highest. This indicator helps evaluate the typical investment return of each genre and identify which "
  "genres provide better financial returns relative to their production costs. Only genres with at least 25 films are included "
  "to reduce the influence of results from very small groups.")
F("loss_genre.png", "Figure 5.3: Loss Rate by Genre")
P("Figure 5.3 illustrates the loss rate across the movie genres. Loss rate refers to the percentage of movies within a "
  "particular genre that recorded negative earnings, meaning their box office revenue was lower than their production budget. "
  "This indicator is used to measure the frequency of financial losses within each genre. By comparing the loss rates, the "
  "analysis helps identify which genres experience higher financial risk and which have a lower proportion of loss-making "
  "movies. Romance does not appear in the chart because none of its four movies made a loss.")
S("3a. Pattern/Trend Analysis")
P("This section identifies the main patterns and differences observed from the four financial indicators. Total earnings "
  "by genre follow almost the same order as total box office revenue, so they are shown in Table 5.1 rather than in a "
  "separate chart.")
L("Pattern 1: Total Box Office Revenue by Genre",
  "Based on Figure 5.1, Action recorded the highest total box office revenue among the 14 movie genres, followed by Comedy and "
  "Animation. Action generated approximately $167 billion in total box office revenue, while Comedy generated approximately "
  "$66 billion. This indicates that Action movies contributed significantly to the overall box office revenue in the dataset. "
  "However, the number of movies within each genre should also be considered when interpreting the results, as genres with "
  "more movie records have more opportunities to accumulate higher total revenue.")
L("Pattern 2: Total Earnings by Genre",
  "Based on Table 5.1, Action recorded the highest total earnings at approximately $108 billion, followed by Comedy at $43 "
  "billion and Animation at $32 billion. Adventure and Drama also recorded relatively high total earnings of $29 billion and "
  "$22 billion, respectively. In contrast, genres such as Mystery, Documentary, Romance and Western generated considerably "
  "lower total earnings. This pattern indicates that Action movies contributed the largest overall profit among the genres. It "
  "also shows that the financial contribution of each genre differs considerably after production budgets are deducted.")
L("Pattern 3: Median Return on Investment (ROI) by Genre",
  "Based on Figure 5.2, Horror recorded the highest median ROI at 229.2%, followed by Sci-Fi at 173.3% and Documentary at "
  "158.3%. Animation and Adventure also demonstrated relatively high median ROI values of 150.0% and 120.0%, respectively. In "
  "contrast, Drama recorded the lowest median ROI at 79.1%, followed by Biography at 85.3% and Thriller at 88.0%. Action, despite "
  "generating the highest total box office revenue, recorded a median ROI of only 100.9%. This pattern indicates that genres "
  "with higher total box office revenue do not necessarily provide the highest return relative to their production budgets. "
  "Horror demonstrates a considerably higher median ROI than Action, suggesting stronger typical investment efficiency among "
  "the genres analysed.")
L("Pattern 4: Loss Rate by Genre",
  "Based on Figure 5.3, Drama recorded the highest loss rate at 31.14%, followed by Biography at 29.13% and Comedy at 26.95%. "
  "Crime recorded a loss rate of 25.29%, while Adventure recorded 24.68%. Documentary and Action recorded relatively similar "
  "loss rates of 23.91% and 23.46%, respectively. On the other hand, Western recorded the lowest displayed loss rate at 9.09%, "
  "followed by Horror at 14.22% and Animation at 18.08%. This pattern indicates that the proportion of movies experiencing "
  "financial losses varies across genres. Drama and Biography have relatively high loss rates, while Western and Horror have "
  "lower observed loss rates. However, Western only contains 11 movies, meaning its low loss rate should be interpreted "
  "carefully because it is based on a small number of records.")
S("3b. Supporting Evidence")
T("Table 5.1: Summary of Movie Genre Financial Performance", [
    ["Genre", "No. of films", "Total earnings (US$bn)", "Loss rate"],
    ["Action", "942", "108.5", "23.46%"], ["Comedy", "1,002", "42.8", "26.95%"], ["Animation", "177", "32.2", "18.08%"],
    ["Adventure", "235", "29.3", "24.68%"], ["Drama", "594", "22.3", "31.14%"], ["Horror", "218", "9.5", "14.22%"],
    ["Crime", "261", "9.1", "25.29%"], ["Biography", "230", "8.9", "29.13%"], ["Sci-Fi", "67", "7.0", "20.90%"],
    ["Thriller", "100", "3.3", "23.00%"], ["Mystery", "20", "1.5", "20.00%"], ["Documentary", "46", "0.9", "23.91%"],
    ["Romance", "4", "0.5", "0.00% (no losses)"], ["Western", "11", "0.2", "9.09%"]], [1.6, 1.2, 1.9, 1.6])
P("The table provides supporting evidence of the differences in financial performance between the 14 movie genres. Action "
  "recorded the highest total earnings at approximately $108 billion, while Comedy had the largest number of movies with 1,002 "
  "records. Although Action generated the highest total earnings, it did not record the highest loss rate. Drama recorded the "
  "highest loss rate at 31.14%, indicating that a greater proportion of Drama movies experienced financial losses compared with "
  "other genres.")
P("Meanwhile, Western recorded the lowest displayed loss rate at 9.09%. However, this result should be interpreted carefully "
  "because the genre contains only 11 movies. Similarly, Romance contains only four movies, none of which made a loss, so its "
  "0% loss rate says little about the genre as a whole. These results demonstrate why both total financial values and "
  "percentage-based measures are necessary when evaluating movie genre profitability.")
S("4. Justification / Interpretation")
P("The findings show that the financial performance of movie genres should not be evaluated using total box office revenue or "
  "total earnings alone. Although Action recorded the highest total earnings at approximately $108 billion, its performance "
  "should also be considered in relation to the number of movies produced and the returns generated from their production "
  "budgets. Action contains 942 movies, making it the second-largest genre in the dataset after Comedy, which contains 1,002 "
  "movies. Therefore, its high total earnings may partly reflect the larger number of films contributing to the overall amount.")
P("The loss rate provides another perspective on financial risk. Drama recorded the highest loss rate at 31.14%, even though it "
  "generated approximately $22 billion in total earnings. This indicates that a genre can generate positive overall earnings "
  "while still having a relatively high proportion of individual movies experiencing financial losses. In addition, Western "
  "recorded the lowest displayed loss rate at 9.09%. However, because it contains only 11 movies, the result may not represent "
  "the performance of the genre reliably. The dataset also contains only four Romance movies, which makes comparisons for this "
  "genre particularly limited.")
P("Median ROI is important because it evaluates the typical return relative to the production budget rather than focusing on "
  "the total financial contribution. The use of median ROI is also appropriate for this dataset because extremely high ROI "
  "values from individual movies can influence average-based measurements. The methodology therefore uses median ROI and "
  "excludes genres with fewer than 25 movies from the ROI rankings.")
P("These results agree closely with previous studies. Shahid and Islam (2023), in their analysis of 5,019 English-language "
  "movies, found that Action and Adventure generated the highest revenue while Horror achieved a higher ROI, and concluded that "
  "earning more revenue does not necessarily give the best return. The MovieMetrics data shows the same pattern: Action leads "
  "in total revenue and earnings, while Horror has the highest median ROI of the genres with enough films. Erdoğan et al. (2026) "
  "found that genre has relatively little effect on investment outcomes once audience engagement and financial scale are taken "
  "into account, which supports treating genre as one useful signal rather than a guarantee of profit.")
P("From a business perspective, these findings are useful for studio executives, producers and investors because they "
  "highlight the importance of considering both profitability and financial risk when selecting movie genres. A genre with high "
  "total earnings may not necessarily provide the best investment efficiency, while a genre with a lower loss rate may still have "
  "a relatively small overall financial contribution. Therefore, combining total box office revenue, total earnings, median ROI "
  "and loss rate provides a more balanced evaluation of movie genre performance. This approach supports the original objective "
  "of MovieMetrics, which is to help film industry stakeholders make more informed financial decisions.")
S("5. Conclusion to the Research Question")
P("In conclusion, the analysis reveals noticeable differences in the financial performance of the 14 movie genres. Action "
  "recorded the highest total earnings at approximately $108 billion, while Comedy contained the largest number of movies with "
  "1,002 records. These findings demonstrate that Action contributed the most to overall earnings, whereas Comedy had the largest "
  "representation in the dataset.")
P("However, financial performance also differs when examining loss rates. Drama recorded the highest loss rate at 31.14%, while "
  "Western recorded the lowest displayed loss rate at 9.09%. This indicates that genres with higher total earnings do not "
  "necessarily experience lower financial risks. Furthermore, median ROI is an important indicator for evaluating investment "
  "efficiency because it measures the typical return relative to production costs. Horror, with a median ROI of 229.2%, gives "
  "more than twice the typical return of Action at 100.9%. Therefore, total box office revenue and total earnings alone are "
  "insufficient to determine which genre provides the best return per dollar spent.")
P("Overall, the findings highlight the importance of comparing multiple financial indicators when evaluating movie genres. By "
  "considering total revenue, total earnings, median ROI and loss rate together, studio executives, producers and investors can "
  "obtain a better understanding of genre profitability and make more informed investment decisions. This answers analytical "
  "objective 1.")

# ============================================================ 5.3 RQ2
H("5.3 Research Question 2: How much budget is safe, and how often do movies lose money?", 2)
S("1. Introduction to the Research Question")
P("This research question looks at how the size of a movie budget affects the chance of losing money. It asks two things: how "
  "often movies lose money, and which budget level is the safest. A movie makes a loss when its box office revenue is lower than "
  "its budget. The loss rate is the percentage of movies in a group that made a loss. The dashboard groups budgets into three "
  "levels: Low (below $20 million), Medium ($20 million to $80 million) and High (above $80 million).")
P("The analysis compares the loss rate, median Return on Investment (ROI) and total earnings for each budget level. It also "
  "looks at IMDb ratings, because a well-made movie may be less likely to lose money. The results can help studio executives, "
  "producers and investors decide how much to spend on a new movie and how much risk they are taking.")
S("2. Graph Presentation (pattern)")
P("This section shows the charts used to study the link between budget and losing money.")
F("profit_budget.png", "Figure 5.4: Profit Status by Budget Category (% of films)", 4.2)
P("Figure 5.4 shows the percentage of movies in each budget level that made a profit, broke even or made a loss. Each column "
  "adds up to 100%, so the three budget levels can be compared fairly even though they have different numbers of movies.")
F("scatter.png", "Figure 5.5: Budget against Box Office (one dot per film, $ million)", 5.6)
P("Figure 5.5 shows each movie as one dot, with its budget on the horizontal axis and its box office revenue on the vertical "
  "axis. A movie lost money when its box office revenue is lower than its budget. This chart shows how box office results "
  "change as budgets get bigger.")
F("matrix.png", "Figure 5.6: Median ROI by Budget Category and IMDb Category", 4.6)
P("Figure 5.6 shows the median ROI for each mix of budget level and IMDb rating. The rows show the budget levels and the columns "
  "show the IMDb ratings. Darker boxes mean a higher median ROI. IMDb ratings are grouped as High (7.0 and above), Medium (5.0 "
  "to 6.9) and Low (below 5.0). The Total column shows the median ROI for each budget level, and the Total row shows the median "
  "ROI for each IMDb rating. This chart shows whether audience ratings change the link between budget and return.")
S("3a. Pattern/Trend Analysis")
P("This section describes the main patterns found in the charts.")
L("Pattern 1: How Often Movies Lose Money",
  "Out of 3,907 movies, 983 made a loss. This is a loss rate of 25.2%, or about one in every four movies. Another 66 movies "
  "(1.7%) broke even, and 2,858 movies (73.2%) made a profit. This shows that losing money is common in the film industry, even "
  "before marketing costs are counted.")
L("Pattern 2: Loss Rate by Budget Category",
  "Based on Figure 5.4, High-budget movies had the lowest loss rate at 8.6%, and 90.4% of them made a profit. Low-budget movies "
  "had a loss rate of 26.3%, and Medium-budget movies had the highest loss rate at 28.0%. This means the loss rate does not go "
  "down step by step as the budget goes up. Low-budget and Medium-budget movies lose money at almost the same rate. The loss "
  "rate only drops sharply above $80 million, the boundary of the High budget category.")
L("Pattern 3: Budget against Box Office",
  "Based on Figure 5.5, movies with bigger budgets usually earn more at the box office, as the dots rise from left to right. "
  "Movies with budgets below $80 million are packed closely together near the bottom of the chart, and many of them earned "
  "about the same as, or less than, their budget. Movies with budgets above $80 million are more spread out, and most of them "
  "earned well above their budget. This matches Figure 5.4, where only 36 of the 418 High-budget movies lost money. It shows "
  "that, of the three budget categories used in this study, the change from Medium to High is where the risk of losing money "
  "changes the most.")
L("Pattern 4: Median ROI by Budget and IMDb Rating",
  "Based on Figure 5.6, IMDb rating makes a big difference at every budget level. High-budget movies with a High IMDb rating had "
  "the best median ROI at 270.8%, followed by Low-budget movies with a High IMDb rating at 258.6%. Medium-budget movies with a "
  "Low IMDb rating had the lowest median ROI at only 8.3%. Within every IMDb level, Medium-budget movies had a lower median ROI "
  "than both Low-budget and High-budget movies. This means the Medium budget range gives the weakest return, not just the "
  "highest loss rate.")
S("3b. Supporting Evidence")
T("Table 5.2: Financial Performance by Budget Category", [
    ["Budget category", "No. of films", "Loss rate", "Median ROI", "Total earnings (US$bn)"],
    ["Low (< $20M)", "1,749", "26.30%", "150.0%", "50.6"], ["Medium ($20M–$80M)", "1,740", "27.99%", "78.3%", "108.0"],
    ["High (> $80M)", "418", "8.61%", "162.3%", "117.3"], ["All films", "3,907", "25.16%", "110.0%", "276.0"]],
  [1.7, 1.0, 1.0, 1.1, 1.7])
P("The table shows that High-budget movies are only 418 of the 3,907 movies (10.7%). Even so, they earned the most money in "
  "total, about $117 billion, and had the lowest loss rate at 8.61%. Medium-budget movies had the highest loss rate at 27.99% and "
  "the lowest median ROI at 78.3%. Overall, High-budget movies had the highest median ROI at 162.3%, followed by Low-budget "
  "movies at 150.0%. Medium-budget movies also lost the most money. The 487 Medium-budget movies that made a loss lost about "
  "$8.7 billion in total. In comparison, loss-making Low-budget movies lost $2.4 billion and loss-making High-budget movies lost "
  "$1.9 billion.")
T("Table 5.3: Loss Rate and Median ROI by Budget Category and IMDb Category", [
    ["IMDb category", "Low budget", "Medium budget", "High budget"],
    ["High (7.0+)", "17.4% loss / 258.6% ROI", "13.4% loss / 164.0% ROI", "3.0% loss / 270.8% ROI"],
    ["Medium (5.0–6.9)", "31.5% loss / 100.0% ROI", "32.0% loss / 60.0% ROI", "10.8% loss / 124.7% ROI"],
    ["Low (< 5.0)", "38.5% loss / 45.0% ROI", "43.5% loss / 8.3% ROI", "30.0% loss / 35.5% ROI"]], [1.5, 1.7, 1.7, 1.7])
P("Table 5.3 shows that High-budget movies with a High IMDb rating were the safest group, as only 3.0% of them lost money. "
  "However, a big budget did not protect poorly rated movies: 30.0% of High-budget movies with a Low IMDb rating still lost "
  "money. This group has only 20 movies, so the result is based on a small sample. The loss rates in this table can be checked "
  "in the dashboard by selecting a budget and IMDb level in the slicers and reading the Profit Status chart.")
S("4. Justification / Interpretation")
P("The results suggest that budgets above $80 million have the lowest risk of losing money. Only 8.6% of High-budget movies "
  "lost money, compared with about one in four movies with smaller budgets. One likely reason is that big-budget movies are "
  "often made by major studios, are part of well-known franchises or star famous actors, and get large marketing campaigns. "
  "These things help them reach a large audience.")
P("The $20 million to $80 million range appears to be the riskiest. These movies cost much more than Low-budget movies, but they "
  "often do not have the famous franchises or large marketing support of High-budget movies. As a result, they had the highest "
  "loss rate, the lowest median ROI and the biggest total losses.")
P("However, a low loss rate does not mean a small loss. When a High-budget movie fails, it loses much more money. The typical "
  "loss for a High-budget movie that failed was about $28.2 million, compared with about $4.2 million for a Low-budget movie. "
  "For smaller studios or investors, Low-budget movies may be the safer choice, because each failure costs less and the median "
  "ROI of 150.0% is still strong.")
P("The IMDb results show that quality matters as much as budget. Movies with low ratings lost money much more often at every "
  "budget level. This means spending more money is not enough on its own. The movie also needs to be liked by audiences. This "
  "is in line with Souza et al. (2023), who stress that high box office revenue does not ensure profit when production "
  "spending is also high, and with McKenzie (2022), who explains that film outcomes depend on many factors together, such as "
  "audience demand and creative talent, rather than on a single variable such as budget.")
P("There are some limitations. First, the dataset counts a movie as profitable when its box office revenue is higher than its "
  "budget. In reality, cinemas keep part of the ticket sales and marketing costs are not included in the budget, so the real "
  "loss rate is likely higher. If a movie needed to earn 2.5 times its budget to break even, 55.9% of all movies would not "
  "break even. Second, budgets are not adjusted for inflation, unlike in Souza et al. (2023), and all High-budget movies were "
  "released from 1990 onwards. Third, the dataset only includes movies with recorded budget and box office figures, so some "
  "movies that failed badly may be missing. Lastly, at least one record seems to be wrong: The Messenger: The Story of Joan of "
  "Arc (1999) has a recorded budget of $390 million, which is much higher than its commonly reported budget.")
P("For studio executives, producers and investors, these results show that choosing a budget should depend on how much loss "
  "they can afford, how good the movie is likely to be and how wide its audience appeal is, not on budget size alone.")
S("5. Conclusion to the Research Question")
P("In conclusion, movies lose money quite often. In this dataset, 25.2% of all movies, or about one in four, did not earn back "
  "their budget at the box office. The safest budget level, based on loss rate, is above $80 million. High-budget movies had a "
  "loss rate of only 8.6% and the highest median ROI at 162.3%. The riskiest range is $20 million to $80 million, which had the "
  "highest loss rate at 28.0%, the lowest median ROI at 78.3% and the biggest total losses.")
P("However, when a High-budget movie fails, the loss is much bigger. High-budget movies with poor ratings also still lost money "
  "30.0% of the time. Low-budget movies give a strong median return with much smaller losses, so they may suit smaller studios "
  "and investors. Overall, a big budget alone does not make a movie safe. By looking at budget level, loss rate, median ROI and "
  "audience ratings together, studio executives, producers and investors can choose a budget that fits their goals and the "
  "amount of risk they can accept. This answers analytical objective 2.")

# ============================================================ 5.4 RQ3
H("5.4 Research Question 3: Do films with high IMDb scores or Oscar and Golden Globe wins make more money than other films?", 2)
S("1. Introduction to the Research Question")
P("This research question looks at whether the quality of a movie, as judged by audiences and by award juries, is linked to how "
  "much money it makes. Two measures of quality are used. The first is the IMDb Category, which groups each movie's IMDb score "
  "into High (7.0 and above), Medium (5.0 to 6.9) and Low (below 5.0). The second is Award Status, which separates the 458 "
  "movies that won at least one Oscar or Golden Globe award (11.7% of the dataset) from the 3,449 movies that won none.")
P("For each group, the analysis compares the median box office revenue, median earnings, median ROI and loss rate. Medians are "
  "used because a few blockbusters would otherwise dominate the results. The answer matters to producers deciding how much to "
  "invest in script and production quality, and to marketing managers deciding how much to rely on reviews and award campaigns.")
S("2. Graph Presentation (pattern)")
P("This section presents the dashboard visuals used to compare movies by audience rating and award recognition.")
F("donut.png", "Figure 5.7: Films by IMDb Category", 2.6)
P("Figure 5.7 is a donut chart showing the share of movies in each IMDb category. It shows how the dataset is split between "
  "well-rated, average and poorly rated films, which is needed to judge how reliable the comparisons are.")
P("The Total row of Figure 5.6 in Section 5.3 is also used here, because it gives the median ROI for each IMDb category across "
  "all budget levels.")
F("profit_award.png", "Figure 5.8: Profit Status by Award Status (% of films)", 4.2)
P("Figure 5.8 is a 100% stacked bar chart that splits award winners and films without awards into profitable, break-even and "
  "loss-making films. Because each bar adds up to 100%, the small group of award winners can be compared fairly with the much "
  "larger group of films without awards.")
F("mrcard.png", "Figure 5.9: Median Earnings by Award Status", 2.6)
P("Figure 5.9 is a multi-row card that shows the median earnings of a typical award-winning film and a typical film without "
  "awards as two exact figures.")
S("3a. Pattern/Trend Analysis")
L("Pattern 1: Most Movies Are Rated Medium",
  "Based on Figure 5.7, more than half of the movies (57.0%, or 2,227 films) have a Medium IMDb rating, about a third (34.8%, or "
  "1,358 films) have a High rating, and only 8.2% (322 films) have a Low rating. The Low group is the smallest, so its results "
  "should be read with some care, but it is still large enough to compare.")
L("Pattern 2: Higher Ratings Go with Higher Returns",
  "Based on the Total row of Figure 5.6, the median ROI falls step by step as the rating falls: 220.5% for High-rated movies, "
  "80.5% for Medium-rated movies and only 17.5% for Low-rated movies. The same order appears in the loss rate. Only 14.3% of "
  "High-rated movies lost money, compared with 29.6% of Medium-rated and 40.4% of Low-rated movies. In other words, a poorly "
  "rated movie is almost three times as likely to lose money as a well-rated one.")
L("Pattern 3: Award Winners Rarely Lose Money",
  "Based on Figure 5.8, only 5.2% of award-winning movies lost money, compared with 27.8% of movies without awards. Award "
  "winners are more than five times less likely to make a loss. Figure 5.9 shows that the typical award winner earned $76.5 "
  "million, almost six times the $13.0 million earned by a typical film without awards.")
L("Pattern 4: Awards Are Not Bought with Big Budgets",
  "Award winners did not have bigger budgets. Their median budget was $19.2 million, slightly lower than the $22.0 million of "
  "films without awards, yet their median ROI was 396.8% against 91.7%. Award winners also kept a low loss rate at every budget "
  "level: 4.3% of the 231 Low-budget winners, 7.5% of the 160 Medium-budget winners and 3.0% of the 67 High-budget winners "
  "lost money. At the same time, the two quality measures overlap strongly: 409 of the 458 award winners (89.3%) have a High "
  "IMDb rating, and none has a Low rating.")
S("3b. Supporting Evidence")
T("Table 5.4: Financial Performance by IMDb Category and Award Status", [
    ["Group", "No. of films", "Median box office (US$M)", "Median earnings (US$M)", "Median ROI", "Loss rate"],
    ["IMDb High (7.0+)", "1,358", "55.0", "34.0", "220.5%", "14.3%"],
    ["IMDb Medium (5.0–6.9)", "2,227", "41.0", "13.5", "80.5%", "29.6%"],
    ["IMDb Low (< 5.0)", "322", "24.5", "3.0", "17.5%", "40.4%"],
    ["Award winner", "458", "101.5", "76.5", "396.8%", "5.2%"],
    ["No award", "3,449", "38.0", "13.0", "91.7%", "27.8%"]], [1.6, 0.9, 1.2, 1.2, 0.9, 0.8])
P("The table confirms that both quality measures point in the same direction. Moving from Low to High IMDb rating, the median "
  "box office more than doubles from $24.5 million to $55.0 million, and the median earnings rise more than elevenfold, from "
  "$3.0 million to $34.0 million. Award winners do even better: their median box office of $101.5 million is 2.7 times that of "
  "films without awards, even though their budgets are slightly smaller.")
S("4. Justification / Interpretation")
P("The results suggest that quality pays. A film that audiences rate highly is likely to be recommended to others and to stay "
  "in cinemas for longer, and a film that wins a major award gains publicity and often a second run in cinemas. Because award "
  "winners did not have bigger budgets, their success seems to come from the film itself rather than from spending, which is "
  "encouraging for producers with limited budgets.")
P("This agrees with Chiu et al. (2022), who found that the positivity of professional reviews was linked to revenue, both "
  "directly and through community engagement. However, the result should not be read as proof that a high rating causes high "
  "revenue. Erdoğan et al. (2026) found that the number of votes was a more reliable signal of investment results than the "
  "average rating, and this dataset only contains the average IMDb score, so it cannot separate how good a film is from how "
  "many people saw it. Chui (2024) also found that winning an Academy Award did not lead to more positive audience ratings, "
  "which suggests that awards and ratings measure different things even though they overlap strongly in this dataset.")
P("There are also timing limits. Both the IMDb score and the awards are only known after a film is released, so they cannot "
  "be used to predict success before production begins. Successful films may also attract more award attention, which means "
  "the link may partly run from box office success to awards rather than the other way round. In addition, earnings do not "
  "include marketing costs, and award campaigns themselves can be expensive.")
S("5. Conclusion to the Research Question")
P("In conclusion, films with high IMDb scores or Oscar and Golden Globe wins make clearly more money than other films. "
  "High-rated films have a median ROI of 220.5% compared with 17.5% for Low-rated films, and award winners lose money only 5.2% "
  "of the time compared with 27.8% for other films, while earning almost six times as much. Since award winners did not spend "
  "more, the quality of the film appears to matter more than the size of its budget.")
P("For studio executives and producers, this means that investment in script development, casting and production quality is "
  "likely to reduce financial risk. For marketing managers, strong reviews and award recognition are worth promoting, but they "
  "should be treated as signals that support a release rather than guarantees of success. This answers analytical objective 3.")

# ============================================================ 5.5 RQ4
H("5.5 Research Question 4: Which directors and lead actors bring in the most revenue?", 2)
S("1. Introduction to the Research Question")
P("This research question identifies the directors and lead actors whose films bring in the most money at the box office, and "
  "checks whether bringing in the most revenue also means giving the best return. Only the first-billed actor (Actor 1) of each "
  "film is used, because the lead actor is the one most closely linked to a film's marketing and success.")
P("The analysis uses total box office revenue to rank the talent, and then adds the average box office per film, the median "
  "ROI, the number of films that lost money, and the Director Box Office % and Actors Box Office % attributes. Director Box "
  "Office % shows how often a director's films earned at least double their budget. Actors Box Office % gives a similar "
  "track-record score for the main cast of each film, so for each lead actor the average across their films is used. Both "
  "measure how reliable the talent is rather than how large their total is. The results help producers and investors decide who to hire for a new "
  "film.")
S("2. Graph Presentation (pattern)")
P("This section presents the three ranking charts on the Talent Analysis page of the dashboard.")
F("directors.png", "Figure 5.10: Top 10 Directors by Total Box Office", 4.6)
P("Figure 5.10 is a bar chart that ranks the ten directors whose films have the highest combined box office revenue.")
F("actors_bo.png", "Figure 5.11: Top 10 Lead Actors by Total Box Office", 5.0)
P("Figure 5.11 ranks the ten lead actors whose films have the highest combined box office revenue.")
F("actors_roi.png", "Figure 5.12: Top 10 Lead Actors by Median ROI (actors with 5+ films)", 5.0)
P("Figure 5.12 ranks lead actors by the median ROI of their films. Only the 170 actors who led at least five films are "
  "included, so that a single lucky film cannot put an actor at the top.")
S("3a. Pattern/Trend Analysis")
L("Pattern 1: Steven Spielberg Leads the Directors by a Wide Margin",
  "Based on Figure 5.10, Steven Spielberg's 26 films earned $10.2 billion at the box office, about 55% more than the second "
  "director, Peter Jackson, with $6.6 billion. James Cameron ($6.4 billion), Michael Bay ($5.9 billion) and Christopher Nolan "
  "($4.3 billion) complete the top five. Together, the top ten directors account for 12.2% of all the box office revenue in the "
  "dataset, even though there are 1,760 directors and 1,005 of them directed only one film.")
L("Pattern 2: Fewer Films Can Mean More Power per Film",
  "The ranking hides large differences in the number of films. James Cameron reached $6.4 billion with only 7 films, an average "
  "of $911 million per film, which is more than twice Spielberg's average of $391 million. Peter Jackson ($730 million per film "
  "from 9 films) and George Lucas ($689 million from 5 films) also have very high averages, while Ridley Scott reached the top "
  "ten mainly through volume, with 16 films averaging $210 million.")
L("Pattern 3: Top Directors Are Very Reliable",
  "Most of the top directors rarely lost money. Peter Jackson, James Cameron, Christopher Nolan and George Lucas did not lose "
  "money on any of their films in the dataset, and Spielberg lost money on only one of his 26 films. Christopher Nolan and George "
  "Lucas have a Director Box Office % of 100, and Cameron (85.7) and Spielberg (84.6) are also high, compared with an average of "
  "52.6 for all films. Ridley Scott is the exception, with a Director Box Office % of 35.3 and a median ROI of 89.7%, the lowest "
  "of the ten.")
L("Pattern 4: Lead Actor Totals Are More Even",
  "Based on Figure 5.11, Johnny Depp leads the actors with $8.3 billion from 34 films, followed by Tom Cruise ($7.1 billion), "
  "Leonardo DiCaprio ($7.0 billion), Tom Hanks ($6.9 billion) and Harrison Ford ($6.8 billion). The gap between first and tenth "
  "place ($8.3 billion against $5.3 billion) is much smaller than for directors ($10.2 billion against $3.4 billion).")
L("Pattern 5: The Highest-Earning Actors Are Not the Best Investments",
  "Based on Figure 5.12, the ROI ranking is almost completely different from the revenue ranking. Steve Carell (580.8%), Costas "
  "Mandylor (580.0%) and Lin Shaye (568.0%) lead, and only Jennifer Lawrence (515.8%) appears in both top-ten lists. Several ROI "
  "leaders work mostly on cheaper films: the median budget of Steve Carell's films is $10 million and that of Lin Shaye's films "
  "is $5 million. In contrast, Robert Downey Jr., seventh by revenue with $5.5 billion, has a median ROI of only 59.3%.")
S("3b. Supporting Evidence")
T("Table 5.5: Top 10 Directors by Total Box Office", [
    ["Director", "Films", "Total box office (US$bn)", "Average per film (US$M)", "Median ROI", "Director Box Office %", "Loss films"],
    ["Steven Spielberg", "26", "10.2", "391", "343.8%", "84.6", "1"], ["Peter Jackson", "9", "6.6", "730", "325.8%", "72.7", "0"],
    ["James Cameron", "7", "6.4", "911", "894.6%", "85.7", "0"], ["Michael Bay", "12", "5.9", "493", "321.2%", "69.2", "1"],
    ["Christopher Nolan", "8", "4.3", "532", "328.9%", "100.0", "0"], ["Chris Columbus", "11", "3.9", "354", "218.0%", "72.7", "3"],
    ["Robert Zemeckis", "13", "3.7", "287", "191.0%", "61.5", "1"], ["George Lucas", "5", "3.4", "689", "793.0%", "100.0", "0"],
    ["Ridley Scott", "16", "3.4", "210", "89.7%", "35.3", "1"], ["Gore Verbinski", "7", "3.4", "479", "221.0%", "57.1", "1"]],
  [1.4, 0.5, 1.0, 1.0, 0.9, 1.0, 0.6])
T("Table 5.6: Top 10 Lead Actors by Total Box Office", [
    ["Lead actor", "Films", "Total box office (US$bn)", "Median budget (US$M)", "Median ROI", "Average Actors Box Office %"],
    ["Johnny Depp", "34", "8.3", "40", "132.5%", "56.3"], ["Tom Cruise", "24", "7.1", "65", "269.8%", "69.8"],
    ["Leonardo DiCaprio", "20", "7.0", "85", "229.8%", "46.7"], ["Tom Hanks", "24", "6.9", "60", "290.5%", "69.6"],
    ["Harrison Ford", "27", "6.8", "40", "270.6%", "80.7"], ["Will Smith", "19", "6.6", "107", "189.2%", "40.1"],
    ["Robert Downey Jr.", "26", "5.5", "52", "59.3%", "68.6"], ["J.K. Simmons", "29", "5.3", "34", "147.7%", "66.6"],
    ["Chris Hemsworth", "13", "5.3", "115", "133.5%", "65.5"], ["Jennifer Lawrence", "14", "5.3", "69", "515.8%", "81.8"]],
  [1.5, 0.6, 1.1, 1.1, 1.0, 1.1])
P("The tables show that the top directors are, on average, more reliable than the top lead actors. The average Director Box "
  "Office % of the top ten directors is 73.9, compared with an average Actors Box Office % of 64.6 for the top ten lead actors, although the actor figure is a cast-level score and is therefore only a rough comparison. "
  "Among the actors, Jennifer Lawrence (81.8) and Harrison Ford (80.7) are the most reliable, while Will Smith (40.1) and Leonardo "
  "DiCaprio (46.7) reached high totals through big-budget films with a lower success rate.")
S("4. Justification / Interpretation")
P("A director with a strong track record seems to be the most valuable single choice for a film. The top directors not only "
  "earn more in total, but also rarely lose money and earn at least double their budget much more often than average. This is "
  "consistent with Zhang and Shen (2026), who found that the effect of actor-related factors on box office lost its significance "
  "once the director's past box office power was included. McKenzie (2023) also describes creative talent as a key economic "
  "input in film, which explains why proven directors are able to attract the large budgets and franchises that drive these "
  "totals.")
P("The difference between the revenue and ROI rankings of actors is important for investors. Big stars bring in big totals, "
  "but often in expensive films, so their typical return is not always high. Actors such as Steve Carell, Lin Shaye and Costas "
  "Mandylor give much higher returns on smaller budgets, often in comedy and horror, which links back to the high ROI of Horror "
  "found in Section 5.2. The dashboard's drill-through makes this easy to explore: selecting the Low budget level on the "
  "Financial page and opening the Talent page shows which directors and actors perform best on low-budget films.")
P("These rankings have limits. Total box office favours people with long careers and many large films, so it reflects "
  "experience as well as talent. Franchise films also make it hard to separate the effect of a director or actor from the "
  "effect of the franchise itself. Only the lead actor is considered, and the figures are not adjusted for inflation, which "
  "favours recent careers.")
S("5. Conclusion to the Research Question")
P("In conclusion, Steven Spielberg is the director whose films bring in the most revenue ($10.2 billion), and Johnny Depp is "
  "the lead actor with the highest total ($8.3 billion). However, the strongest finding is about reliability rather than size: "
  "the top directors, especially Christopher Nolan, George Lucas, James Cameron and Peter Jackson, almost never lost money, while "
  "the highest-earning actors do not necessarily give the best return.")
P("For producers and investors with large budgets, a proven director is the safest choice. For smaller studios, the actor ROI "
  "ranking and the drill-through to low-budget films point to talent that delivers strong returns at lower cost. This answers "
  "analytical objective 4.")

# ============================================================ 5.6 RQ5
H("5.6 Research Question 5: How have budgets, box office revenue and returns changed from 1929 to 2016?", 2)
S("1. Introduction to the Research Question")
P("This research question follows how the cost of making films, the money they bring in and the return they give have changed "
  "over time. Release years are grouped into decades, from the 1920s to the 2010s. The measures used are the median budget, the "
  "total box office revenue, the median ROI and the loss rate for each decade. The median ROI line only includes decades with at "
  "least 25 films, so it starts in the 1960s.")
P("The results help investors understand whether the film industry has become more or less profitable, and which period is a "
  "fair benchmark when planning a new film.")
S("2. Graph Presentation (pattern)")
P("This section presents the two trend charts at the bottom of the Main Overview page.")
F("budget_decade.png", "Figure 5.13: Median Budget by Decade", 4.6)
P("Figure 5.13 is a column chart that shows the budget of a typical film released in each decade.")
F("roi_decade.png", "Figure 5.14: Median ROI by Decade (decades with 25+ films)", 4.6)
P("Figure 5.14 is a line chart that shows how the typical return on a film has changed from one decade to the next. The two "
  "charts are placed side by side on the dashboard so that changes in cost and changes in return can be read together.")
S("3a. Pattern/Trend Analysis")
L("Pattern 1: The Dataset Is Dominated by Recent Films",
  "Most films in the dataset are recent. 88.4% were released in 1990 or later, and the 2000s alone contain 1,682 films (43.1%). "
  "Only 53 films were released before 1960, and the 2010s stop in 2016. This uneven spread is important when comparing decades.")
L("Pattern 2: Budgets Rose Sharply, Then Levelled Off",
  "Based on Figure 5.13, the median budget rose from $1.5 million in the 1930s to $5.0 million in the 1970s, $12.0 million in the "
  "1980s and $25.0 million in the 1990s. The largest jump came between the 1980s and the 1990s, when the typical budget roughly "
  "doubled. Since then, the median budget has stayed at $25.0 million in the 1990s, 2000s and 2010s. No film in the dataset had a "
  "budget above $80 million before 1990.")
L("Pattern 3: Returns Fell as Budgets Rose, Then Recovered",
  "Based on Figure 5.14, the median ROI was 436.4% in the 1960s and peaked at 517.6% in the 1970s. It then fell sharply to 231.2% "
  "in the 1980s, 100.0% in the 1990s and its lowest point of 79.0% in the 2000s, before recovering to 136.4% in the 2010s. The "
  "loss rate moved the opposite way, rising from 11.8% in the 1970s to 29.1% in the 2000s, then falling to 22.4% in the 2010s.")
L("Pattern 4: The 2010s Earned More per Film",
  "Total box office was $68.4 billion in the 1990s, $167.6 billion in the 2000s and $151.4 billion in the 2010s, even though the "
  "2010s only run from 2010 to 2016. The 2010s hold 27.7% of the films but 36.3% of all box office revenue, and the typical film "
  "earned $56.0 million at the box office, compared with $42.2 million in the 2000s, at the same median budget.")
S("3b. Supporting Evidence")
T("Table 5.7: Budget, Box Office and Returns by Decade", [
    ["Decade", "No. of films", "Median budget (US$M)", "Total box office (US$bn)", "Median ROI", "Loss rate"],
    ["1960s", "56", "3.7", "2.6", "436.4%", "5.4%"], ["1970s", "93", "5.0", "6.7", "517.6%", "11.8%"],
    ["1980s", "253", "12.0", "18.1", "231.2%", "18.2%"], ["1990s", "689", "25.0", "68.4", "100.0%", "27.0%"],
    ["2000s", "1,682", "25.0", "167.6", "79.0%", "29.1%"], ["2010s (to 2016)", "1,081", "25.0", "151.4", "136.4%", "22.4%"]],
  [1.3, 0.9, 1.2, 1.3, 1.0, 0.9])
P("The 1920s to 1950s are left out of the table and the ROI line because each has fewer than 25 films; the only 1920s film, for "
  "example, has an ROI above 10,000%, which would distort the trend. The table shows that the fall in returns from the 1970s to "
  "the 2000s happened while the typical budget rose fivefold, from $5.0 million to $25.0 million, and that the recovery in the "
  "2010s happened while budgets stayed the same.")
S("4. Justification / Interpretation")
P("The pattern suggests that for several decades, the cost of making films grew faster than the money they brought back. Films "
  "became bigger and more expensive from the 1980s onwards, and more films competed for the same audiences, so the typical return "
  "fell and losses became more common. In the 2010s, the typical film earned more at the box office without a higher median "
  "budget, which points to growing worldwide audiences and the success of large franchise films. This matches the time-pattern "
  "view described in Section 2.7.2, which expected the dashboard to show how budgets and box office earnings shifted over the "
  "decades.")
P("Two cautions apply. First, all money values are nominal and not adjusted for inflation. As Souza et al. (2023) point out, "
  "price changes must be controlled for when comparing films from different years, so a $25 million budget in 1990 is not the "
  "same as $25 million in 2015, and part of the rise in budgets is simply inflation. Second, older films in the dataset are likely "
  "to be the well-known successes whose figures were recorded and remembered, so the very high returns of early decades are "
  "probably overstated. This is why the dashboard only shows decades with at least 25 films.")
S("5. Conclusion to the Research Question")
P("In conclusion, the typical film budget rose from a few million dollars to $25 million by the 1990s and has stayed there "
  "since. Returns fell from a peak of 517.6% in the 1970s to 79.0% in the 2000s, when losses were most common, and then recovered "
  "to 136.4% in the 2010s. For investors, the high returns of earlier decades are not a fair benchmark; the 1990s to 2010s, "
  "which make up 88.4% of the data, give a more realistic picture of what a film can be expected to return today. This answers "
  "analytical objective 5.")

# ============================================================ 5.7 Conclusion
H("5.7 Conclusion", 2)
H("5.7.1 Summary of Findings", 3)
P("This chapter used the MovieMetrics dashboard to answer five research questions about the box office performance and "
  "profitability of 3,907 movies. Together, the answers tell one story: in the film industry, earning the most is not the same "
  "as earning the best return, and the safest films are the ones that combine quality, proven talent and a budget that suits "
  "their audience.")
P("The genre analysis showed that Action brings in the most money in total, but Horror gives the best typical return. The "
  "budget analysis showed that about one in four films loses money, that films costing $20 million to $80 million are the most "
  "at risk, and that very large budgets lower the chance of a loss but raise the size of each loss. The quality analysis showed "
  "that well-rated and award-winning films lose money far less often, without spending more. The talent analysis showed that a "
  "small group of proven directors almost never loses money, while the highest-earning actors are not always the best "
  "investment. Finally, the trend analysis showed that returns fell as budgets grew until the 2000s, then recovered in the 2010s.")
H("5.7.2 Recommendations", 3)
P("Based on these findings, the following recommendations are made for the target audience of MovieMetrics. Studio executives "
  "and investors should judge projects by median ROI and loss rate as well as by expected revenue, because the genres and stars "
  "that earn the most in total are not always the most profitable. Producers with limited budgets should consider genres with "
  "high typical returns, such as Horror, and talent with strong returns on smaller films, and should be especially careful with "
  "budgets between $20 million and $80 million unless the project has strong talent or a clear audience. Studios planning very "
  "large films should remember that, although such films rarely fail, each failure is large, so these projects suit companies "
  "that can absorb a big loss.")
P("Because quality is so closely linked to profit, producers should invest in script development, casting and production "
  "quality rather than budget size alone, and marketing managers should make full use of strong reviews and award recognition. "
  "When choosing talent, directors with a high Director Box Office % and few loss-making films should be preferred, and the "
  "dashboard's drill-through can be used to find talent that performs well at the planned budget level. Finally, investors "
  "should use the 1990s to 2010s as their benchmark for expected returns rather than the much higher returns of earlier decades.")
H("5.7.3 Limitations and Future Work", 3)
P("The findings should be read with the limits of the dataset in mind. Money values are not adjusted for inflation, earnings "
  "do not include marketing and distribution costs, the dataset contains only films with recorded budget and box office "
  "figures, and a few genres and early decades contain very few films. The IMDb score and awards are only known after release, "
  "so the results describe associations rather than causes. Future work could adjust all values for inflation, add the number of "
  "IMDb votes and marketing spending, include films released after 2016, and use regression models to test which factors "
  "predict profit when the others are held constant.")
P("Table 5.8 summarises how each analytical objective was achieved and the main answer to each research question.")
T("Table 5.8: Summary of Objectives, Research Questions and Key Findings", [
    ["Objective", "Research question", "Key finding", "Main evidence"],
    ["1. Genres", "How do the 14 genres differ in revenue, earnings, median ROI and loss rate?",
     "Action earns the most in total ($108bn earnings); Horror gives the best typical return (229.2% median ROI); Drama loses most often (31.1%).", "Figures 5.1–5.3, Table 5.1"],
    ["2. Budget", "How much budget is safe, and how often do movies lose money?",
     "25.2% of films lose money; $20M–$80M is riskiest (28.0% loss, 78.3% ROI); above $80M is safest (8.6%) but each loss is larger.", "Figures 5.4–5.6, Tables 5.2–5.3"],
    ["3. Quality", "Do high IMDb scores or award wins make more money?",
     "Yes: High-rated films 220.5% vs Low 17.5% median ROI; award winners lose money 5.2% vs 27.8%, without bigger budgets.", "Figures 5.6–5.9, Table 5.4"],
    ["4. Talent", "Which directors and lead actors bring in the most revenue?",
     "Spielberg ($10.2bn) and Johnny Depp ($8.3bn) lead; top directors rarely lose money; top-earning actors are not the best ROI.", "Figures 5.10–5.12, Tables 5.5–5.6"],
    ["5. Trends", "How have budgets, box office and returns changed from 1929 to 2016?",
     "Median budget rose to $25M by the 1990s; median ROI fell from 517.6% (1970s) to 79.0% (2000s), then recovered to 136.4%.", "Figures 5.13–5.14, Table 5.7"]],
  [0.9, 1.7, 2.6, 1.3])

d.save(OUT)
print("saved", OUT)
