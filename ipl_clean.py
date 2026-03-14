# IPL Data Cleaning & Preparation
# Microsoft Elevate Power BI Capstone

import pandas as pd


def load_data():
    print("Loading datasets...")

    matches = pd.read_csv("matches.csv")
    deliveries = pd.read_csv("deliveries.csv")

    print("Matches rows:", len(matches))
    print("Deliveries rows:", len(deliveries))

    return matches, deliveries


def clean_matches(matches):

    print("\nCleaning matches dataset")

    # remove duplicates
    matches = matches.drop_duplicates()

    # strip spaces
    matches = matches.apply(lambda x: x.str.strip() if x.dtype == "object" else x)

    # handle missing values
    matches["city"] = matches["city"].fillna("Unknown")
    matches["player_of_match"] = matches["player_of_match"].fillna("Unknown")

    if "result_margin" in matches.columns:
        matches["result_margin"] = matches["result_margin"].fillna(0)

    # standardize teams
    team_fix = {
        "Delhi Daredevils": "Delhi Capitals",
        "Kings XI Punjab": "Punjab Kings",
        "Deccan Chargers": "Sunrisers Hyderabad",
        "Pune Warriors": "Rising Pune Supergiant",
        "Rising Pune Supergiants": "Rising Pune Supergiant",
        "Royal Challengers Bangalore": "Royal Challengers Bengaluru"
    }

    for col in ["team1", "team2", "winner", "toss_winner"]:
        matches[col] = matches[col].replace(team_fix)

    # standardize venues
    venue_fix = {
        "Feroz Shah Kotla": "Arun Jaitley Stadium",
        "Arun Jaitley Stadium, Delhi": "Arun Jaitley Stadium",
        "Wankhede Stadium, Mumbai": "Wankhede Stadium",
        "MA Chidambaram Stadium, Chepauk, Chennai": "MA Chidambaram Stadium",
        "Rajiv Gandhi International Stadium, Uppal": "Rajiv Gandhi International Stadium",
        "M Chinnaswamy Stadium, Bengaluru": "M Chinnaswamy Stadium",
        "Punjab Cricket Association Stadium, Mohali": "Punjab Cricket Association Stadium"
    }

    matches["venue"] = matches["venue"].replace(venue_fix)

    # standardize cities
    city_fix = {
        "Bangalore": "Bengaluru"
    }

    matches["city"] = matches["city"].replace(city_fix)

    # win type
    matches["win_type"] = matches["result"].replace({
        "runs": "Runs",
        "wickets": "Wickets"
    })

    # toss winner also match winner
    matches["toss_match_win"] = matches["toss_winner"] == matches["winner"]
    matches["toss_match_win"] = matches["toss_match_win"].map({True: "Yes", False: "No"})

    print("Matches cleaned")

    return matches


def clean_deliveries(deliveries):

    print("\nCleaning deliveries dataset")

    # remove duplicates
    deliveries = deliveries.drop_duplicates()

    # strip spaces
    deliveries = deliveries.apply(lambda x: x.str.strip() if x.dtype == "object" else x)

    # fill missing values
    deliveries = deliveries.fillna(0)

    # ensure numeric columns
    deliveries["total_runs"] = pd.to_numeric(deliveries["total_runs"], errors="coerce")
    deliveries["batsman_runs"] = pd.to_numeric(deliveries["batsman_runs"], errors="coerce")

    print("Deliveries cleaned")

    return deliveries


def create_tables(matches, deliveries):

    print("\nCreating analysis tables")

    # TEAM PERFORMANCE
    team_wins = matches["winner"].value_counts().reset_index()
    team_wins.columns = ["team", "wins"]

    team_matches = pd.concat([matches["team1"], matches["team2"]]).value_counts().reset_index()
    team_matches.columns = ["team", "total_matches"]

    team_perf = team_wins.merge(team_matches, on="team")

    team_perf["win_rate"] = (team_perf["wins"] / team_perf["total_matches"] * 100).round(2)

    team_perf = team_perf.sort_values("wins", ascending=False)


    # BATSMAN STATS
    bat_stats = deliveries.groupby("batter").agg(
        total_runs=("batsman_runs", "sum"),
        balls_faced=("ball", "count"),
        fours=("batsman_runs", lambda x: (x == 4).sum()),
        sixes=("batsman_runs", lambda x: (x == 6).sum())
    ).reset_index()

    bat_stats["strike_rate"] = (bat_stats["total_runs"] / bat_stats["balls_faced"] * 100).round(2)

    innings = deliveries.groupby(["match_id", "batter"])["batsman_runs"].sum().reset_index()
    innings_count = innings.groupby("batter")["match_id"].count().reset_index()

    innings_count.columns = ["batter", "innings"]

    bat_stats = bat_stats.merge(innings_count, on="batter")

    bat_stats["avg"] = (bat_stats["total_runs"] / bat_stats["innings"]).round(2)

    top_batsmen = bat_stats[bat_stats["innings"] >= 20]
    top_batsmen = top_batsmen.sort_values("total_runs", ascending=False).head(30)


    # BOWLER STATS
    bowler_stats = deliveries.groupby("bowler").agg(
        runs_conceded=("total_runs", "sum"),
        balls_bowled=("ball", "count"),
        wickets=("player_dismissed", lambda x: (x != 0).sum())
    ).reset_index()

    bowler_stats["overs"] = (bowler_stats["balls_bowled"] / 6).round(1)

    bowler_stats["economy"] = (bowler_stats["runs_conceded"] / bowler_stats["overs"]).round(2)

    bowler_stats = bowler_stats[bowler_stats["overs"] >= 20]
    bowler_stats = bowler_stats.sort_values("wickets", ascending=False).head(30)


    # SEASON SUMMARY
    season_stats = matches.groupby("season").agg(
        total_matches=("id", "count")
    ).reset_index()

    season_runs = deliveries.merge(matches[["id", "season"]], left_on="match_id", right_on="id")

    season_runs = season_runs.groupby("season")["total_runs"].sum().reset_index()

    season_runs.columns = ["season", "total_runs"]

    season_stats = season_stats.merge(season_runs)

    season_stats["avg_runs_per_match"] = (season_stats["total_runs"] / season_stats["total_matches"]).round(0)


    # VENUE ANALYSIS
    venue_stats = matches.groupby("venue").agg(
        matches_hosted=("id", "count"),
        city=("city", "first")
    ).reset_index()

    venue_stats = venue_stats.sort_values("matches_hosted", ascending=False).head(20)


    # TOSS ANALYSIS
    toss_stats = matches.groupby(["toss_decision", "toss_match_win"]).size().reset_index(name="count")


    # PLAYER OF MATCH
    potm = matches["player_of_match"].value_counts().reset_index()

    potm.columns = ["player", "awards"]

    potm = potm.head(20)

    return team_perf, top_batsmen, bowler_stats, season_stats, venue_stats, toss_stats, potm


def export_data(matches, deliveries, tables):

    print("\nExporting Excel dataset")

    output_file = "ipl_final_cleaned.xlsx"

    team_perf, top_batsmen, bowler_stats, season_stats, venue_stats, toss_stats, potm = tables

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:

        matches.to_excel(writer, sheet_name="Matches", index=False)
        deliveries.to_excel(writer, sheet_name="Deliveries", index=False)

        team_perf.to_excel(writer, sheet_name="Team_Performance", index=False)
        top_batsmen.to_excel(writer, sheet_name="Batsman_Stats", index=False)
        bowler_stats.to_excel(writer, sheet_name="Bowler_Stats", index=False)

        season_stats.to_excel(writer, sheet_name="Season_Summary", index=False)
        venue_stats.to_excel(writer, sheet_name="Venue_Analysis", index=False)

        toss_stats.to_excel(writer, sheet_name="Toss_Analysis", index=False)
        potm.to_excel(writer, sheet_name="Player_of_Match", index=False)

    print("Excel dataset created:", output_file)


def main():

    matches, deliveries = load_data()

    matches = clean_matches(matches)
    deliveries = clean_deliveries(deliveries)

    tables = create_tables(matches, deliveries)

    export_data(matches, deliveries, tables)

    print("\nData preparation finished successfully")


if __name__ == "__main__":
    main()