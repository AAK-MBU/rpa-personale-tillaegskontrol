""" Helper functions """

import logging

import pyodbc

logger = logging.getLogger(__name__)


def build_dynamic_employee_sql(rules: list[dict]) -> tuple[str, list]:
    """
    Build SQL that returns:
      - Tjenestenummer
      - Stillingsbetegnelse
      - Overenskomst
      - Lønklasse
      - Afdeling
      - Comma-separated list of active tillæg
    """

    # Extract unique (overenskomst, loenklasse)
    unique_keys = list(set(
        (r["overenskomst"], r["loenklasse"])
        for r in rules
    ))

    # Build rule_sets CTE
    rule_rows = []
    params = []
    for ok, lk in unique_keys:
        rule_rows.append("SELECT ? AS Overenskomst, ? AS Lønklasse")
        params.extend([ok, lk])

    rule_sets_sql = " UNION ALL ".join(rule_rows)

    sql = f"""
        WITH rule_sets AS (
            {rule_sets_sql}
        ),
        unique_employments AS (
            SELECT DISTINCT
                a.Tjenestenummer,
                a.Stilling,
                a.Overenskomst,
                a.Lønklasse,
                a.Afdeling               -- 🔹 NEW
            FROM Personale.sd_magistrat.Ansættelse_mbu a
            INNER JOIN rule_sets r
                ON r.Overenskomst = a.Overenskomst
            AND r.Lønklasse     = a.Lønklasse
        )
        SELECT 
            ue.Tjenestenummer,
            ue.Stilling AS Stillingsbetegnelse,
            ue.Overenskomst,
            ue.Lønklasse,
            ue.Afdeling,              -- 🔹 NEW
            STRING_AGG(t.Tillægsnummer, ',') AS TillaegListe
        FROM unique_employments ue
        LEFT JOIN Personale.sd_magistrat.tillæg_mbu t
            ON t.Tjenestenummer = ue.Tjenestenummer
        AND t.Slutdato > GETDATE()
        GROUP BY 
            ue.Tjenestenummer,
            ue.Stilling,
            ue.Overenskomst,
            ue.Lønklasse,
            ue.Afdeling             -- 🔹 NEW
        ORDER BY
            ue.Tjenestenummer;
        """

    logger.info(f"\n\nprinting the full sql:\n\n{sql}\n\n")

    return sql, params


def get_items_from_query_with_params(
    connection_string,
    query: str,
    params: list | tuple
):
    """
    Executes a parameterized SQL query and returns rows as list of dicts.
    """

    result = []

    try:
        with pyodbc.connect(connection_string) as conn:
            with conn.cursor() as cursor:

                cursor.execute(query, params)

                rows = cursor.fetchall()

                columns = [column[0] for column in cursor.description]

                result = [
                    {
                        column: value.strip() if isinstance(value, str) else value
                        for column, value in zip(columns, row)
                    }
                    for row in rows
                ]

    except pyodbc.Error as e:
        logger.info(f"Database error: {str(e)}")
        logger.info(f"{connection_string}")
        raise

    except Exception as e:
        logger.info(f"Unexpected error: {str(e)}")
        raise

    return result or None
