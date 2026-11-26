import json
import os
import sqlite3
import tempfile
import unittest
from unittest.mock import patch

from ai_agent import (
    OLLAMA_URL,
    build_records_context,
    execute_search_query,
    generate_report,
    generate_search_sql,
    get_search_schema,
    search_database,
)


class AiAgentTests(unittest.TestCase):
    def setUp(self):
        self.connection = sqlite3.connect(":memory:")
        self.connection.execute(
            "CREATE TABLE records (id INTEGER, lisnyctvo TEXT, "
            "razom_likvid INTEGER, attached_pdf BLOB)"
        )
        self.connection.execute(
            "CREATE TABLE akty_zagotivli (id INTEGER, record_id INTEGER, "
            "dogovir TEXT, FOREIGN KEY(record_id) REFERENCES records(id))"
        )

    def tearDown(self):
        self.connection.close()

    def test_build_context_includes_records_and_excludes_attachments(self):
        self.connection.execute(
            "INSERT INTO records VALUES (1, 'Лісництво', 25, ?)",
            (b"secret attachment",),
        )

        context = json.loads(build_records_context(self.connection))

        self.assertEqual(context["кількість записів"], 1)
        self.assertEqual(context["поля"], ["id", "lisnyctvo", "razom_likvid"])
        self.assertEqual(context["записи"][0][0], 1)
        self.assertEqual(context["записи"][0][1], "Лісництво")
        self.assertEqual(context["записи"][0][2], 25)
        self.assertNotIn("secret attachment", json.dumps(context))

    def test_build_context_rejects_empty_table(self):
        with self.assertRaisesRegex(ValueError, "немає записів"):
            build_records_context(self.connection)

    def test_generate_report_validates_user_request_before_network_call(self):
        with self.assertRaisesRegex(ValueError, "Вкажіть"):
            generate_report("", "[]")

    def test_generate_report_requires_model(self):
        with self.assertRaisesRegex(ValueError, "назву встановленої моделі"):
            generate_report("Загальний звіт", "[]", model=" ")

    @patch("ai_agent.urlopen")
    def test_generate_report_uses_local_ollama_and_returns_its_report(self, urlopen):
        response = urlopen.return_value.__enter__.return_value
        response.read.return_value = json.dumps(
            {"response": "Звіт сформовано."}
        ).encode("utf-8")

        report = generate_report("Загальний звіт", "[]", model="llama3.2")

        self.assertEqual(report, "Звіт сформовано.")
        self.assertEqual(urlopen.call_args.args[0].full_url, OLLAMA_URL)

    def test_schema_includes_all_tables_and_relationships_but_marks_blobs(self):
        schema, readable_columns = get_search_schema(self.connection)

        self.assertEqual(
            {table["name"] for table in schema},
            {"records", "akty_zagotivli"},
        )
        self.assertIn("attached_pdf", schema[1]["binary_columns"])
        self.assertNotIn("attached_pdf", readable_columns["records"])
        relations = next(
            table["foreign_keys"]
            for table in schema if table["name"] == "akty_zagotivli"
        )
        self.assertEqual(relations[0]["references_table"], "records")

    def test_search_query_reads_multiple_tables_and_returns_rows(self):
        self.connection.execute(
            "INSERT INTO records VALUES (1, 'Лісництво', 25, NULL)"
        )
        self.connection.execute(
            "INSERT INTO akty_zagotivli VALUES (7, 1, 'Договір-1')"
        )
        _, readable_columns = get_search_schema(self.connection)

        columns, rows, has_more = execute_search_query(
            self.connection,
            "SELECT records.id, akty_zagotivli.dogovir "
            "FROM records JOIN akty_zagotivli "
            "ON records.id = akty_zagotivli.record_id "
            "WHERE akty_zagotivli.dogovir LIKE 'Дог%'",
            readable_columns,
        )

        self.assertEqual(columns, ["id", "dogovir"])
        self.assertEqual(rows, [("1", "Договір-1")])
        self.assertFalse(has_more)

    def test_search_query_cannot_modify_database_or_read_blobs(self):
        _, readable_columns = get_search_schema(self.connection)

        with self.assertRaises(ValueError):
            execute_search_query(
                self.connection,
                "DELETE FROM records",
                readable_columns,
            )
        with self.assertRaises(RuntimeError):
            execute_search_query(
                self.connection,
                "SELECT attached_pdf FROM records",
                readable_columns,
            )

    @patch("ai_agent._call_ollama", return_value='{"sql":"SELECT id FROM records"}')
    def test_generate_search_sql_returns_only_sql_from_model_response(self, ollama):
        schema, _ = get_search_schema(self.connection)

        sql = generate_search_sql("Знайди всі записи", schema, "llama3.2")

        self.assertEqual(sql, "SELECT id FROM records")
        self.assertEqual(ollama.call_args.args[1], "llama3.2")
        self.assertEqual(ollama.call_args.kwargs["response_format"], "json")

    @patch("ai_agent.generate_search_sql", return_value="SELECT id FROM records")
    def test_search_database_uses_read_only_file_connection(self, _generate_sql):
        with tempfile.TemporaryDirectory() as temp_dir:
            database_path = os.path.join(temp_dir, "records.db")
            connection = sqlite3.connect(database_path)
            connection.execute("CREATE TABLE records (id INTEGER, name TEXT)")
            connection.execute("INSERT INTO records VALUES (1, 'test')")
            connection.commit()
            connection.close()

            result = search_database(database_path, "find records")

            self.assertEqual(result["columns"], ["id"])
            self.assertEqual(result["rows"], [("1",)])
            self.assertFalse(result["has_more"])


if __name__ == "__main__":
    unittest.main()
