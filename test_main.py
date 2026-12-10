import json
import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import pandas as pd
from openpyxl import Workbook, load_workbook

from main import (
    LIST_DEFINITIONS,
    TABLE_SCHEMAS,
    WORKSHEET_ORDER,
    analyze_workbook,
    build_api_sample,
    build_workbook,
    execute_extraction_code,
    load_source_dataframe,
    _normalize_extracted_tables,
    parse_context_rows,
    preview_workbook,
    request_transform,
    save_advice_report,
    validate_api_base_url,
    validate_extraction_code,
    validate_transform_code,
    _build_vba_module,
    _stream_generated_code,
)


def stream_chunks(*contents, finish_reason=None):
    return [
        SimpleNamespace(
            choices=[
                SimpleNamespace(
                    delta=SimpleNamespace(content=content),
                    finish_reason=finish_reason if index == len(contents) - 1 else None,
                )
            ]
        )
        for index, content in enumerate(contents)
    ]


def extraction_code(data=None):
    data = data or {}
    entries = []
    for key, schema in TABLE_SCHEMAS.items():
        rows = data.get(key, [])
        entries.append(
            f"        {key!r}: pd.DataFrame({rows!r}, "
            f"columns={schema['input_columns']!r}),"
        )
    return (
        "def extract_tables(df):\n"
        "    tables = {\n"
        + "\n".join(entries)
        + "\n    }\n"
        "    return tables"
    )


def example_tables():
    return {
        "Bedrijven": [
            {
                "Klantnummer": 10001,
                "Bedrijfsnaam": "Acme",
                "Rechtsvorm": "B.V.",
                "Type": "Teler",
                "Hoofdgewas": "Aardbei",
                "Status": "Actief",
                "Telefoon": "0228-123456",
                "E-mail algemeen": "info@example.test",
                "Plaats": "Enkhuizen",
                "Intern contact": "RH",
                "Gewijzigd door": "RH",
            }
        ],
        "Contactpersonen": [
            {
                "Klantnummer": 10001,
                "Hoofdcontact": "Ja",
                "Voornaam": "Ada",
                "Achternaam": "Lovelace",
                "Mobiel": "0612345678",
                "E-mail": "ada@example.test",
                "Nieuwsbrief (toestemming)": "Nee",
                "Status": "Actief",
            }
        ],
        "Contactmomenten": [
            {
                "Datum": "2026-11-17",
                "Klantnummer": 10001,
                "Contactpersoon": "Ada Lovelace",
                "Soort": "E-mail",
                "Medewerker": "RH",
                "Onderwerp / samenvatting": "Kennismaking",
                "Vervolgactie": "Terugbellen",
                "Actie vóór": "2026-11-20",
                "Afgerond": "Nee",
            }
        ],
        "Gewassen": [
            {
                "Klantnummer": 10001,
                "Gewas": "Aardbei",
                "Areaal (ha)": 2.5,
                "Teelt": "Glas",
            }
        ],
        "Activiteiten": [
            {
                "Klantnummer": 10001,
                "Soort": "Evenement",
                "Activiteit": "Voorjaarsbeurs",
                "Startdatum": "2026-03-01",
                "Rol": "Standhouder",
            }
        ],
        "Archief": [
            {
                "Klantnummer": 10001,
                "Bedrijfsnaam": "Acme",
                "Soort": "Vakblad/abonnement",
                "Activiteit": "Oud abonnement",
                "Jaar": 2021,
                "Rol": "Abonnee",
            }
        ],
    }


class TransformTests(unittest.TestCase):
    def test_load_source_dataframe_expands_headers_and_cleans_values(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "source.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.merge_cells("A1:B1")
            worksheet["A1"] = " Customer\xa0 Info "
            worksheet["A2"] = " Name "
            worksheet["B2"] = "Name"
            worksheet["C1"] = "Status"
            worksheet["C2"] = " Active "
            worksheet["E1"] = "Klantnummer"
            worksheet["F1"] = "Datum"
            worksheet["D3"] = "this column has no name"
            worksheet["A3"] = " Ada\xa0  Lovelace "
            worksheet["B3"] = "  duplicate   header "
            worksheet["C3"] = "  In\xa0 Progress "
            worksheet["E3"] = 12345
            worksheet["F3"] = datetime(2026, 11, 17)
            workbook.save(source)
            workbook.close()

            frame = load_source_dataframe(source)

        self.assertEqual(
            list(frame.columns),
            [
                "Customer Info - Name",
                "Customer Info - Name_2",
                "Status - Active",
                "Klantnummer",
                "Datum",
            ],
        )
        self.assertEqual(
            frame.iloc[0].tolist(),
            [
                "Ada Lovelace",
                "duplicate header",
                "In Progress",
                12345,
                datetime(2026, 11, 17),
            ],
        )
        self.assertTrue(pd.api.types.is_numeric_dtype(frame["Klantnummer"]))
        self.assertTrue(pd.api.types.is_datetime64_any_dtype(frame["Datum"]))

    def test_load_source_dataframe_uses_row_two_when_row_one_is_empty(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "single_header.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet["A2"] = "Naam"
            worksheet["B2"] = "Status"
            worksheet["A3"] = "Acme"
            worksheet["B3"] = "Actief"
            workbook.save(source)
            workbook.close()

            frame = load_source_dataframe(source)

        self.assertEqual(list(frame.columns), ["Naam", "Status"])
        self.assertEqual(frame.iloc[0].tolist(), ["Acme", "Actief"])

    def test_load_source_dataframe_uses_row_two_when_row_one_is_a_title(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "title_header.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet["A1"] = "Contactenlijst"
            worksheet["A2"] = "Naam"
            worksheet["B2"] = "Status"
            worksheet["A3"] = "Acme"
            worksheet["B3"] = "Actief"
            workbook.save(source)
            workbook.close()

            frame = load_source_dataframe(source)

        self.assertEqual(list(frame.columns), ["Naam", "Status"])
        self.assertEqual(frame.iloc[0].tolist(), ["Acme", "Actief"])

    def test_api_sample_contains_only_selected_nonempty_values(self):
        frame = pd.DataFrame({"name": ["Ada", "Lin", "Grace", "Private fourth row"]})
        sample = json.loads(build_api_sample(frame, 3))

        self.assertEqual(sample["columns"], ["name"])
        self.assertEqual(
            sample["first_rows_non_empty"],
            [{"name": "Ada"}, {"name": "Lin"}, {"name": "Grace"}],
        )
        self.assertEqual(sample["sparse_column_examples"], {})
        self.assertNotIn("Private fourth row", json.dumps(sample))

    def test_api_sample_includes_sparse_examples_within_size_limit(self):
        columns = [f"Event {index:03}" for index in range(244)]
        rows = [
            [None] * len(columns)
            for _ in range(8)
        ]
        for column_index in range(len(columns)):
            rows[3][column_index] = f"first marker value {column_index} " + "x" * 300
            rows[5][column_index] = f"middle marker value {column_index} " + "y" * 300
            rows[7][column_index] = f"last marker value {column_index} " + "z" * 300
        frame = pd.DataFrame(rows, columns=columns)

        sample_json = build_api_sample(frame, 3)
        sample = json.loads(sample_json)

        self.assertLess(len(sample_json), 20_000)
        self.assertEqual(sample["columns"], columns)
        examples = sample["sparse_column_examples"]["Event 000"]
        self.assertEqual(len(examples), 3)
        self.assertTrue(examples[0].startswith("first marker"))
        self.assertTrue(examples[1].startswith("middle marker"))
        self.assertTrue(examples[2].startswith("last marker"))

    def test_context_rows_must_be_between_zero_and_one_thousand(self):
        self.assertEqual(parse_context_rows("0"), 0)
        self.assertEqual(parse_context_rows("1000"), 1000)
        for value in ("-1", "1001", "three", "1.5"):
            with self.subTest(value=value):
                with self.assertRaises(ValueError):
                    parse_context_rows(value)

    def test_ollama_allows_loopback_http_but_not_remote_http(self):
        validate_api_base_url("http://localhost:11434/v1", "Ollama (lokaal)")
        validate_api_base_url("http://127.0.0.1:11434/v1", "Ollama (lokaal)")
        with self.assertRaises(ValueError):
            validate_api_base_url("http://example.com/v1", "Ollama (lokaal)")
        with self.assertRaises(ValueError):
            validate_api_base_url("http://localhost/v1", "OpenAI")

    def test_request_generates_only_compact_extraction_and_builds_workbook(self):
        code = extraction_code()
        frame = pd.DataFrame(
            {"bron": ["Ada", "Private second row", "Private third row"]}
        )
        with patch("main.OpenAI") as openai:
            openai.return_value.chat.completions.create.return_value = stream_chunks(code)
            workbook, returned_code = request_transform(
                frame,
                "Verwerk het bestand",
                "test-key",
                "https://api.example.com/v1",
                "test-model",
                context_rows=1,
            )

        request = openai.return_value.chat.completions.create.call_args.kwargs
        self.assertEqual(request["max_tokens"], 16000)
        self.assertEqual(request["top_p"], 1)
        self.assertEqual(returned_code, code)
        self.assertEqual(workbook.sheetnames, list(WORKSHEET_ORDER))
        self.assertEqual(
            openai.return_value.chat.completions.create.call_count, 1
        )
        system_message = request["messages"][0]["content"]
        user_message = request["messages"][1]["content"]
        self.assertIn("extract_tables(df)", system_message)
        self.assertIn("systeeminstructies", user_message)
        self.assertNotIn("Gebruikersinstructie", user_message)
        self.assertIn(
            "Schrijf geen `openpyxl`-code; vul uitsluitend de dictionary `tables`",
            system_message,
        )
        self.assertIn(
            "If the source has an existing client number column, keep those values as strings",
            system_message,
        )
        self.assertIn("Factuur 2014", system_message)
        self.assertIn("pre-normalized combinations", system_message)
        self.assertIn("pd.to_numeric(..., errors='coerce')", system_message)
        self.assertIn("'Voorletters contact'", system_message)
        self.assertIn("onderling te controleren", system_message)
        self.assertIn("Splits een slash-", system_message)
        self.assertIn("breid initialen niet uit", system_message)
        self.assertIn("bewaar de oorspronkelijke tekst bij 'Opmerkingen'", system_message)
        self.assertNotIn("Private second row", request["messages"][1]["content"])

    def test_request_uses_greedy_sampling_and_one_attempt_for_mistral(self):
        with patch("main.OpenAI") as openai:
            openai.return_value.chat.completions.create.return_value = stream_chunks(
                extraction_code()
            )
            request_transform(
                pd.DataFrame({"name": ["Acme"]}),
                "Maak tabellen",
                "test-key",
                "https://api.mistral.ai/v1",
                "mistral-large-latest",
                provider="Mistral EU",
            )

        request = openai.return_value.chat.completions.create.call_args.kwargs
        self.assertEqual(request["temperature"], 0)
        self.assertEqual(request["top_p"], 1)
        self.assertEqual(request["max_tokens"], 16000)
        self.assertEqual(openai.return_value.chat.completions.create.call_count, 1)

    def test_invalid_extraction_is_retried_with_error_feedback(self):
        invalid_code = "def helper(df):\n    return {}\n"
        valid_code = extraction_code()
        with patch("main.OpenAI") as openai:
            openai.return_value.chat.completions.create.side_effect = [
                stream_chunks(invalid_code),
                stream_chunks(valid_code),
            ]
            workbook, returned_code = request_transform(
                pd.DataFrame({"name": ["Acme"]}),
                "Maak tabellen",
                "test-key",
                "https://api.example.com/v1",
                "test-model",
            )

        self.assertEqual(returned_code, valid_code)
        self.assertEqual(workbook.sheetnames, list(WORKSHEET_ORDER))
        self.assertEqual(openai.return_value.chat.completions.create.call_count, 2)
        retry_messages = openai.return_value.chat.completions.create.call_args_list[1].kwargs[
            "messages"
        ]
        self.assertEqual(
            retry_messages[-2],
            {"role": "assistant", "content": invalid_code.strip()},
        )
        self.assertIn(
            "De AI moet uitsluitend de functie extract_tables(df)",
            retry_messages[-1]["content"],
        )
        self.assertIn("Fix ONLY the reported problem.", retry_messages[-1]["content"])

    def test_request_raises_last_error_after_all_retries(self):
        invalid_codes = [
            "def helper(df):\n    return {}\n",
            "import pandas as pd\ndef extract_tables(df):\n    return {}\n",
            "def extract_tables(df):\n    return open('blocked')\n",
        ]
        with patch("main.OpenAI") as openai:
            openai.return_value.chat.completions.create.side_effect = [
                stream_chunks(code) for code in invalid_codes
            ]
            with self.assertRaisesRegex(
                ValueError,
                "De AI-code bleef ongeldig na 3 pogingen: Niet-toegestane naam in code: open",
            ):
                request_transform(
                    pd.DataFrame({"name": ["Acme"]}),
                    "Maak tabellen",
                    "test-key",
                    "https://api.example.com/v1",
                    "test-model",
                )

        self.assertEqual(openai.return_value.chat.completions.create.call_count, 3)

    def test_stream_stops_and_closes_on_four_repeated_300_character_blocks(self):
        class TrackingStream:
            def __init__(self):
                self.consumed = 0
                self.closed = False

            def __iter__(self):
                for content in ("a" * 300,) * 4 + ("must not be consumed",):
                    self.consumed += 1
                    yield SimpleNamespace(
                        choices=[
                            SimpleNamespace(
                                delta=SimpleNamespace(content=content),
                                finish_reason=None,
                            )
                        ]
                    )

            def close(self):
                self.closed = True

        stream = TrackingStream()
        client = SimpleNamespace(
            chat=SimpleNamespace(
                completions=SimpleNamespace(create=lambda **_: stream)
            )
        )
        with self.assertRaisesRegex(ValueError, "herhalingslus"):
            _stream_generated_code(client, "test-model", [], "OpenAI")
        self.assertEqual(stream.consumed, 4)
        self.assertTrue(stream.closed)

    def test_truncated_stream_reports_clear_error(self):
        with patch("main.OpenAI") as openai:
            openai.return_value.chat.completions.create.return_value = stream_chunks(
                extraction_code(), finish_reason="length"
            )
            with self.assertRaisesRegex(ValueError, "afgekapt bij de limiet van 16000"):
                request_transform(
                    pd.DataFrame({"name": ["Acme"]}),
                    "Maak tabellen",
                    "",
                    "http://localhost:11434/v1",
                    "llama3.2",
                    provider="Ollama (lokaal)",
                )

    def test_stream_truncation_reports_the_configured_limit(self):
        stream = stream_chunks("partial", finish_reason="length")
        client = SimpleNamespace(
            chat=SimpleNamespace(
                completions=SimpleNamespace(create=lambda **_: stream)
            )
        )
        with self.assertRaisesRegex(ValueError, "limiet van 1234 uitvoertokens"):
            _stream_generated_code(
                client,
                "test-model",
                [],
                "OpenAI",
                max_tokens=1234,
            )

    def test_extraction_code_only_accepts_one_function_without_imports(self):
        self.assertEqual(
            validate_extraction_code(extraction_code())[0],
            extraction_code(),
        )
        for code in (
            "import pandas as pd\n" + extraction_code(),
            "def extract_tables(df):\n    return {}\nvalue = 1",
            "def make_tables(df):\n    return {}",
            "def helper(df):\n    return {}\ndef extract_tables(df):\n    return {}",
            "def extract_tables(df):\n    return Workbook()",
        ):
            with self.subTest(code=code):
                with self.assertRaises(ValueError):
                    validate_extraction_code(code)

    def test_extraction_validator_allows_try_except_and_nested_helpers(self):
        code = """
def extract_tables(df):
    def normalize(value):
        try:
            return str(value)
        except ValueError as error:
            return ""
    return {"value": normalize(df)}
"""
        self.assertEqual(validate_extraction_code(code)[0], code)
        blocked_exception_name = """
def extract_tables(df):
    try:
        return {}
    except Exception as open:
        return {}
"""
        with self.assertRaisesRegex(ValueError, "uitzonderingsnaam"):
            validate_extraction_code(blocked_exception_name)

    def test_extraction_executes_and_normalizes_the_six_dataframes(self):
        code = """
def extract_tables(df):
    tables = {
        "Bedrijven": pd.DataFrame({"Klantnummer": [10001], "Bedrijfsnaam": [df.iloc[0, 0]]}),
        "Contactpersonen": pd.DataFrame(),
        "Contactmomenten": pd.DataFrame(),
        "Gewassen": pd.DataFrame(),
        "Activiteiten": pd.DataFrame(),
        "Archief": pd.DataFrame(),
    }
    return tables
"""
        tables = execute_extraction_code(pd.DataFrame({"Bron\xa0 naam": ["Acme"]}), code)

        self.assertEqual(set(tables), set(TABLE_SCHEMAS))
        self.assertEqual(
            list(tables["Bedrijven"].columns),
            TABLE_SCHEMAS["Bedrijven"]["input_columns"],
        )
        self.assertEqual(tables["Bedrijven"].loc[0, "Bedrijfsnaam"], "Acme")
        self.assertEqual(tables["Bedrijven"].loc[0, "Klantnummer"], 10001)
        self.assertTrue(tables["Contactpersonen"].empty)

    def test_extraction_runtime_error_includes_ai_line(self):
        code = (
            "def extract_tables(df):\n"
            "    result = 1 / 0\n"
            "    return {}\n"
        )
        with self.assertRaisesRegex(ValueError, r"regel 2 .*result = 1 / 0"):
            execute_extraction_code(pd.DataFrame(), code)

    def test_extraction_fills_missing_selected_columns_without_key_error(self):
        code = """
def extract_tables(df):
    contactmomenten_data = df[["Datum"]]
    contactmomenten_cols = [
        "Datum", "Klantnummer", "Contactpersoon", "Soort", "Medewerker",
        "Onderwerp / samenvatting", "Vervolgactie", "Actie vóór", "Afgerond"
    ]
    return {
        "Bedrijven": pd.DataFrame(),
        "Contactpersonen": pd.DataFrame(),
        "Contactmomenten": contactmomenten_data[contactmomenten_cols],
        "Gewassen": pd.DataFrame(),
        "Activiteiten": pd.DataFrame(),
        "Archief": pd.DataFrame(),
    }
"""
        tables = execute_extraction_code(
            pd.DataFrame({"Datum": ["2026-11-24"]}),
            code,
        )

        self.assertEqual(
            list(tables["Contactmomenten"].columns),
            TABLE_SCHEMAS["Contactmomenten"]["input_columns"],
        )
        self.assertTrue(tables["Contactmomenten"]["Klantnummer"].isna().all())

    def test_extraction_coalesces_duplicate_output_columns(self):
        duplicate_frame = pd.DataFrame(
            [
                ["2026-11-24", "10001", "Eerste onderwerp", "Tweede onderwerp"],
            ],
            columns=[
                "Datum",
                "Klantnummer",
                "Onderwerp / samenvatting",
                "Onderwerp / samenvatting",
            ],
        )
        tables = {key: pd.DataFrame() for key in TABLE_SCHEMAS}
        tables["Contactmomenten"] = duplicate_frame

        normalized = _normalize_extracted_tables(tables)

        self.assertEqual(
            list(normalized["Contactmomenten"].columns),
            TABLE_SCHEMAS["Contactmomenten"]["input_columns"],
        )
        self.assertEqual(
            normalized["Contactmomenten"].loc[0, "Onderwerp / samenvatting"],
            "Eerste onderwerp",
        )

    def test_build_workbook_has_exact_order_tables_formulas_and_styles(self):
        workbook = build_workbook(
            {
                key: pd.DataFrame(rows, columns=schema["input_columns"])
                for key, schema in TABLE_SCHEMAS.items()
                for rows in [example_tables()[key]]
            }
        )

        self.assertEqual(workbook.sheetnames, list(WORKSHEET_ORDER))
        for key, schema in TABLE_SCHEMAS.items():
            sheet = workbook[key]
            self.assertEqual(
                [cell.value for cell in sheet[1]],
                schema["columns"],
            )
            self.assertEqual(
                sheet.tables[schema["name"]].tableStyleInfo.name,
                schema["style"],
            )
        self.assertEqual(workbook["Bedrijven"]["A2"].value, 10001)
        self.assertEqual(workbook["Bedrijven"]["B2"].value, "Acme")
        self.assertEqual(
            workbook["Bedrijven"]["V2"].value,
            "=COUNTIF(tblContactpersonen[Klantnummer],tblBedrijven[[#This Row],[Klantnummer]])",
        )
        self.assertIn("SUMPRODUCT(MAX(", workbook["Bedrijven"]["W2"].value)
        self.assertEqual(
            workbook["Contactpersonen"]["B2"].value,
            '=IFERROR(INDEX(tblBedrijven[Bedrijfsnaam],MATCH(tblContactpersonen[[#This Row],[Klantnummer]],tblBedrijven[Klantnummer],0)),"onbekend klantnummer")',
        )
        self.assertIn("HYPERLINK", workbook["Contactpersonen"]["O2"].value)
        self.assertIn("tblContact[[#This Row],[Klantnummer]]", workbook["Contactmomenten"]["C2"].value)
        self.assertIn("HYPERLINK", workbook["Contactmomenten"]["K2"].value)
        self.assertIn("tblGewassen[[#This Row],[Klantnummer]]", workbook["Gewassen"]["B2"].value)
        self.assertIn("tblActiviteiten[[#This Row],[Klantnummer]]", workbook["Activiteiten"]["B2"].value)
        self.assertIn("HYPERLINK", workbook["Activiteiten"]["I2"].value)
        self.assertEqual(workbook["Snel overzicht"].freeze_panes, "B2")
        self.assertEqual(workbook["Zoeken"].freeze_panes, "B7")
        self.assertEqual(workbook["Snel overzicht"]["A2"].value[:9], "=IFERROR(")
        self.assertEqual(workbook["Zoeken"]["B3"].value, "Enkhuizen")
        self.assertEqual(workbook["Zoeken"]["B3"].fill.fgColor.rgb, "FFFFF2CC")
        self.assertTrue(workbook["Bedrijven"]["V2"].fill.fgColor.rgb.endswith("EDEDED"))
        self.assertTrue(workbook["Zoeken"]["A7"].fill.fgColor.rgb.endswith("EDEDED"))
        self.assertIn("Acme", preview_workbook(workbook))

    def test_input_forms_have_fields_validations_and_storage_links(self):
        workbook = build_workbook(
            {
                key: pd.DataFrame(columns=schema["input_columns"])
                for key, schema in TABLE_SCHEMAS.items()
            }
        )

        company_form = workbook["Voeg een nieuw bedrijf toe"]
        company_labels = [
            company_form.cell(row=row, column=1).value
            for row in range(5, 5 + len(TABLE_SCHEMAS["Bedrijven"]["input_columns"]))
        ]
        self.assertEqual(company_labels, TABLE_SCHEMAS["Bedrijven"]["input_columns"])
        self.assertEqual(
            company_form.cell(row=5 + company_labels.index("Type"), column=2)
            .value,
            None,
        )
        self.assertTrue(
            any(
                validation.formula1 == "=lijst_Type"
                for validation in company_form.data_validations.dataValidation
            )
        )
        self.assertIn("Bedrijven", company_form["A28"].value)

        contact_form = workbook["Registreer contactmoment"]
        self.assertEqual(
            contact_form["A5"].value,
            TABLE_SCHEMAS["Contactmomenten"]["input_columns"][0],
        )
        self.assertTrue(
            any(
                validation.formula1 == "=lijst_Contactsoort"
                for validation in contact_form.data_validations.dataValidation
            )
        )
        self.assertIn("Contactmomenten", contact_form["A15"].value)

    def test_vba_module_maps_form_fields_to_storage_tables(self):
        macro = _build_vba_module()

        self.assertIn("Public Sub VoegNieuwBedrijfToe()", macro)
        self.assertIn("Public Sub RegistreerContactmoment()", macro)
        self.assertIn('ListObjects("tblBedrijven")', macro)
        self.assertIn('ListObjects("tblContact")', macro)
        for column in TABLE_SCHEMAS["Bedrijven"]["input_columns"]:
            self.assertIn(f'ListColumns("{column}")', macro)
        for column in TABLE_SCHEMAS["Contactmomenten"]["input_columns"]:
            self.assertIn(f'ListColumns("{column}")', macro)
        self.assertIn('Range("B5:B26").ClearContents', macro)
        self.assertIn('Range("B5:B13").ClearContents', macro)

    def test_empty_contact_table_has_formula_preview_row_and_workbook_saves(self):
        tables = {
            key: pd.DataFrame(columns=schema["input_columns"])
            for key, schema in TABLE_SCHEMAS.items()
        }
        workbook = build_workbook(tables)
        contact_sheet = workbook["Contactmomenten"]

        self.assertEqual(contact_sheet.tables["tblContact"].ref, "A1:K2")
        self.assertTrue(contact_sheet["C2"].value.startswith("="))
        self.assertTrue(contact_sheet["K2"].value.startswith("="))
        with tempfile.TemporaryDirectory() as temp_dir:
            destination = Path(temp_dir) / "excel20.xlsx"
            workbook.save(destination)
            saved = load_workbook(destination)

        self.assertEqual(saved.sheetnames, list(WORKSHEET_ORDER))
        self.assertEqual(saved["Contactmomenten"].tables["tblContact"].ref, "A1:K2")
        self.assertEqual(len(saved.defined_names), 15)

    def test_named_lists_validations_and_conditional_formats_are_complete(self):
        workbook = build_workbook(
            {
                key: pd.DataFrame(columns=schema["input_columns"])
                for key, schema in TABLE_SCHEMAS.items()
            }
        )
        self.assertEqual(len(LIST_DEFINITIONS), 15)
        self.assertEqual(len(workbook.defined_names), 15)
        for column, (name, (header, values)) in enumerate(
            LIST_DEFINITIONS.items(), start=1
        ):
            sheet = workbook["Lijsten"]
            self.assertEqual(sheet.cell(row=1, column=column).value, header)
            self.assertEqual(
                [sheet.cell(row=row, column=column).value for row in range(2, 2 + len(values))],
                list(values),
            )
            self.assertIsNotNone(workbook.defined_names.get(name))
        companies = workbook["Bedrijven"]
        self.assertEqual(
            [validation.formula1 for validation in companies.data_validations.dataValidation],
            [
                "=lijst_Rechtsvorm",
                "=lijst_Type",
                "=lijst_Gewas",
                "=lijst_Status",
                "=lijst_Land",
                "=lijst_LTO",
                "=lijst_Intern",
                "=lijst_Verzendwijze",
                "=lijst_Intern",
            ],
        )
        email_validations = workbook["Contactpersonen"].data_validations.dataValidation
        self.assertTrue(any("SEARCH" in validation.formula1 for validation in email_validations))
        self.assertEqual(len(workbook["Bedrijven"].conditional_formatting), 1)
        self.assertEqual(
            sum(
                len(workbook["Contactmomenten"].conditional_formatting[key])
                for key in workbook["Contactmomenten"].conditional_formatting
            ),
            2,
        )
        self.assertEqual(
            sum(
                len(workbook["Zoeken"].conditional_formatting[key])
                for key in workbook["Zoeken"].conditional_formatting
            ),
            2,
        )

    def test_key_dashboard_and_search_formulas_are_present(self):
        workbook = build_workbook(
            {
                key: pd.DataFrame(columns=schema["input_columns"])
                for key, schema in TABLE_SCHEMAS.items()
            }
        )
        search = workbook["Zoeken"]
        self.assertIn("ROWS(tblContact[Datum])", search["A4"].value)
        self.assertIn("MATCH(1,'Snel overzicht'!$J$2:$J$3001", search["N7"].value)
        self.assertIn("INDEX(tblContact[Onderwerp / samenvatting]", search["I7"].value)
        self.assertIn("HYPERLINK", search["L7"].value)
        self.assertIn("tblBedrijven[Klantnummer]", workbook["Snel overzicht"]["I2"].value)
        self.assertIn("COUNTIF(tblBedrijven[Status]", workbook["Cijfers"]["B4"].value)
        self.assertIn("COUNTIFS(tblContact[Afgerond]", workbook["Cijfers"]["B32"].value)

    def test_validator_still_rejects_untrusted_code_constructs(self):
        for code in (
            "import os",
            "from pathlib import Path",
            "open('secret.xlsx')",
            "os.system('whoami')",
            "eval('1 + 1')",
            "exec('pass')",
            "df = df.__class__",
        ):
            with self.subTest(code=code):
                with self.assertRaises(ValueError):
                    validate_transform_code(code)

        valid = (
            "def transform(df):\n"
            "    try:\n"
            "        return pd.to_numeric(df.iloc[:, 0], errors='coerce')\n"
            "    except Exception:\n"
            "        return df\n"
        )
        self.assertEqual(validate_transform_code(valid), valid)


class WorkbookAnalysisTests(unittest.TestCase):
    def test_analysis_reports_issues_and_saves_a_separate_advice_report(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "source.xlsx"
            report_path = Path(temp_dir) / "advice.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "Relaties"
            worksheet.append(["Naam", "E-mail", "Startdatum", "Status"])
            worksheet.append(["Acme", "geen-adres", "niet bekend", None])
            worksheet.append(["Acme", "geen-adres", "niet bekend", None])
            worksheet.append(["Voorbeeld", "info@example.test", "03-12-2026", "Actief"])
            worksheet["D5"] = "#REF!"
            worksheet["B6"] = '=IF(TRUE,"geen-adres","")'
            workbook.create_sheet("Leeg")
            workbook.save(source)
            workbook.close()
            original_bytes = source.read_bytes()

            findings, summary = analyze_workbook(source)
            checks = {finding["Controle"] for finding in findings}

            self.assertTrue(
                {
                    "Lege waarden",
                    "E-mailadres",
                    "Datumformaat",
                    "Dubbele rijen",
                    "Excel-foutwaarde",
                    "Leeg werkblad",
                }.issubset(checks)
            )
            email_finding = next(
                finding for finding in findings if finding["Controle"] == "E-mailadres"
            )
            self.assertIn("2 waarde(n)", email_finding["Bevinding"])
            self.assertEqual(source.read_bytes(), original_bytes)
            self.assertEqual(summary[0]["Rijen"], 5)

            save_advice_report(report_path, source, findings, summary)
            report = load_workbook(report_path, data_only=True)
            self.assertEqual(report.sheetnames, ["Adviesrapport", "Werkbladen"])
            self.assertEqual(report["Adviesrapport"]["A4"].value, "Blad")
            self.assertEqual(report["Adviesrapport"].max_row, len(findings) + 4)
            self.assertEqual(report["Werkbladen"]["A2"].value, "Relaties")
            report.close()


if __name__ == "__main__":
    unittest.main()
