"""Regression for explicit shared fields in AG chat. Synthetic data only."""
import io
import unittest
from unittest.mock import patch
from openpyxl import load_workbook, Workbook

from modules.assistant_dialog import advance, new_task, _shared_fields

ADDRESS = "999 Synthetic Road, Test Colony 110034"
CR = "TEST000000 / TEST AGENT / agent@example.invalid"
EMAIL = "testpassenger@example.invalid"
PHONE = "9876500000"
COMMAND = "Extract passport copies to Dolphin portal Excel; match detail and address pages by passport number."
COMMON = (f"address for all: {ADDRESS} cr for all : TEST000000 / TEST AGENT / "
          "[agent@example.invalid](mailto:agent@example.invalid) "
          f"email and phone for all: [{EMAIL}](mailto:{EMAIL}) //{PHONE}")


def excel(contact=False):
    book = Workbook()
    book.active.append(["Name","Passport No","Date of Birth","Gender","Mobile","Email"])
    book.active.append(["SYNTHETIC PERSON","ZA1234567","01/02/1990","M",
                        "8765400000" if contact else "", "own@example.invalid" if contact else ""])
    book.active.append(["SECOND SYNTHETIC","ZB1234567","03/04/1991","F","",""])
    out=io.BytesIO(); book.save(out)
    return [("synthetic.xlsx",out.getvalue())]


class CommonDefaults(unittest.TestCase):
    def setUp(self):
        self.state = new_task()
        self.patcher = patch('modules.assistant_dialog._model_route', side_effect=lambda command, deterministic: deterministic)
        self.patcher.start()
        self.addCleanup(self.patcher.stop)

    def test_inline_fields_split_and_no_confusion(self):
        fields, command = _shared_fields(COMMON+"\n\n"+COMMAND)
        self.assertEqual(command,COMMAND)
        self.assertEqual(fields,{"address_line_1":ADDRESS,"cr_reference":CR,"email":EMAIL,"mobile_number":PHONE})

    def test_full_command_and_workbook(self):
        result=advance(self.state,COMMON+"\n\n"+COMMAND,excel())
        rows=result["records"]
        self.assertEqual(len(rows),2)
        for col,value in {"address_line_1":ADDRESS,"cr_reference":CR,"pincode":"110034","email":EMAIL,"mobile_number":PHONE}.items():
            self.assertEqual(rows[col].tolist(),[value,value])
        self.assertFalse(result["issues"].issue.str.contains("Pasted text has no recognizable").any())
        wb=load_workbook(io.BytesIO(result["outputs"][0]["data"]))
        ws=wb["Sheet1"]
        self.assertEqual(ws.max_column,37)
        self.assertEqual(ws["P2"].value,EMAIL)
        self.assertEqual(str(ws["O2"].value),PHONE)
        self.assertEqual(ws["R2"].value,CR)
        self.assertEqual(ws["A2"].value,None)

    def test_real_contact_not_overwritten(self):
        result=advance(self.state,COMMON+"\n"+COMMAND,excel(True))
        self.assertEqual(result["records"].email.tolist(),["own@example.invalid",EMAIL])
        self.assertEqual(result["records"].mobile_number.tolist(),["8765400000",PHONE])

    def test_address_common_data_not_fake_passenger(self):
        result=advance(self.state,COMMON+"\n"+COMMAND+"\nName: SYNTHETIC HUMAN\nPassport No: ZZ1234567\nDOB: 01/01/1990\nGender: M")
        self.assertEqual(len(result["records"]),1)
        self.assertEqual(result["records"].iloc[0].email,EMAIL)

    def test_active_batch_contact_defaults_replace_placeholder(self):
        first=advance(self.state,COMMAND,excel())
        self.assertEqual(first["records"].email.tolist(),["na@na.com","na@na.com"])
        result=advance(self.state,f"Email for all: {EMAIL}\nMobile for all: {PHONE}")
        self.assertEqual(result["records"].email.tolist(),[EMAIL,EMAIL])
        self.assertEqual(result["records"].mobile_number.tolist(),[PHONE,PHONE])

    def test_shared_fields_can_arrive_before_command(self):
        advance(self.state,COMMON,excel())
        result=advance(self.state,COMMAND)
        self.assertEqual(result["records"].email.tolist(),[EMAIL,EMAIL])
        self.assertEqual(result["records"].address_line_1.tolist(),[ADDRESS,ADDRESS])

    def test_active_shared_address_derives_pin_and_location(self):
        advance(self.state,COMMAND,excel())
        result=advance(self.state,f"Address for all: {ADDRESS}")
        self.assertEqual(result["records"].pincode.tolist(),["110034","110034"])
        self.assertEqual(result["records"].state.tolist(),["DELHI","DELHI"])

    def test_conflicting_contacts_not_guessed(self):
        fields, text = _shared_fields("email and phone for all: a@example.invalid / b@example.invalid / 9876500000 / 8765400000\n"+COMMAND)
        self.assertEqual(fields,{})
        self.assertEqual(text,COMMAND)

    def test_shared_values_not_sent_to_model(self):
        with patch("modules.assistant_dialog._model_route",side_effect=lambda command,deterministic: deterministic) as model:
            advance(self.state,COMMON+"\n"+COMMAND,excel())
            self.assertEqual(model.call_args.args[0],COMMAND)

if __name__ == "__main__":
    unittest.main()
