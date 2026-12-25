"""Объектное представление схемы."""

import sys

kicadnet = None

def init(scriptcontext):
    global kicadnet
    kicadnet = sys.modules["kicadnet" + scriptcontext.getDocument().RuntimeUID]


class Schematic():
    """Данные о схеме."""

    def __init__(self, netlistName):
        self.title = ""
        self.number = ""
        self.company = ""
        self.developer = ""
        self.verifier = ""
        self.approver = ""
        self.inspector = ""

        netlist = kicadnet.Netlist(netlistName)
        for sheet in netlist.items("sheet"):
            title_block = netlist.find("title_block", sheet)
            title_fields = {
                "title": "",
                "company": "",
                "number": "",
                "developer": "",
                "verifier": "",
                "approver": "",
                "inspector": ""
            }
            for item in title_block.items:
                if item.name == "title":
                    title_fields["title"] = item.text if item.text is not None else ""
                elif item.name == "company":
                    title_fields["company"] = item.text if item.text is not None else ""
                elif item.name == "comment":
                    if item.getText("number") == "1":
                        title_fields["number"] = item.getText("value")
                    elif item.getText("number") == "2":
                        title_fields["developer"] = item.getText("value")
                    elif item.getText("number") == "3":
                        title_fields["verifier"] = item.getText("value")
                    elif item.getText("number") == "4":
                        title_fields["approver"] = item.getText("value")
                    elif item.getText("number") == "6":
                        title_fields["inspector"] = item.getText("value")
            # Используются значения первого найденного листа с заполненной
            # основной надписью. Как правило, это первый (корневой) лист.
            if any(title_fields.values()):
                for field in title_fields.keys():
                    setattr(self, field, title_fields[field])
                break;
