import comtypes.client
import os

def convert_ppt_to_pdf(input_path, output_path):
    powerpoint = comtypes.client.CreateObject("Powerpoint.Application")
    powerpoint.Visible = 1

    input_path = os.path.abspath(input_path)
    output_path = os.path.abspath(output_path)

    deck = powerpoint.Presentations.Open(input_path)
    deck.SaveAs(output_path, 32)
    deck.Close()
    powerpoint.Quit()
convert_ppt_to_pdf(
    r"C:\Users\vemul\Documents\Task\input.pptx",        
    r"C:\Users\vemul\Documents\Task\output.pdf"         
)


