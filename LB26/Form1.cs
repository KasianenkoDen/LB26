using System;
using System.Drawing;
using System.Windows.Forms;
using System.IO;
using Word = Microsoft.Office.Interop.Word;

public class MainForm : Form
{
    private TextBox txtSurname;
    private TextBox txtName;
    private TextBox txtPhone;
    private TextBox txtEmail;
    private TextBox txtExperience;
    private TextBox txtEducation;

    private Label lblSurname;
    private Label lblName;
    private Label lblPhone;
    private Label lblEmail;
    private Label lblExperience;
    private Label lblEducation;

    private Button btnGenerate;
    private Button btnCreateTemplate;

    private string templatePath = @"C:\Database\resume.dotx";

    private Word.Application wordApp;
    private Word.Document wordDoc;

    public MainForm()
    {
        this.Text = "Генератор резюме";
        this.Size = new Size(500, 500);
        this.FormClosed += MainForm_FormClosed;

        lblSurname = new Label();
        lblSurname.Text = "Прізвище:";
        lblSurname.Location = new Point(20, 20);

        txtSurname = new TextBox();
        txtSurname.Location = new Point(150, 20);
        txtSurname.Width = 300;

        lblName = new Label();
        lblName.Text = "Ім'я:";
        lblName.Location = new Point(20, 60);

        txtName = new TextBox();
        txtName.Location = new Point(150, 60);
        txtName.Width = 300;

        lblPhone = new Label();
        lblPhone.Text = "Телефон:";
        lblPhone.Location = new Point(20, 100);

        txtPhone = new TextBox();
        txtPhone.Location = new Point(150, 100);
        txtPhone.Width = 300;

        lblEmail = new Label();
        lblEmail.Text = "E-mail:";
        lblEmail.Location = new Point(20, 140);

        txtEmail = new TextBox();
        txtEmail.Location = new Point(150, 140);
        txtEmail.Width = 300;

        lblExperience = new Label();
        lblExperience.Text = "Досвід роботи:";
        lblExperience.Location = new Point(20, 180);

        txtExperience = new TextBox();
        txtExperience.Location = new Point(150, 180);
        txtExperience.Width = 300;
        txtExperience.Height = 60;
        txtExperience.Multiline = true;

        lblEducation = new Label();
        lblEducation.Text = "Освіта:";
        lblEducation.Location = new Point(20, 260);

        txtEducation = new TextBox();
        txtEducation.Location = new Point(150, 260);
        txtEducation.Width = 300;
        txtEducation.Height = 60;
        txtEducation.Multiline = true;

        btnGenerate = new Button();
        btnGenerate.Text = "Створити резюме";
        btnGenerate.Location = new Point(150, 340);
        btnGenerate.Width = 300;
        btnGenerate.Height = 40;
        btnGenerate.Click += BtnGenerate_Click;

        btnCreateTemplate = new Button();
        btnCreateTemplate.Text = "Створити шаблон у C:\\Database";
        btnCreateTemplate.Location = new Point(150, 390);
        btnCreateTemplate.Width = 300;
        btnCreateTemplate.Height = 40;
        btnCreateTemplate.Click += BtnCreateTemplate_Click;

        this.Controls.Add(lblSurname);
        this.Controls.Add(txtSurname);
        this.Controls.Add(lblName);
        this.Controls.Add(txtName);
        this.Controls.Add(lblPhone);
        this.Controls.Add(txtPhone);
        this.Controls.Add(lblEmail);
        this.Controls.Add(txtEmail);
        this.Controls.Add(lblExperience);
        this.Controls.Add(txtExperience);
        this.Controls.Add(lblEducation);
        this.Controls.Add(txtEducation);
        this.Controls.Add(btnGenerate);
        this.Controls.Add(btnCreateTemplate);

        if (Directory.Exists(@"C:\Database"))
        {

        }
        else
        {
            Directory.CreateDirectory(@"C:\Database");
        }
    }

    private void BtnCreateTemplate_Click(object sender, EventArgs e)
    {
        if (File.Exists(templatePath))
        {
            try
            {
                File.Delete(templatePath);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }
        else
        {

        }

        Word.Application tempApp = new Word.Application();

        if (tempApp != null)
        {
            object missing = System.Reflection.Missing.Value;
            Word.Document doc = tempApp.Documents.Add(ref missing, ref missing, ref missing, ref missing);

            if (doc != null)
            {
                Word.Selection selection = tempApp.Selection;

                if (selection != null)
                {
                    selection.TypeText("Прізвище: ");
                    Word.FormField f1 = doc.FormFields.Add(selection.Range, Word.WdFieldType.wdFieldFormTextInput);
                    if (f1 != null)
                    {
                        f1.Name = "Surname";
                    }
                    else
                    {

                    }
                    selection.TypeParagraph();

                    selection.TypeText("Ім'я: ");
                    Word.FormField f2 = doc.FormFields.Add(selection.Range, Word.WdFieldType.wdFieldFormTextInput);
                    if (f2 != null)
                    {
                        f2.Name = "Name";
                    }
                    else
                    {

                    }
                    selection.TypeParagraph();

                    selection.TypeText("Телефон: ");
                    Word.FormField f3 = doc.FormFields.Add(selection.Range, Word.WdFieldType.wdFieldFormTextInput);
                    if (f3 != null)
                    {
                        f3.Name = "Phone";
                    }
                    else
                    {

                    }
                    selection.TypeParagraph();

                    selection.TypeText("E-mail: ");
                    Word.FormField f4 = doc.FormFields.Add(selection.Range, Word.WdFieldType.wdFieldFormTextInput);
                    if (f4 != null)
                    {
                        f4.Name = "Email";
                    }
                    else
                    {

                    }
                    selection.TypeParagraph();

                    selection.TypeText("Досвід роботи: ");
                    Word.FormField f5 = doc.FormFields.Add(selection.Range, Word.WdFieldType.wdFieldFormTextInput);
                    if (f5 != null)
                    {
                        f5.Name = "Experience";
                    }
                    else
                    {

                    }
                    selection.TypeParagraph();

                    selection.TypeText("Освіта: ");
                    Word.FormField f6 = doc.FormFields.Add(selection.Range, Word.WdFieldType.wdFieldFormTextInput);
                    if (f6 != null)
                    {
                        f6.Name = "Education";
                    }
                    else
                    {

                    }
                    selection.TypeParagraph();

                    object format = Word.WdSaveFormat.wdFormatXMLTemplate;
                    object file = templatePath;

                    if (templatePath.Length > 0)
                    {
                        doc.SaveAs2(ref file, ref format, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing);
                        doc.Close(ref missing, ref missing, ref missing);
                    }
                    else
                    {

                    }
                }
                else
                {

                }
            }
            else
            {

            }

            if (tempApp.Version != "")
            {
                tempApp.Quit(ref missing, ref missing, ref missing);
            }
            else
            {

            }

            MessageBox.Show("Шаблон успішно створено!");
        }
        else
        {

        }
    }

    private void BtnGenerate_Click(object sender, EventArgs e)
    {
        if (txtSurname.Text.Length > 0)
        {
            if (txtName.Text.Length > 0)
            {
                if (File.Exists(templatePath))
                {
                    GenerateResume();
                }
                else
                {
                    MessageBox.Show("Спочатку натисніть кнопку 'Створити шаблон'!");
                }
            }
            else
            {
                MessageBox.Show("Введіть ім'я.");
            }
        }
        else
        {
            MessageBox.Show("Введіть прізвище.");
        }
    }

    private void GenerateResume()
    {
        try
        {
            if (wordApp == null)
            {
                wordApp = new Word.Application();
            }
            else
            {

            }

            object missingObj = System.Reflection.Missing.Value;
            object templatePathObj = templatePath;

            wordDoc = wordApp.Documents.Add(ref templatePathObj, ref missingObj, ref missingObj, ref missingObj);

            if (wordDoc != null)
            {
                wordDoc.Activate();

                foreach (Word.FormField f in wordDoc.FormFields)
                {
                    if (f.Name == "Surname")
                    {
                        f.Range.Text = txtSurname.Text;
                    }
                    else if (f.Name == "Name")
                    {
                        f.Range.Text = txtName.Text;
                    }
                    else if (f.Name == "Phone")
                    {
                        f.Range.Text = txtPhone.Text;
                    }
                    else if (f.Name == "Email")
                    {
                        f.Range.Text = txtEmail.Text;
                    }
                    else if (f.Name == "Experience")
                    {
                        if (txtExperience.Text != "")
                        {
                            f.Range.Text = txtExperience.Text;
                        }
                        else
                        {
                            f.Range.Text = "Без досвіду";
                        }
                    }
                    else if (f.Name == "Education")
                    {
                        if (txtEducation.Text != "")
                        {
                            f.Range.Text = txtEducation.Text;
                        }
                        else
                        {
                            f.Range.Text = "Середня";
                        }
                    }
                    else
                    {

                    }
                }

                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Word Document (*.docx)|*.docx";
                sfd.FileName = "Моє_Резюме.docx";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    object savePath = sfd.FileName;
                    wordDoc.SaveAs2(ref savePath, ref missingObj, ref missingObj, ref missingObj, ref missingObj, ref missingObj, ref missingObj, ref missingObj, ref missingObj, ref missingObj, ref missingObj, ref missingObj, ref missingObj, ref missingObj, ref missingObj, ref missingObj);

                    if (wordApp != null)
                    {
                        wordApp.Visible = true;
                    }
                    else
                    {

                    }
                }
                else
                {
                    if (wordApp != null)
                    {
                        wordApp.Visible = true;
                    }
                    else
                    {

                    }
                }
            }
            else
            {

            }
        }
        catch (Exception ex)
        {
            MessageBox.Show("Деталі помилки: " + ex.Message);

            if (wordDoc != null)
            {
                object saveChanges = Word.WdSaveOptions.wdDoNotSaveChanges;
                object missingObj = System.Reflection.Missing.Value;
                wordDoc.Close(ref saveChanges, ref missingObj, ref missingObj);
                wordDoc = null;
            }
            else
            {

            }

            if (wordApp != null)
            {
                object missingObj = System.Reflection.Missing.Value;
                wordApp.Quit(ref missingObj, ref missingObj, ref missingObj);
                wordApp = null;
            }
            else
            {

            }
        }
    }

    private void MainForm_FormClosed(object sender, FormClosedEventArgs e)
    {
        if (wordDoc != null)
        {
            try
            {
                object saveChanges = Word.WdSaveOptions.wdDoNotSaveChanges;
                object missingObj = System.Reflection.Missing.Value;
                wordDoc.Close(ref saveChanges, ref missingObj, ref missingObj);
            }
            catch
            {

            }
            wordDoc = null;
        }
        else
        {

        }

        if (wordApp != null)
        {
            try
            {
                object missingObj = System.Reflection.Missing.Value;
                wordApp.Quit(ref missingObj, ref missingObj, ref missingObj);
            }
            catch
            {

            }
            wordApp = null;
        }
        else
        {

        }
    }
}