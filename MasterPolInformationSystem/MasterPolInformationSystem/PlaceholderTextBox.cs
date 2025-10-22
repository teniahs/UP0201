using System;
using System.Drawing;
using System.Windows.Forms;

namespace MasterPolInformationSystem
{
    public class PlaceholderTextBox : TextBox
    {
        private string placeholderText = "";
        private Color placeholderColor = Color.Gray;
        private Color normalColor = SystemColors.WindowText;
        private bool isPlaceholderActive = false;

        public string PlaceholderText
        {
            get { return placeholderText; }
            set
            {
                placeholderText = value;
                if (string.IsNullOrEmpty(this.Text) && !this.Focused)
                {
                    SetPlaceholder();
                }
            }
        }

        public Color PlaceholderColor
        {
            get { return placeholderColor; }
            set { placeholderColor = value; }
        }

        public PlaceholderTextBox()
        {
            this.GotFocus += RemovePlaceholder;
            this.LostFocus += SetPlaceholder;
            this.TextChanged += OnTextChanged;

            // Обработка нажатия Escape
            this.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Escape)
                {
                    // Передаем событие Escape родительской форме
                    var form = this.FindForm();
                    if (form != null)
                    {
                        form.Close();
                    }
                }
            };
        }

        protected override void OnCreateControl()
        {
            base.OnCreateControl();
            if (string.IsNullOrEmpty(this.Text) && !string.IsNullOrEmpty(placeholderText))
            {
                SetPlaceholder();
            }
        }

        private void SetPlaceholder(object sender = null, EventArgs e = null)
        {
            if (string.IsNullOrEmpty(this.Text) && !string.IsNullOrEmpty(placeholderText) && !this.Focused)
            {
                SetPlaceholder();
            }
        }

        private void SetPlaceholder()
        {
            this.Text = placeholderText;
            this.ForeColor = placeholderColor;
            isPlaceholderActive = true;
        }

        private void RemovePlaceholder(object sender, EventArgs e)
        {
            if (isPlaceholderActive)
            {
                this.Text = "";
                this.ForeColor = normalColor;
                isPlaceholderActive = false;
            }
        }

        private void OnTextChanged(object sender, EventArgs e)
        {
            if (!isPlaceholderActive && string.IsNullOrEmpty(this.Text) && !this.Focused && !string.IsNullOrEmpty(placeholderText))
            {
                SetPlaceholder();
            }
        }

        public string GetRealText()
        {
            return isPlaceholderActive ? "" : this.Text;
        }
    }
}