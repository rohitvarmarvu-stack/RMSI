
using System;
using System.Windows.Forms;

namespace ACLTools.Validation
{
    public static class CheckToolExpiry
    {
        public static bool IsValid()
        {
            DateTime expiryDate = new DateTime(
                2027, 1, 1, 11, 57, 59);

            if (DateTime.Now > expiryDate)
            {
                MessageBox.Show(
                    "This tool has expired. Contact administrator.",
                    "Expired",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);

                return false;
            }

            return true;
        }
    }
}
