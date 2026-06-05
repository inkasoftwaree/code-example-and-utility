using Eleccion.Utility.Global;
using Microsoft.AspNetCore.Razor.TagHelpers;

namespace Eleccion.Admin.Helper.TagHelpers
{
    //[HtmlTargetElement("employee-details")]
    //[HtmlTargetElement("div", Attributes = ForAttributeName)]
    [HtmlTargetElement("div", Attributes = "mz-grid")]
    public class MzGridTagHelper : TagHelper
    {
        //public static string GridBody(bool flSpaceVertical = true) => "row " + (flSpaceVertical == true ? "mb-sm-2 mb-2 mb-md-0" : "") + " text-gray-700 border align-items-start";

        ////public static Func<string> GridBody2 = () => "row mb-sm-2 mb-2 mb-md-0 text-gray-700 border align-items-start";

        //public static readonly string GridHead = "row d-none d-md-flex d-lg-flex d-xl-flex text-gray-700 border align-items-center";

        public string MzGrid { get; set; }
        //private const string ForAttributeName = "grid-for";

        //[HtmlAttributeName(ForAttributeName)] public ModelExpression For { get; set; }

        public override Task ProcessAsync(TagHelperContext context, TagHelperOutput output)
        {
            if (string.IsNullOrEmpty(MzGrid))
                return Task.CompletedTask;
            string @class = null;
            if (MzGrid.NoNulo())
            {
                if (MzGrid == "body")
                {
                    @class = "row mb-sm-2 mb-2 mb-md-0 text-gray-700 border grid-body align-items-start";
                }
                else if (MzGrid == "body-")
                {
                    @class = "row text-gray-700 border grid-body align-items-start";
                }
                else if (MzGrid == "head")
                {
                    @class = "row d-none d-md-flex d-lg-flex d-xl-flex text-muted border grid-head align-items-center";
                }
            }

            TagHelperAttribute className = null;
            output.Attributes.TryGetAttribute("class", out className);
            if (className != null)
            {
                @class = @class + " " + className.Value.Text();
            }

            //var childContent = await output.GetChildContentAsync();
            //var innerHtml = childContent.GetContent();

            output.Attributes.SetAttribute("class", @class);
            return Task.CompletedTask;
        }
    }
}
