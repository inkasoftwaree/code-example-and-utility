Option Strict On
Option Explicit On
Imports System.Collections.Generic
Imports JNE.UTILITARIO.Funciones
Partial Public Class Pager

    Inherits System.Web.UI.UserControl
    Public Event PageIndexChanged As EventHandler
    Private bindControl_ As Control
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Not IsPostBack) Then
            'pager_PageIndexChanged(this, e);
        Else
            BuildPagination()
        End If

    End Sub
    Protected Sub lnkPager_Click(ByVal sender As Object, ByVal e As EventArgs) 'Page index changed function
        Dim lnk As LinkButton = CType(sender, LinkButton)
        CurrentPageIndex = Integer.Parse(lnk.CommandArgument)
        RaiseEvent PageIndexChanged(Me, e)
        'bindData();
    End Sub
    Public ReadOnly Property PageSize() As Integer 'total display per page
        Get
            Return 9
        End Get
    End Property

    Public ReadOnly Property ButtonsCount() As Integer 'how many total linkbuttons shld be shown
        Get
            Return 10
        End Get
    End Property

    Private ReadOnly Property FirstPageText() As String
        Get
            Return "Inicio" '"&lt;&lt;"
        End Get
    End Property
    Private ReadOnly Property LastPageText() As String
        Get
            Return "Anterior" '"&gt;&gt;"
        End Get
    End Property

    Public Sub bindDataWithPaging(Of T)(ByVal bindControl As Control, ByVal data As List(Of T), Optional ByVal MaxItem As Integer = 0) 'you can pass either DatList or Repeater to this function
        ' if the datset contains data
        ' Dim dv As DataView = data.Tables(0).DefaultView

        Dim dsP As New PagedDataSource()
        dsP.AllowPaging = True
        dsP.DataSource = data
        dsP.CurrentPageIndex = CurrentPageIndex
        dsP.PageSize = PageSize

        'Binding data to the controls
        If TypeOf bindControl Is DataList Then
            CType(bindControl, DataList).DataSource = dsP
            CType(bindControl, DataList).DataBind()
        ElseIf TypeOf bindControl Is Repeater Then
            CType(bindControl, Repeater).DataSource = dsP
            CType(bindControl, Repeater).DataBind()
        End If

        'saving the total page count in Viewstate for later use
        PageCount = dsP.PageCount
        CurrentItemCount = data.Count
        CurrentMaxItem = MaxItem
        'create the linkbuttons for pagination
        BuildPagination()

    End Sub
    Public Property CurrentPageIndex() As Integer 'to store the current page index
        Get
            Return If(ViewState("CurrentPageIndex") Is Nothing, 0, Integer.Parse(ViewState("CurrentPageIndex").ToString()))
        End Get
        Set(ByVal value As Integer)
            ViewState("CurrentPageIndex") = value
        End Set
    End Property

    Public Property CurrentItemCount() As Integer 'to store the current page index
        Get
            Return If(ViewState("CurrentItemCount") Is Nothing, 0, Integer.Parse(ViewState("CurrentItemCount").ToString()))
        End Get
        Set(ByVal value As Integer)
            ViewState("CurrentItemCount") = value
        End Set
    End Property
    Public Property CurrentMaxItem() As Integer 'to store the current page index
        Get
            Return If(ViewState("CurrentMaxItem") Is Nothing, 0, Integer.Parse(ViewState("CurrentMaxItem").ToString()))
        End Get
        Set(ByVal value As Integer)
            ViewState("CurrentMaxItem") = value
        End Set
    End Property

    Private Property PageCount() As Integer 'total number of pages needed to display the data
        Get
            Return If(ViewState("PageCount") Is Nothing, 0, Integer.Parse(ViewState("PageCount").ToString()))
        End Get
        Set(ByVal value As Integer)
            ViewState("PageCount") = value
        End Set
    End Property

    Private Function createButton(ByVal title As String, ByVal index As Integer) As LinkButton
        Dim lnk As New LinkButton()
        lnk.ID = index.ToString()
        lnk.Text = title
        lnk.CommandArgument = index.ToString()
        AddHandler lnk.Click, AddressOf lnkPager_Click
        Return lnk
    End Function

    'create the linkbuttons for pagination
    Protected Sub BuildPagination()
        pnlPager.Controls.Clear()

        If PageCount <= 1 Then ' at least two pages should be there to show the pagination
            Return
        End If

        'finding the first linkbutton to be shown in the current display
        Dim start As Integer = CurrentPageIndex - (CurrentPageIndex Mod ButtonsCount)

        'finding the last linkbutton to be shown in the current display
        Dim [end] As Integer = CurrentPageIndex + (ButtonsCount - (CurrentPageIndex Mod ButtonsCount))

        'if the start button is more than the number of buttons. If the start button is 11 we have to show the <<First link
        If start > ButtonsCount - 1 Then
            pnlPager.Controls.Add(createButton(FirstPageText, 0))
            pnlPager.Controls.Add(createButton("..", start - 1))
        End If

        Dim i As Integer = 0, j As Integer = 0

        For i = start To [end] - 1
            'Dim lnk As LinkButton
            If i < PageCount Then
                If i = CurrentPageIndex Then 'if its the current page
                    Dim lbl As New Label()
                    lbl.Text = (i + 1).ToString()
                    pnlPager.Controls.Add(lbl)
                Else
                    pnlPager.Controls.Add(createButton((i + 1).ToString(), i))
                End If
            End If
            j += 1
        Next i

        'If the total number of pages are greaer than the end page we have to show Last>> link
        If PageCount > [end] Then
            pnlPager.Controls.Add(createButton("..", i))
            pnlPager.Controls.Add(createButton("Final", PageCount - 1)) '"&gt;&gt;"
        End If
        Dim spaNumPagina As New HtmlControls.HtmlGenericControl
        spaNumPagina.TagName = "span"
        spaNumPagina.Attributes.Add("class", "count")
        spaNumPagina.ID = "Count"
        spaNumPagina.InnerHtml = "<br />Se encontrarón " & CurrentItemCount & " registros" & If(CurrentMaxItem > 0, " (Se mostrara como maximo " & CurrentMaxItem & " registros)", "")
        
        pnlPager.Controls.Add(spaNumPagina)

    End Sub
End Class

