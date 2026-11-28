# How to Create a Custom Excel Add-in (Step-by-Step Guide)
Are you tired of performing repetitive tasks in Microsoft Excel? Do you want to add new functionality to Excel and make it even more powerful? Then this tutorial is for you! In this step-by-step guide, you'll learn how to create a custom add-in for Excel using built-in tools. Whether you're a beginner or an experienced Excel user, this tutorial is easy to follow and packed with helpful tips and tricks.

## What You'll Learn

- How to create a new add-in in Excel
- How to add custom macros to your add-in
- How to customize the ribbon and toolbar for easy access to your add-in
- How to package and distribute your add-in to others

By the end of this tutorial, you'll have a custom Excel add-in that can help boost your productivity and make your work in Excel more efficient.

## Video Tutorial
[![YouTube Video](https://img.youtube.com/vi/avdVI14AxzM/0.jpg)](https://youtu.be/avdVI14AxzM)

> **Updated November 2026:** The "Ask AI" button in the video calls OpenAI's `text-davinci-003` model through the `completions` endpoint. OpenAI shut both down in January 2024, so `mChatGPT.bas` now uses the Chat Completions endpoint with the `gpt-6-luna` model. The model name is the `MODEL` constant at the top of the module ([list of current models](https://developers.openai.com/api/docs/models)). The macro name `OpenAI_Completion` did not change, so the ribbon XML below still works. If the module in `CodingIsFun.xlsm` still shows `text-davinci-003` in the VBA editor, delete it and import the updated `mChatGPT.bas`.
>
> Also fixed: the first November 2026 version of `mChatGPT.bas` declared `Sub OpenAI_Completion()` without a parameter, so the ribbon button failed with "Wrong number of arguments or invalid property assignment". Excel calls every button `onAction` macro with the clicked control, so the macro is `Sub OpenAI_Completion(control As IRibbonControl)` again, like `IfErrorBlank` and `IfErrorZero` ([callback signatures](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2007/aa722523(v=office.12))). To run it without the ribbon, call it from another macro with `OpenAI_Completion Nothing`. The `mChatGPT` module inside `CodingIsFun.xlsm` already has the parameter; re-import `mChatGPT.bas` there to get the new model.

## Reference
The following website will be used as a reference in this tutorial:<br/>
https://bettersolutions.com/vba/ribbon/custom-ui-editor.htm

## List of imageMSO values and associated pictures
https://bert-toolkit.com/imagemso-list.html

## XML Code for the UI
```xml
<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui"> 
  <ribbon startFromScratch="false"> 
    <tabs> 
      <tab id="CustomTab" label="My Add-in"> 
        <group id="SimpleControls" label="ChatGPT"> 
          <button id="Button1" image="ai" size="large" 
                  label="Ask AI" 
                  screentip="Ask AI" 
                  onAction="OpenAI_Completion"/> 
        </group>
        <group id="Utils" label="Utils"> 
          <button id="Button2" imageMso="EqualSign" size="normal" 
                  label="IfErrorBlank" 
                  onAction="IfErrorBlank"/> 
          <button id="Button3" imageMso="EqualSign" size="normal" 
                  label="IfErrorZero" 
                  onAction="IfErrorZero"/> 
        </group>  
      </tab> 
    </tabs> 
  </ribbon> 
</customUI> 
```

## Learn Excel Automation with Python
If this repo helped you, my [Excel Automation Course](https://pythonandvba.com/excel-automation-course/) teaches the full workflow from zero: Python for Excel users, xlwings, pandas and real projects.

Also check out my other [tools and templates](https://pythonandvba.com/solutions).

## Connect with Me
- **YouTube:** [CodingIsFun](https://youtube.com/c/CodingIsFun)
- **Website:** [PythonAndVBA](https://pythonandvba.com)
- **LinkedIn:** [Sven Bosau](https://www.linkedin.com/in/sven-bosau/)
- **Contact:** [Get in Touch](https://pythonandvba.com/contact)
## Support
If you find this project helpful, consider buying me a coffee. 

[![ko-fi](https://ko-fi.com/img/githubbutton_sm.svg)](https://pythonandvba.com/coffee-donation)
