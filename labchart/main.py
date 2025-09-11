# -*- coding: utf-8 -*-
"""
Created on Wed Mar 12 14:16:48 2025

@author: jhokanson
"""

"""
import labchart
app = labchart.Application()
doc = app.active_document

"""

import win32com.client
import pythoncom

#Written with the help of chatGPT based on my MATLAB code

def invoke_com_method(com_object, function_name, *args):
    """
    Invokes a method on a COM object by its name.

    Parameters:
        com_object: The COM object (created using win32com.client.Dispatch).
        function_name (str): The name of the method to invoke.
        *args: Arguments to pass to the method.

    Returns:
        The result of the method call, or None if the method fails.
    """
    try:
        # Get the DISPID (Dispatch ID) of the function by name
        dispid = com_object._oleobj_.GetIDsOfNames(0, function_name)

        # Invoke the function using the DISPID
        result = com_object._oleobj_.Invoke(
            dispid,  # DISPID of the function
            0,  # Reserved, must be 0
            win32com.client.pythoncom.DISPATCH_METHOD,  # Indicates a method call
            1,  # Indicates arguments are being passed
            *args  # Arguments to pass to the function
        )
        return result
    except pythoncom.com_error as e:
        print(f"Failed to invoke function '{function_name}': {e}")
        return None


class Application:
    def __init__(self):
        try:
            self.app = win32com.client.Dispatch('ADIChart.Application')
        except Exception as e:
            raise RuntimeError('Could not connect to LabChart application.') from e

    @property
    def active_document(self):
        try:
            doc = self.app.ActiveDocument
            return Document(doc,self) if doc else None
        except Exception as e:
            raise RuntimeError('Error accessing active document.') from e

    @property
    def name(self):
        try:
            return self.app.Name
        except Exception as e:
            raise RuntimeError('Error accessing application name.') from e

    @property
    def full_name(self):
        try:
            return self.app.FullName
        except Exception as e:
            raise RuntimeError('Error accessing application full name.') from e

    @property
    def visible(self):
        try:
            return self.app.Visible
        except Exception as e:
            raise RuntimeError('Error accessing application visibility.') from e

    @visible.setter
    def visible(self, value):
        try:
            self.app.Visible = value
        except Exception as e:
            raise RuntimeError('Error setting application visibility.') from e

    @property
    def busy(self):
        try:
            return self.app.Busy
        except Exception as e:
            raise RuntimeError('Error accessing application busy status.') from e

    @staticmethod
    def check_if_running():
        import psutil
        for process in psutil.process_iter(['name']):
            if process.info['name'] == 'LabChart.exe':
                return True
        return False

class Document:
    
    def __init__(self, com_object, app):
        self.doc = com_object
        self.app = app #Application
        self.channel_names = self._get_channel_names()
        self.invoke = invoke_com_method
        #self.units = self._get_units()
        

    def _get_channel_names(self):
        """Retrieve the names of all channels in the document."""
        try:
            channel_count = self.doc.NumberOfChannels
            return [self.doc.GetChannelName(i+1) for i in range(channel_count)]
        except Exception as e:
            raise RuntimeError('Error retrieving channel names.') from e

    """
    #https://github.com/JimHokanson/labchart_server_matlab/blob/master/%2Blabchart/%40document/document.m
    Not yet autoparsed:
        - number_of_records
        - TODO: complete this list, many missing ...
        - hasData
        
    
    """



    def start_sampling(self, time=0, block_until_done=False, sample_stop_mode=0):
        """
        Start sampling data.
        
        Inputs
        ------
        time : default 0
            # of seconds to sample? 0 means to sample indefinitely.
        block_until_done : default False
            If true does this not return until done?
        sample_stop_mode : default 0
            0 - period
            1 - stop sampling after trigger?
            2 - user stop? (same as period if time = 0)
        
        """
        try:
            self.doc.StartSampling(time, block_until_done, sample_stop_mode)
        except Exception as e:
            raise RuntimeError('Error starting sampling.') from e

    def stop_sampling(self):
        """Stop sampling data."""
        try:
            self.doc.StopSampling()
        except Exception as e:
            raise RuntimeError('Error stopping sampling.') from e

    def save(self):
        """Save the current document."""
        try:
            self.doc.Save()
        except Exception as e:
            raise RuntimeError('Error saving document.') from e

    def save_as(self, file_path):
        """Save the document with a new name."""
        try:
            self.doc.SaveAs(file_path)
        except Exception as e:
            raise RuntimeError(f'Error saving document as {file_path}.') from e

    def get_channel_data(self, channel_identifier, start_time=0, end_time=None):
        """
        Retrieve data from a specified channel within a time range.

        :param channel_identifier: Channel name (str) or index (int, 1-based).
        :param start_time: Start time in seconds.
        :param end_time: End time in seconds. If None, retrieves until the end.
        :return: List of data points.
        """
        try:
            channel_index = self._get_channel_index(channel_identifier)
            channel = self.doc.Channel(channel_index)
            if end_time is None:
                end_time = self.doc.Duration
            data = channel.GetData(start_time, end_time)
            return list(data)
        except Exception as e:
            raise RuntimeError(f'Error retrieving data from channel {channel_identifier}.') from e

    def _get_channel_index(self, identifier):
        """
        Convert a channel name or index to a 1-based index.

        :param identifier: Channel name (str) or index (int, 1-based).
        :return: 1-based channel index (int).
        """
        if isinstance(identifier, int):
            if 1 <= identifier <= len(self.channel_names):
                return identifier
            else:
                raise ValueError('Channel index out of range.')
        elif isinstance(identifier, str):
            if identifier in self.channel_names:
                return self.channel_names.index(identifier) + 1
            else:
                raise ValueError(f'Channel name "{identifier}" not found.')
        else:
            raise TypeError('Channel identifier must be an integer index or a string name.')

