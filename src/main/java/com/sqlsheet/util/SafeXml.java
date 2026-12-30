/*
 * Licensed under the Apache License, Version 2.0 (the "License"); you may not use this file except
 * in compliance with the License. You may obtain a copy of the License at
 *
 * http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software distributed under the License
 * is distributed on an "AS IS" BASIS, WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express
 * or implied. See the License for the specific language governing permissions and limitations under
 * the License.
 */
package com.sqlsheet.util;

import javax.xml.XMLConstants;
import javax.xml.stream.XMLInputFactory;
import javax.xml.stream.XMLOutputFactory;

/**
 * Utility factory for XXE-hardened StAX XML parsers.
 */
public final class SafeXml {

    private SafeXml() {
        // utility class
    }

    /**
     * Creates an {@link XMLInputFactory} configured to disallow DTDs, external entities, and
     * entity reference expansion (mitigates XXE / CWE-611 and entity expansion DoS).
     *
     * @return hardened {@link XMLInputFactory}
     */
    public static XMLInputFactory createSafeInputFactory() {
        XMLInputFactory factory = XMLInputFactory.newInstance();
        factory.setProperty(XMLInputFactory.SUPPORT_DTD, Boolean.FALSE);
        factory.setProperty(XMLInputFactory.IS_SUPPORTING_EXTERNAL_ENTITIES, Boolean.FALSE);
        factory.setProperty(XMLInputFactory.IS_REPLACING_ENTITY_REFERENCES, Boolean.FALSE);
        hardenExternalAccess(factory);
        return factory;
    }

    /**
     * Disables JAXP external DTD and external schema access properties if supported by the
     * underlying StAX implementation.
     *
     * @param factory factory to harden
     */
    public static void hardenExternalAccess(XMLInputFactory factory) {
        setPropertyIfSupported(factory, XMLConstants.ACCESS_EXTERNAL_DTD, "");
        setPropertyIfSupported(factory, XMLConstants.ACCESS_EXTERNAL_SCHEMA, "");
    }

    /**
     * Creates a standard {@link XMLOutputFactory}.
     *
     * @return {@link XMLOutputFactory}
     */
    public static XMLOutputFactory createOutputFactory() {
        return XMLOutputFactory.newInstance();
    }

    private static void setPropertyIfSupported(XMLInputFactory factory, String name, Object value) {
        if (factory.isPropertySupported(name)) {
            factory.setProperty(name, value);
        }
    }
}
